"""Local OCR, evidence locations and delegated read-only Microsoft mail search."""
import re
from functools import lru_cache
from io import BytesIO
from threading import Lock, Event

auth_pending = Event()
from uuid import UUID
from pathlib import Path

import requests
from PIL import Image

groups = [
    ("mpd", "monitor photodiode", "monitor pd", "監控光電流"),
    ("切片", "切板", "切板子", "cross section", "cross-section", "剖面"),
    ("bump", "凸塊", "焊點", "flip chip"),
    ("delamination", "分層", "剝離"), ("void", "空洞"),
    ("光功率", "optical power", "tx power"),
    ("root cause", "根因", "失效分析", "8d"),
]


def concepts(q):
    return [g for g in groups if any(t in q.lower() for t in g)]


def keywords(q):
    tokens = [next(t for t in g if t in q.lower()) for g in concepts(q)]
    tokens += re.findall(r"[a-zA-Z][a-zA-Z0-9_-]{2,}|[一-鿿]{2,12}",q.lower())
    return list(dict.fromkeys(tokens))[:4]


@lru_cache(maxsize=1)
def engine():
    try:
        from rapidocr import RapidOCR
    except ImportError:
        try:
            from rapidocr_onnxruntime import RapidOCR
        except ImportError as e:
            raise RuntimeError("截圖辨識尚未安裝，請在專案資料夾執行 InstallOCR.bat") from e
        return RapidOCR(intra_op_num_threads=2,inter_op_num_threads=1)
    return RapidOCR()


ocr_lock = Lock()


def recognize(data):
    if len(data)>8*1024**2:
        raise ValueError("圖片上限 8 MB")
    image = Image.open(BytesIO(data))
    if image.width*image.height>16000000:
        raise ValueError("請縮小圖片至 1600 萬像素內")
    image.thumbnail((2000,3000))
    with ocr_lock:
        result = engine()(image.convert("RGB"))
        if hasattr(result, "txts"):
            rows = [(None,t) for t in (result.txts or [])]
        else:
            rows,_ = result
    text = " ".join(row[1] for row in rows or [])
    if not text.strip():
        raise ValueError("無法辨識，請裁切文字區域再試")
    return text[:1500]


def sections(path, extract):
    ext = path.suffix.lower()
    if ext == ".xlsx":
        import openpyxl
        book = openpyxl.load_workbook(path,read_only=True,data_only=True)
        try:
            for sheet in book:
                for i,row in enumerate(sheet.iter_rows(max_row=min(5000,sheet.max_row or 5000),
                                                       max_col=min(100,sheet.max_column or 100),
                                                       values_only=True),1):
                    yield f"{sheet.title} 第 {i} 列"," ".join(str(x) for x in row if x is not None)
        finally:
            book.close()
    elif ext == ".pptx":
        from pptx import Presentation
        for i,slide in enumerate(Presentation(path).slides,1):
            lines = []
            for s in slide.shapes:
                if s.has_text_frame:
                    lines.append(s.text)
                if s.has_table:
                    lines.extend(" ".join(c.text for c in r.cells) for r in s.table.rows)
            yield f"投影片 {i}","\n".join(lines)
    elif ext == ".pdf":
        from pypdf import PdfReader
        for i,page in enumerate(PdfReader(path).pages,1):
            yield f"第 {i} 頁",page.extract_text()
    else:
        yield "",extract(path.name,path.read_bytes())


@lru_cache(maxsize=2)
def client(app_id, tenant):
    import msal
    return msal.PublicClientApplication(str(UUID(app_id)),
        authority="https://login.microsoftonline.com/"+str(UUID(tenant)))


def authorize(config):
    email,app_id,tenant = config
    if not all(config):
        raise ValueError("請在帳戶設定填入信箱、應用程式及租戶 ID")
    app = client(app_id,tenant)
    scopes = ["Mail.Read"]
    accounts = app.get_accounts(username=email)
    auth = app.acquire_token_silent(scopes,account=accounts[0]) if accounts else None
    if not auth or not auth.get("access_token"):
        auth_pending.set()
        try:
            import sys
            if sys.platform=="win32":
                import ctypes
                ctypes.windll.user32.MessageBoxTimeoutW(None,
                    "Outlook 需要登入。請只在 Microsoft 官方視窗輸入密碼或驗證碼。",
                    "1.6T Project",0x40040,0,4000)
            auth = app.acquire_token_interactive(scopes,login_hint=email,timeout=180)
        finally:
            auth_pending.clear()
        if not auth.get("access_token"):
            raise ValueError("登入未完成，請重新搜尋並在 Microsoft 視窗驗證，或請 IT 核准")
    if auth.get("id_token_claims",{}).get("preferred_username","").lower()!=email.lower():
        client.cache_clear()
        raise ValueError("登入帳號不符，請使用 Microsoft 登入名稱")
    return auth


def messages(config,q):
    if config == "classic":
        from classic_mail import inbox
        words = keywords(q) + [w for group in concepts(q) for w in group]
        return inbox(words or [q.lower()])
    url = "https://graph.microsoft.com/v1.0/me/messages"
    terms = keywords(q)
    if not terms:
        raise ValueError("請提供 Outlook 搜尋關鍵字")
    for attempt in range(2):
        auth = authorize(config)
        r = requests.get(url,params={"$search":'"'+" OR ".join(terms)+'"',
            "$select":"subject,body,receivedDateTime,webLink","$top":25},
            headers={"Authorization":"Bearer "+auth["access_token"],
                     "Prefer":'outlook.body-content-type="text"'},timeout=25)
        if r.status_code==401:
            client.cache_clear()
            continue
        if r.status_code==403:
            raise ValueError("沒有讀信權限，請向 IT 確認 Mail.Read")
        r.raise_for_status()
        return [(f"Outlook {m['receivedDateTime'][:10]} {m['subject']} {m['webLink']}",
                 (m['subject'] or "")+" "+m["body"]["content"]) for m in r.json()["value"]]
    raise ValueError("Outlook 授權失效，請重新登入")
