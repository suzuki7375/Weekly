"""Read the running Classic Outlook default Inbox on the current Windows desktop."""
from datetime import date


def read(items, terms=None):
    items.Sort("[ReceivedTime]", True)
    item = items.GetFirst()
    matches = []
    scanned = 0
    today = date.today()
    while item is not None:
        received = item.ReceivedTime
        if terms is None and received.date() < today:
            break
        if item.Class == 43:
            if terms is None:
                if received.date() == today:
                    return item.Subject or "（無主旨）"
            else:
                scanned += 1
                subject = item.Subject or "（無主旨）"
                text = subject+" "+(item.Body or "")
                lower = text.lower()
                if any(term in lower for term in terms):
                    matches.append((f"傳統 Outlook 收件匣 {received:%Y-%m-%d %H:%M} {subject}",text))
                if scanned >= 300 or len(matches) >= 25:
                    break
        item = items.GetNext()
    if terms is None:
        return "今天的預設收件匣沒有一般郵件。"
    return matches


def inbox(terms=None):
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise ValueError("請使用 Windows v5.1 的既有 Python 環境。") from exc
    pythoncom.CoInitialize()
    try:
        app = win32com.client.GetActiveObject("Outlook.Application")
        return read(app.Session.GetDefaultFolder(6).Items,terms)
    except Exception as exc:
        raise ValueError("請先開啟傳統 Outlook 並登入，核對 Outlook 存取提示或洽 IT。") from exc
    finally:
        pythoncom.CoUninitialize()
