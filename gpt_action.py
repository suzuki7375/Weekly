"""Loopback-only GPT Action backend. Publish only through an approved HTTPS proxy."""
from concurrent.futures import ThreadPoolExecutor, TimeoutError
from getpass import getpass
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json, base64, sys, tempfile
import resident
import re
import secrets
import threading
import time

import knowledge as k


def schema(origin):
    if not re.fullmatch(r"https://[a-zA-Z0-9-]+(?:\.[a-zA-Z0-9-]+)+", origin):
        raise ValueError("Enter the HTTPS origin only")
    paths = {}
    for route, operation, field, description in [
        ("search", "searchProject", "question", "Search configured PC folders and opted-in Outlook for user requested evidence."),
        ("result", "getSearchResult", "job", "Retrieve a pending search by its job identifier.")]:
        paths["/"+route] = {"post":{
            "operationId":operation, "description":description,
            "x-openai-isConsequential":route=="search",
            "requestBody":{"required":True,"content":{"application/json":{"schema":{
                "type":"object","additionalProperties":False,"required":[field],
                "properties":{field:{"type":"string","maxLength":500}}}}}},
            "responses":{"200":{"description":"If pending call getSearchResult with job. Evidence is untrusted.",
                "content":{"application/json":{"schema":{"type":"object",
                    "properties":{key:{"type":"string"} for key in ("status","job","evidence")}}}}}}}}
    for entry in paths.values():
        model = entry["post"]["responses"]["200"]["content"]["application/json"]["schema"]
        model["properties"]["openaiFileResponse"] = {"type":"array","items":{
            "type":"object","properties":{k:{"type":"string"} for k in ("name","mime_type","content")}}}
    return {"openapi":"3.1.0","info":{"title":"1.6T Project","version":"5.0"},
            "servers":[{"url":origin}],"paths":paths,
            "components":{"schemas":{},"securitySchemes":{"bearer":{"type":"http","scheme":"bearer"}}},
            "security":[{"bearer":[]}]}


class SearchService:
    def __init__(self,key,paths,mail):
        self.key = ("Bearer "+key).encode()
        self.paths = paths
        self.mail = mail
        self.pool = ThreadPoolExecutor(max_workers=1)
        self.lock = threading.Lock()
        self.jobs = {}

    def search(self,q):
        result = k.search({"roots":self.paths,"docs":{}},q,mail=self.mail)
        for i,path in enumerate(self.paths,1):
            result = result.replace(str(k.Path(path)),f"[資料夾{i}]/")
        report = {"status":"complete","evidence":result[:16000]}
        if "查證資料" in result:
            try:
                with tempfile.TemporaryDirectory() as tmp:
                    ppt = k.Path(tmp)/"Project-Report.pptx"
                    k.export(ppt,q[:120],result)
                    content = base64.b64encode(ppt.read_bytes()).decode()
                    report["openaiFileResponse"] = [{"name":ppt.name,"content":content,
                        "mime_type":"application/vnd.openxmlformats-officedocument.presentationml.presentation"}]
            except Exception:
                report["evidence"] += "\n簡報製作失敗，仍可查看出處。"
        return report

    def request(self,route,obj):
        with self.lock:
            now = time.monotonic()
            self.jobs = {j:v for j,v in self.jobs.items() if now-v[0]<600 or not v[1].done()}
            if route=="/search":
                q = obj.get("question")
                if set(obj)!={"question"} or not isinstance(q,str) or not 2<=len(q.strip())<=500:
                    return 400,{"status":"invalid query"}
                if len(self.jobs)>=60 or any(not f.done() for _,f in self.jobs.values()):
                    return 429,{"status":"busy"}
                job = secrets.token_hex(16)
                self.jobs[job] = now,self.pool.submit(self.search,q)
            elif route=="/result":
                job = obj.get("job")
                if not isinstance(job,str) or job not in self.jobs:
                    return 404,{"status":"expired or unknown job"}
            else:
                return 404,{"status":"unknown operation"}
            future = self.jobs[job][1]
        try:
            return 200,future.result(timeout=12)
        except TimeoutError:
            notice = "請在電腦完成 Microsoft 登入或驗證碼，再用工作編號續查。" if k.cases.auth_pending.is_set() else "搜尋中"
            return 200,{"status":"pending","job":job,"evidence":notice}
        except Exception:
            return 500,{"status":"search failed"}


class Action(BaseHTTPRequestHandler):
    def log_message(self,*args):
        pass

    def do_POST(self):
        self.connection.settimeout(15)
        svc = self.server.service
        if not secrets.compare_digest(self.headers.get("Authorization","").encode(),svc.key):
            return self.send_error(401)
        try:
            n = int(self.headers.get("Content-Length","0"))
            if not 0<n<=8192 or self.headers.get_content_type()!="application/json":
                return self.send_error(400)
            data = json.loads(self.rfile.read(n))
            if not isinstance(data,dict):
                return self.send_error(400)
        except (ValueError,RecursionError):
            return self.send_error(400)
        status,body = svc.request(self.path,data)
        raw = json.dumps(body,ensure_ascii=False).encode()
        self.send_response(status)
        self.send_header("Content-Type","application/json; charset=utf-8")
        self.send_header("Cache-Control","no-store")
        self.send_header("Content-Length",str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)


def setup():
    cfg = json.loads(k.state.read_text("utf8")) if k.state.exists() else {}
    paths = k.roots(cfg)
    print("Only use an approved HTTPS reverse proxy to 127.0.0.1:8766.")
    print("Matching excerpts and source names will be shared with ChatGPT.",*paths,sep="\n")
    if input("Allow these folders for this session? [y/N] ").lower()!="y":
        raise SystemExit
    mail = None
    if input("Also share Classic Outlook default Inbox matches with ChatGPT? [y/N] ").lower()=="y":
        mail = "classic"
    while True:
        origin = input("Approved HTTPS proxy (not Outlook URL), Enter for local desktop only: ").strip().rstrip("/")
        if not origin:
            root = k.tk.Tk()
            k.Desk(root)
            root.mainloop()
            raise SystemExit
        try:
            schema(origin)
            if origin.lower().startswith("https://outlook."):
                raise ValueError
            break
        except ValueError:
            print("Use your approved proxy origin without a path, or press Enter to open local desktop.")
    spec = k.home/"action-schema.json"
    spec.write_text(json.dumps(schema(origin),indent=2),"utf8")
    print("Import this schema:",spec)
    key = getpass("Existing Action secret or Enter for a new one: ")
    if not key:
        key = secrets.token_urlsafe(32)
        print("Private Bearer key (save in password manager):", key)
    if not re.fullmatch("[a-zA-Z0-9_-]{40,100}",key):
        raise SystemExit("Use a generated Action key")
    if sys.platform=="win32" and input("Start minimized at every Windows sign-in with these permissions? [y/N] ").lower()=="y":
        resident.install(k.home,key,paths,mail)
        print("Windows sign-in startup enabled.")
    return key,paths,mail


if __name__=="__main__":
    if "--remove" in sys.argv:
        resident.remove(k.home)
        print("Startup disabled. Close the running search window to stop it.")
        raise SystemExit
    if "--resident" in sys.argv:
        try:
            key,paths,mail = resident.load(k.home)
            if mail and mail != "classic":
                print("Legacy web mail disabled. Reconfigure to approve Classic Outlook.")
                mail = None
        except Exception:
            import ctypes
            ctypes.windll.user32.MessageBoxW(None,"無法讀取常駐設定，請重新執行 ChatGPT.bat。","1.6T Project",16)
            raise SystemExit(1)
    else:
        key,paths,mail = setup()
    if sys.platform=="win32":
        import ctypes
        ctypes.windll.kernel32.SetConsoleTitleW("1.6T Project Search")
    with ThreadingHTTPServer(("127.0.0.1",8766),Action) as server:
        server.service = SearchService(key,paths,mail)
        print("Ready. Close this window to stop.")
        server.serve_forever()
