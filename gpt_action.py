"""Loopback-only GPT Action backend. Publish only through an approved HTTPS proxy."""
from concurrent.futures import ThreadPoolExecutor, TimeoutError
from getpass import getpass
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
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
    return {"openapi":"3.1.0","info":{"title":"1.6T Project","version":"4.0"},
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
        scope = "已要求搜尋 Outlook" if self.mail else "本次未啟用 Outlook"
        return scope+"\n"+result[:16000]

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
            return 200,{"status":"complete","evidence":future.result(timeout=12)}
        except TimeoutError:
            return 200,{"status":"pending","job":job}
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


if __name__=="__main__":
    cfg = json.loads(k.state.read_text("utf8")) if k.state.exists() else {}
    paths = k.roots(cfg)
    print("Only use an approved HTTPS reverse proxy to 127.0.0.1:8766.")
    print("Matching excerpts and source names will be shared with ChatGPT.",*paths,sep="\n")
    if input("Allow these folders for this session? [y/N] ").lower()!="y":
        raise SystemExit
    mail = None
    if all(cfg.get("ms",[])) and cfg.get("ms"):
        if input("Also allow Outlook excerpts and links? [y/N] ").lower()=="y":
            mail = cfg["ms"]
            k.cases.authorize(mail)
    else:
        print("Outlook off. Save Microsoft settings in Start.bat first.")
    origin = input("Approved public HTTPS origin: ").strip().rstrip("/")
    spec = k.home/"action-schema.json"
    spec.write_text(json.dumps(schema(origin),indent=2),"utf8")
    print("Import this schema:",spec)
    key = getpass("Existing Action secret or Enter for a new one: ")
    if not key:
        key = secrets.token_urlsafe(32)
        print("Private Bearer key (save in password manager):", key)
    if not re.fullmatch("[a-zA-Z0-9_-]{40,100}",key):
        raise SystemExit("Use a generated Action key")
    with ThreadingHTTPServer(("127.0.0.1",8766),Action) as server:
        server.service = SearchService(key,paths,mail)
        print("Ready. Close this window to stop.")
        server.serve_forever()
