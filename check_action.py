from tempfile import TemporaryDirectory
from pathlib import Path
import os
import secrets
import threading
import requests
from unittest.mock import patch

with TemporaryDirectory() as tmp:
    os.environ["WEEKLY_HOME"]=tmp
    import gpt_action as a
    paths = [str(Path(tmp)/name) for name in ["Desktop","D"]]
    for path in paths:
        Path(path).mkdir()
        (Path(path)/"meeting.txt").write_text("MPD "+Path(path).name,encoding="utf8")
    # Use a separate config directory, which is excluded from search.
    a.k.home = Path(tmp)/"config"
    key = secrets.token_urlsafe()
    assert len(a.schema("https://example.org")["paths"])==2
    with a.ThreadingHTTPServer(("127.0.0.1",0),a.Action) as server:
        server.service=a.SearchService(key,paths,["mock"])
        threading.Thread(target=server.serve_forever,daemon=True).start()
        url="http://127.0.0.1:"+str(server.server_port)
        assert requests.post(url+"/search").status_code==401
        def post(data,route="/search"):
            return requests.post(url+route,json=data,headers={"Authorization":"Bearer "+key},timeout=20)
        assert post({"question":"MPD","path":"/"}).status_code==400
        assert post({"question":"MPD"},"/run").status_code==404
        assert post({"job":"unknown"},"/result").status_code==404
        calls = []
        original = a.k.cases.sections
        def read(path,extract):
            calls.append(path.parent.name)
            return original(path,extract)
        def mail(*args):
            calls.append("mail")
            return [("Outlook","MPD 切片")]
        with patch("cases.messages",side_effect=mail),patch("cases.sections",side_effect=read):
            response=post({"question":"MPD"}).json()
            report=response["evidence"]
            assert calls == ["Desktop","D","mail"]
            assert report.index("meeting.txt") < report.index("MPD 切片")
            ppt=a.base64.b64decode(response["openaiFileResponse"][0]["content"])
            assert "MPD 切片" in a.k.extract("report.pptx",ppt)
            assert all(x in report for x in ("MPD Desktop","MPD D","MPD 切片")) and tmp not in report
        from concurrent.futures import Future
        f=Future()
        with patch.object(server.service.pool,"submit",return_value=f), patch.object(f,"result",side_effect=a.TimeoutError):
            a.k.cases.auth_pending.set()
            pending=post({"question":"MPD"}).json()
            a.k.cases.auth_pending.clear()
            assert "Microsoft" in pending["evidence"]
            assert pending["status"]=="pending"
        f.set_result({"status":"complete","evidence":"done"})
        assert post({"job":pending["job"]},"/result").json()["evidence"]=="done"
        server.shutdown()
print("OK")
