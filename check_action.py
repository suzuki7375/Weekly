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
        with patch("cases.messages",return_value=[("Outlook","MPD 切片")]):
            report=post({"question":"MPD"}).json()["evidence"]
            assert all(x in report for x in ("MPD Desktop","MPD D","MPD 切片")) and tmp not in report
        from concurrent.futures import Future
        f=Future()
        with patch.object(server.service.pool,"submit",return_value=f), patch.object(f,"result",side_effect=a.TimeoutError):
            pending=post({"question":"MPD"}).json()
            assert pending["status"]=="pending"
        f.set_result("done")
        assert post({"job":pending["job"]},"/result").json()["evidence"]=="done"
        server.shutdown()
print("OK")
