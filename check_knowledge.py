from tempfile import TemporaryDirectory
from pathlib import Path
from unittest.mock import MagicMock, patch as kpatch
import os

with TemporaryDirectory() as temp:
    os.environ["WEEKLY_HOME"] = temp
    import sys
    blocked = dict.fromkeys(["google.oauth2", "google_auth_oauthlib", "googleapiclient"])
    with kpatch.dict(sys.modules,blocked):
        import knowledge as k
        for fn,args in [(k.drive,()),(k.connect,("unused",)),(k.upload_media,("unused",))]:
            try:
                fn(*args)
            except RuntimeError as error:
                assert str(error) == k.DRIVE_ERROR
            else:
                raise AssertionError("Missing Drive dependencies not reported")
    import knowledge as k
    root = k.tk.Tk()
    desk = k.Desk(root)
    assert "1.6T Project" in root.title() and "v5.5" in root.title()
    book = next(w for w in root.winfo_children() if isinstance(w,k.ttk.Notebook))
    book.select(1)
    root.update()
    page = root.nametowidget(book.select())
    buttons = [b.cget("text") for row in page.winfo_children() for b in row.winfo_children()
               if isinstance(b,k.ttk.Button) and b.winfo_ismapped()]
    assert buttons == ["選擇路徑 1","選擇路徑 2","匯入連結","移除所選來源"], buttons
    def finish():
        def poll():
            if desk.busy:
                root.after(20,poll)
            else:
                root.quit()
        root.after(20,poll)
        root.mainloop()
        root.update()
        assert "失敗 ·" not in desk.status.get(), desk.status.get()
    with TemporaryDirectory() as source:
        item = Path(source)/"meeting.txt"
        item.write_text("會議時間星期五",encoding="utf8")
        assert len(desk.paths)==2 and desk.paths[1].get()=="D:\\"
        with kpatch("knowledge.filedialog.askdirectory",return_value=source), kpatch("knowledge.os.walk") as walk:
            desk.folder(0)
            desk.folder(1)
            walk.assert_not_called()
        assert not desk.docs
        item.write_text("會議時間改到星期五",encoding="utf8")
        desk.q.insert(0,"會議時間")
        desk.query()
        finish()
        result = desk.out.get("1.0","end")
        assert "星期五" in result and "meeting.txt" in result
        for ext in ("docx","pptx"):
            path = Path(temp)/("answer."+ext)
            k.export(path,"會議",result)
            assert "星期五" in k.extract(path.name,path.read_bytes())
        cfg = dict(day=2,time="09:00",sent={},folder=source,target="root")
        assert k.due(cfg,k.datetime(2026,12,14,9))
        assert not k.due(cfg,k.datetime(2026,12,15,9))
        k.drive = MagicMock()
        k.upload_media = MagicMock()
        k.upload(cfg)
        k.upload(cfg)
        assert k.drive.return_value.create.call_count == 1
        item.write_text("changed")
        k.upload(cfg)
        assert k.drive.return_value.create.call_count == 2
    root.destroy()
    import mobile, threading, requests
    with mobile.ThreadingHTTPServer(("127.0.0.1",0),mobile.Handler) as server:
        threading.Thread(target=server.serve_forever,daemon=True).start()
        url = "http://127.0.0.1:"+str(server.server_port)
        assert requests.post(url+"/ask").status_code==403
        headers={"X-Code":mobile.code}
        assert requests.post(url+"/ping",json={}).status_code==403
        assert "已連上" in requests.post(url+"/ping",headers=headers,json={}).text
        with kpatch("classic_mail.inbox",return_value="測試主旨") as inbox:
            query={"mail":True,"q":"今天最新郵件主旨"}
            assert "允許手機" in requests.post(url+"/ask",headers=headers,json=query).text
            inbox.assert_not_called()
            k.save(k.state,{"classic_mobile":True})
            assert "測試主旨" in requests.post(url+"/ask",headers=headers,json=query).text
            inbox.assert_called_once_with()
        with TemporaryDirectory() as source:
            k.save(k.state,{"roots":[source,source],"docs":{}})
            (Path(source)/"test.txt").write_text("預算五萬",encoding="utf8")
            data={"q":"預算"}
            data["body"]=requests.post(url+"/ask",headers=headers,json=data).text
            assert data["body"].startswith("結論") and "五萬" in data["body"]
            for ext in ("docx","pptx"):
                r=requests.post(url+"/"+ext,headers=headers,json=data)
                assert "五萬" in k.extract("report."+ext,r.content)
        server.shutdown()
    print("OK")
