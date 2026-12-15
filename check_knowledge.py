from tempfile import TemporaryDirectory
from pathlib import Path
from unittest.mock import MagicMock, patch as kpatch
import os

with TemporaryDirectory() as temp:
    os.environ["WEEKLY_HOME"] = temp
    import knowledge as k
    root = k.tk.Tk()
    desk = k.Desk(root)
    assert "1.6T Project" in root.title() and "v1.2" in root.title()
    book = next(w for w in root.winfo_children() if isinstance(w,k.ttk.Notebook))
    book.select(1)
    root.update()
    page = root.nametowidget(book.select())
    buttons = [b.cget("text") for row in page.winfo_children() for b in row.winfo_children()
               if isinstance(b,k.ttk.Button) and b.winfo_ismapped()]
    assert buttons == ["選擇路徑","匯入連結","移除所選來源"], buttons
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
        with kpatch("knowledge.filedialog.askdirectory",return_value=source):
            desk.folder()
            finish()
        assert desk.source_path.get() == source
        assert k.json.loads(k.state.read_text("utf8"))["source_path"] == source
        with kpatch("knowledge.filedialog.askdirectory",return_value="") as picker:
            desk.folder()
            assert picker.call_args.kwargs["initialdir"] == Path(source)
            assert desk.source_path.get() == source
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
        k.upload(cfg)
        k.upload(cfg)
        assert k.drive.return_value.create.call_count == 1
        item.write_text("changed")
        k.upload(cfg)
        assert k.drive.return_value.create.call_count == 2
    root.destroy()
    print("OK")
