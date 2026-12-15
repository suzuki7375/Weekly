"""Run the local UI and loopback web services as one application."""
import threading
from http.server import ThreadingHTTPServer
import knowledge as k
import mobile
import resident
import gpt_action


def start(servers, port, handler, service=None):
    server = ThreadingHTTPServer(("127.0.0.1",port),handler)
    server.service = service
    threading.Thread(target=server.serve_forever,daemon=True).start()
    servers.append(server)
    return server


def launch(root,port=8765):
    servers = []
    bar = k.ttk.Frame(root,padding=7)
    bar.pack(side="bottom",fill="x")
    try:
        start(servers,port,mobile.Handler)
        k.ttk.Label(bar,text="手機服務已啟動  ·  VS Code 私人轉送 8765  ·  連線碼 ").pack(side="left")
        field = k.ttk.Entry(bar,width=19,state="readonly",show="•",
                            textvariable=mobile_key(root))
        field.pack(side="left")
        def reveal():
            field.configure(show="")
            root.after(20000,lambda:field.configure(show="•"))
        k.ttk.Button(bar,text="顯示 20 秒",command=reveal).pack(side="left")
    except OSError:
        k.ttk.Label(bar,text="手機服務無法啟動。請關閉占用 8765 的舊版手機服務，再重新啟動。").pack(side="left")
    if (k.home/"action.dpapi").is_file():
        try:
            key,paths,mail = resident.load(k.home)
            svc = gpt_action.SearchService(key,paths,"classic" if mail=="classic" else None)
            start(servers,8766,gpt_action.Action,svc)
            status = "Actions 本機已啟動"
        except OSError:
            status = "Actions 8766 請檢查常駐服務"
        except Exception:
            status = "Actions 設定無法讀取"
        k.ttk.Label(bar,text=status).pack(side="right")
    desk = k.Desk(root)
    root.geometry("1040x780")
    def close():
        for server in servers:
            server.shutdown()
            server.server_close()
        root.destroy()
    root.protocol("WM_DELETE_WINDOW",close)
    return desk,servers,close


def mobile_key(root):
    root.phone_key = k.tk.StringVar(root,value=mobile.code)
    return root.phone_key


if __name__=="__main__":
    window = k.tk.Tk()
    app = launch(window)
    window.mainloop()
