import os
import tempfile
import requests
from socket import create_connection

with tempfile.TemporaryDirectory() as folder:
    os.environ["WEEKLY_HOME"] = folder
    import launcher as app
    root = app.k.tk.Tk()
    desk,servers,close = app.launch(root,0)
    root.update()
    assert root.winfo_ismapped() and "5.5" in root.title()
    addr = servers[0].server_address
    url = "http://%s:%s/ping" % addr
    assert requests.post(url,json={},timeout=3).status_code==403
    assert "已連上" in requests.post(url,json={},headers={"X-Code":root.phone_key.get()},timeout=3).text
    close()
    try:
        create_connection(addr,timeout=1)
    except ConnectionRefusedError:
        print("Desktop + mobile + shutdown OK")
    else:
        raise AssertionError("Server still running")
