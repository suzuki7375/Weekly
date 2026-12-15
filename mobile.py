"""Private question and export endpoint for Tailscale Serve."""
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from tempfile import TemporaryDirectory
import secrets
import knowledge as k

code = secrets.token_hex(8)
page = """<!doctype html><html lang="zh-Hant"><meta charset=utf-8>
<meta name=viewport content="width=device-width,initial-scale=1">
<title>1.6T Project</title>
<style>
body{margin:auto;padding:24px;max-width:650px;background:#edf3f7;color:#17344b;font:16px/1.7 system-ui}
header{font-weight:bold;letter-spacing:2px;color:#06796d}
input,textarea,button{font:inherit;padding:12px;border:1px solid #cedae4;border-radius:10px}
input[type=password],textarea{box-sizing:border-box;width:100%;margin:8px 0}
button{background:#076d66;color:white;cursor:pointer}pre{white-space:pre-wrap;overflow-wrap:anywhere;background:white;border-radius:16px;padding:18px;font:inherit}
</style><header>1.6T PROJECT　/　02</header><h1>知識問答</h1>
<form id="ask"><input type=password id="key" placeholder="電腦顯示的連線碼" required>
<textarea id="question" rows=3 maxlength=500 placeholder="想查什麼？" required></textarea>
<label><input type=checkbox id="ai"> OpenAI 整理（傳送問題、摘錄及來源）</label>
<p><button>搜尋並回答</button></p></form>
<pre id="result">送出問題後才會搜尋電腦設定的兩個路徑及已加入的連結。</pre>
<div id="files" hidden><button onclick="downloadFile('docx')">下載 Word</button>
<button onclick="downloadFile('pptx')">下載 PowerPoint</button></div>
<script>
const el=id=>document.getElementById(id)
let report
async function send(path,data){
 const r=await fetch('/'+path,{method:'POST',headers:{'X-Code':el('key').value.trim(),'Content-Type':'application/json'},body:JSON.stringify(data)})
 if(!r.ok)throw Error(r.status===403?'請確認連線碼':'處理失敗，請確認電腦連線')
 return r
}
el('ask').onsubmit=async e=>{
 e.preventDefault()
 const b=e.submitter
 if(b)b.disabled=true
 el('files').hidden=true
 el('result').textContent='正在搜尋電腦中的文件…'
 try{
 const q=el('question').value
 const r=await send('ask',{q,ai:el('ai').checked})
 report={q,body:await r.text()}
 el('result').textContent=report.body
 el('files').hidden=false
 }catch(err){el('result').textContent=err.message}
 finally{if(b)b.disabled=false}
}
async function downloadFile(ext){
 try{
 const a=document.createElement('a')
 a.href=URL.createObjectURL(await (await send(ext,report)).blob())
 a.download='1.6T-Report.'+ext
 a.click()
 setTimeout(()=>URL.revokeObjectURL(a.href),60000)
 }catch(err){alert(err.message)}
}
</script></html>"""


class Handler(BaseHTTPRequestHandler):
    def reply(self,data,mime="text/plain; charset=utf-8"):
        self.send_response(200)
        self.send_header("Cache-Control","no-store")
        self.send_header("X-Frame-Options","DENY")
        self.send_header("Content-Type",mime)
        self.send_header("Content-Length",str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        self.reply(page.encode(),"text/html; charset=utf-8")

    def do_POST(self):
        if not secrets.compare_digest(self.headers.get("X-Code","").encode(),code.encode()):
            return self.send_error(403)
        try:
            size = int(self.headers.get("Content-Length","0"))
            if not 0 < size < 100000:
                return self.send_error(400)
            data = k.json.loads(self.rfile.read(size))
            q = data["q"].strip()
            if not q or len(q)>500:
                return self.send_error(400)
            if self.path == "/ask":
                cfg = k.json.loads(k.state.read_text("utf8")) if k.state.exists() else {"docs":{}}
                return self.reply(k.search(cfg,q,data.get("ai") is True).encode())
            if self.path in ("/docx","/pptx"):
                with TemporaryDirectory() as tmp:
                    path = k.Path(tmp)/("report."+self.path[1:])
                    k.export(path,q,data["body"])
                    return self.reply(path.read_bytes(),"application/octet-stream")
            self.send_error(404)
        except Exception:
            self.send_error(500)


if __name__ == "__main__":
    server = ThreadingHTTPServer(("127.0.0.1",8765),Handler)
    print("Phone access code:",code,flush=True)
    server.serve_forever()
