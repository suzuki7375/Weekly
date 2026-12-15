"""Private question and export endpoint for private port forwarding."""
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from tempfile import TemporaryDirectory
import secrets, base64, cases
import knowledge as k

code = secrets.token_hex(8)
page = r"""<!doctype html><html lang="zh-Hant"><meta charset=utf-8>
<meta name=viewport content="width=device-width,initial-scale=1">
<title>1.6T Project</title>
<style>
body{margin:auto;padding:24px;max-width:650px;background:#edf3f7;color:#17344b;font:16px/1.7 system-ui}
header{font-weight:bold;letter-spacing:2px;color:#06796d}
input,textarea,button{font:inherit;padding:12px;border:1px solid #cedae4;border-radius:10px}
input[type=password],textarea{box-sizing:border-box;width:100%;margin:8px 0}
button{background:#076d66;color:white;cursor:pointer}pre{white-space:pre-wrap;overflow-wrap:anywhere;background:white;border-radius:16px;padding:18px;font:inherit}
</style><header>1.6T PROJECT　/　5.4.1</header><h1>知識問答</h1>
<form id="ask"><input type=password id="key" placeholder="電腦顯示的連線碼" required>
<p><button type="button" onclick="testPhone()">測試連線</button>
<button type="button" id="latest">今天最新郵件主旨</button></p>
<pre id="feedback" role="status" aria-live="polite" hidden></pre>
<textarea id="question" rows=3 maxlength=2500 placeholder="想查什麼？" required></textarea>
<label>辨識截圖（先輸入連線碼）<input type=file accept="image/png,image/jpeg,image/webp" id="pic" style="width:92%"></label>
<p><label><input type=checkbox id="mail"> 查傳統 Outlook（需在電腦開啟）</label></p>
<label><input type=checkbox id="ai"> OpenAI 整理（傳送問題、摘錄及來源）</label>
<p><button>搜尋並回答</button></p></form>
<pre id="result">送出問題後才會搜尋電腦設定的兩個路徑及已加入的連結。</pre>
<div id="files" hidden><p><button onclick="copyResult(true)">複製短答</button>
<button onclick="copyResult(false)">複製含出處結果</button></p><small id="copied"></small><br><button onclick="downloadFile('docx')">下載 Word</button>
<button onclick="downloadFile('pptx')">下載 PowerPoint</button></div>
<script>
const el=id=>document.getElementById(id)
let report
async function send(path,data,signal){
 const r=await fetch('/'+path,{signal,method:'POST',headers:{'X-Code':el('key').value.trim(),'Content-Type':'application/json'},body:JSON.stringify(data)})
 if(r.redirected || r.headers.get('content-type')?.includes('text/html') && r.ok)throw Error('請重新登入 GitHub 並重整頁面')
 if(!r.ok)throw Error(r.status===403?'請確認連線碼':'處理失敗，請確認電腦連線')
 return r
}
async function quick(mail){
 const msg=el('feedback')
 msg.hidden=false
 el('files').hidden=true
 el('result').textContent=''
 if(!el('key').value.trim()){
   msg.textContent='請先輸入電腦顯示的連線碼。'
   return
 }
 const buttons=document.querySelectorAll('#ask button')
 buttons.forEach(btn=>btn.disabled=true)
 msg.textContent=mail?'正在讀取 Outlook 主旨，請稍候…':'正在測試連線…'
 const controller=new AbortController()
 const timer=setTimeout(()=>controller.abort(),20000)
 try{
   const q='今天最新郵件主旨'
   const response=await send(mail?'ask':'ping',mail?{q,mail:true,ai:false}:{},controller.signal)
   const body=await response.text()
   msg.textContent=body
   if(mail && body.startsWith('結論｜')){
     report={q,body}
     el('copied').textContent=''
     el('files').hidden=false
   }
 }catch(err){
   msg.textContent=err.name==='AbortError'?'等待逾時，請檢查電腦 Outlook 是否有存取提示，再重試。':err.message
 }finally{
   clearTimeout(timer)
   buttons.forEach(btn=>btn.disabled=false)
 }
}
function testPhone(){return quick(false)}
el('latest').addEventListener('click',()=>quick(true))
async function copyResult(short){
 const text=short ? report.body.split('\n')[0].replace(/^結論｜/,'') : report.body
 try{
 await navigator.clipboard.writeText(text)
 el('copied').textContent='已複製，分享前請確認內容可外傳。'
 }catch{el('copied').textContent='瀏覽器限制複製，請長按文字選取。'}
}
el('pic').onchange=async e=>{
 el('feedback').hidden=true
 const f=e.target.files[0]
 if(!f)return
 if(f.size>8388608)return alert('圖片上限 8 MB')
 const reader=new FileReader()
 reader.onload=async()=>{
 try{
 el('result').textContent='電腦正在辨識截圖…'
 const r=await send('ocr',{image:reader.result.split(',')[1]})
 el('question').value+=' '+await r.text()
 el('result').textContent='確認辨識內容後再送出'
 }catch(err){el('result').textContent=err.message}
 }
 reader.readAsDataURL(f)
}
el('ask').onsubmit=async e=>{
 e.preventDefault()
 el('feedback').hidden=true
 el('copied').textContent=''
 const b=e.submitter
 if(b)b.disabled=true
 el('files').hidden=true
 el('result').textContent='正在搜尋電腦中的文件…'
 try{
 const q=el('question').value
 const mail=el('mail').checked,ai=el('ai').checked
 if(mail&&ai&&!confirm('確認已獲准將郵件摘錄傳送至 OpenAI？'))return
 const r=await send('ask',{q,ai,mail})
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
            if not 0 < size < (12000000 if self.path=="/ocr" else 100000):
                return self.send_error(400)
            data = k.json.loads(self.rfile.read(size))
            if self.path=="/ping":
                return self.reply("已連上 1.6T Project，此測試未讀取文件或郵件。".encode())
            if self.path=="/ocr":
                return self.reply(cases.recognize(base64.b64decode(data["image"],validate=True)).encode())
            q = data["q"].strip()
            if self.path=="/ask" and q=="今天最新郵件主旨" and not data.get("mail"):
                return self.reply("請勾選查傳統 Outlook。".encode())
            if not q or len(q)>2500:
                return self.send_error(400)
            if self.path == "/ask":
                cfg = k.json.loads(k.state.read_text("utf8")) if k.state.exists() else {"docs":{}}
                mail = None
                if data.get("mail") is True:
                    if not cfg.get("classic_mobile"):
                        return self.reply("請先在電腦帳戶設定允許手機搜尋 Outlook 並儲存。".encode())
                    mail = "classic"
                return self.reply(k.search(cfg,q,data.get("ai") is True,mail).encode())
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
