# Weekly 個人知識庫

在存放資料的電腦上安裝含 Tk 的 Python 3.12，於專案目錄執行

```
python -m venv .venv
```

Windows 執行 `.venv\Scripts\activate.bat`（cmd），macOS 或 Linux 執行 `source .venv/bin/activate`。接著執行

```
python -m pip install -r knowledge.txt
python knowledge.py
```

- 在「資料來源」按「選擇路徑」即可匯入資料夾及子資料夾，程式會記住上次路徑並保留先前匯入的內容，或輸入公開靜態網頁及 Drive 單檔連結。資料是匯入時的快照，更新後請重新匯入。支援 UTF-8 文字、HTML、PDF 文字層、DOCX 和 PPTX 文字，不含圖片辨識。Google 試算表只讀第一張工作表。
- 在「知識問答」輸入關鍵字或問題，預設顯示最多六段相關原文。需要生成回答時，在啟動前設定 OPENAI_API_KEY 並勾選 AI 整理，會傳送問題、來源路徑或網址與摘錄，可能產生 API 費用。可編輯結果再匯出。
- 在 Google Cloud 啟用 Drive API，設定 OAuth 同意畫面及測試使用者，建立桌面應用程式用戶端並下載 JSON。於「帳戶設定」選取 JSON 並在 Google 登入。授權允許讀取 Drive 和建立應用程式檔案。授權失效時需重新登入。清除本機授權後如需撤銷存取，請到 Google 帳戶管理第三方連結。
- 在「上傳排程」選擇專用資料夾。預設目的地為我的雲端硬碟根目錄，指定資料夾須允許應用程式寫入。所有非隱藏一般檔案均會上傳，子目錄名稱以 __ 合併至檔名。請勿放入密碼、金鑰或不想分享的資料。每天或每週指定時間後每分鐘檢查，當日成功後停止，關閉程式期間不執行。只開一個實例。
- 本機資料與授權以明文保存在使用者目錄的 .weekly，請保護此目錄。可用 WEEKLY_HOME 指定私人目錄。雲端桌面只可看到雲端檔案。
- 有桌面顯示環境時執行 `python check_knowledge.py` 測試。測試使用暫存資料及模擬 Drive。
