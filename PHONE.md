# 5G 手機連線（VS Code 私人連接埠）

本機已裝好 v5.2 的 Windows 電腦可直接使用。此啟動器不執行 pip，不安裝 EXE 或擴充套件。流量會經過 Microsoft Dev Tunnels。請確認公司允許此服務和搜尋範圍。

1. 將更新包解壓至 Documents 下的 Project-5.2，替換 mobile.py。關閉舊的手機服務，保留 Outlook。
2. 雙擊 Phone-VSCode.bat，等到顯示 Phone access code。勿分享連線碼，每次重啟會更換。
3. 電腦開啟桌面版 VS Code。按 Ctrl+Shift+P，選 Ports: Focus on Ports View，選 Forward a Port，輸入 8765。依提示登入 GitHub，確認 Visibility 為 Private。
4. 複製 Forwarded Address 到手機瀏覽器，以相同 GitHub 帳號登入，輸入連線碼。關閉 Wi-Fi 後按「測試連線」。此測試不讀取資料。
5. 若要讀信，在電腦 Local.bat 的帳戶設定勾選「允許手機網頁搜尋傳統 Outlook」並儲存。手機按「今天最新郵件主旨」。一般搜尋可勾選 Outlook，桌面和 D 槽使用原本的設定。截圖需另有 OCR 套件。
6. 需要 ChatGPT 整理時，只複製公司允許外傳的結果到 ChatGPT。Private 網址需要互動登入，無法直接作為 GPT Action。不要改成 Public。若公司停用轉送，請聯絡 IT。
7. 保持電腦連網不睡眠，保留 VS Code 和命令視窗。結束時在 Ports 停止轉送並關閉命令視窗。此方式不會自動常駐。

官方說明 https://code.visualstudio.com/docs/debugtest/port-forwarding
