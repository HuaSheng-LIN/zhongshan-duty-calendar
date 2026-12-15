# 中山分隊勤務月曆

給隊員用的個人勤務月曆。每個人在自己手機上標上班、休假、夜救、值宿和備註，資料只存在自己手機的瀏覽器裡，彼此看不到、互不影響。點日期可看當天勤務表中自己的時段（只顯示番號）。

## 檔案
- index.html：整個 app。`DUTY_URL` 填 Apps Script 網址；空白時顯示「範例資料」。
- manifest.webmanifest、sw.js、icon-*.png：加到主畫面、離線開啟用。
- apps-script/Code.gs：讀「勤務暨火警任務編組表」的「勤務表（YYYY-MM）」分頁，回傳日期、時段、番號和番號對照的姓名；要通關碼才給，姓名不放在網站程式裡。
- 同一支 Apps Script 也用 ?day=YYYY-MM-DD 讀雲端硬碟「每日勤務分配表」資料夾裡當天的 xlsx，回傳附記、備註和檔案連結，讓網站顯示備註並提供「原始完整Excel」分頁。
- 推播通知：Apps Script 每 15 分鐘比對勤務表，透過 Firebase 雲端通訊只通知時段有變動的人。Firebase 設定和金鑰放在 Apps Script 的指令碼屬性，不放在這裡。

## 規則
- 上班／休假二選一；夜救／值宿二選一，標了就算上班；標休假會清掉夜救／值宿。
- 「照勤務表標記」：有任何時段就是上班；22:00 到翌日 08:00 之間排緊急救護＝夜救、排值班＝值宿。
- 沒有勤務表不算休假。

## 上線步驟
1. script.google.com 新增專案，貼上 apps-script/Code.gs，存檔。
2. 專案設定 → 指令碼屬性 → 新增 `PASSCODE`＝分隊通關碼。
3. 執行 `testThisMonth`，允許讀取試算表的授權；執行紀錄應列出本月的日期。
4. 部署 → 新增部署 → 網頁應用程式；執行身分「我」，存取「所有人」；複製 /exec 網址。
5. 把網址填進 index.html 的 `DUTY_URL`，推到這個儲存庫（GitHub Pages：main 分支根目錄）。
   網址：https://huasheng-lin.github.io/zhongshan-duty-calendar/
