# 資產與證券損益紀錄工具 (asset-log)

架構：GitHub Pages + Google Apps Script + Google Sheets

## 1. 後端設定（目標 Google Sheet）
1. 建立一個新的 Google Sheet（作為「目標 Sheet」）。
2. 點選「擴充功能」→「Apps Script」，貼上 `gas/Code.gs`。
3. 修改 `CONFIG` 區塊中的常數：
   - `SOURCE_SPREADSHEET_ID`：來源試算表 ID
   - `SOURCE_SHEET_NAME`：來源分頁名稱（需包含 `N2` 總資產、`O2` 證券損益）
4. 點選右上角「部署」→「新增部署作業」：
   - 類型：網頁應用程式
   - 執行身分：**我**
   - 誰可以存取：**所有人**
5. 複製產生的 Web App URL。

## 2. 設定每日自動抓取（GAS 觸發條件）
1. 在 Apps Script 左側選單點選「觸發條件（鬧鐘圖示）」。
2. 點選右下角「新增觸發條件」：
   - 選擇要執行的函式：`recordSnapshot`
   - 選取活動來源：時間驅動
   - 時間類型：日計時器（例如：**下午 4 點至 5 點**）
3. 儲存後，平日收盤後會自動抓取（程式已內建跳過六日，平日國定假日照抓）。

## 3. 前端部署（GitHub Pages）
1. 將 `index.html` 中的 `GAS_URL` 換成步驟 1 取得的網址。
2. 推送到 GitHub Repository，開啟 GitHub Pages。
3. 使用 iPhone Safari 開啟網址 → 點選分享 →「加入主畫面」。
