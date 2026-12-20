/**
 * asset-log 後端腳本 (Google Apps Script)
 * 功能：
 * 1. 每日下午排程自動讀取來源試算表 N2 (總資產) 與 O2 (證券損益)，四捨五入寫入 history 分頁
 * 2. 自動略過週末（週六、週日），無論是時間驅動排程或前端手動更新按鈕皆遵守此規則
 * 3. 提供 Web App API (doGet) 給 GitHub Pages 前端讀取歷史紀錄與觸發更新
 */

const CONFIG = {
  // 【必填】請換成你的「來源試算表」ID（網址 /d/ 和 /edit 中間那串）
  SOURCE_SHEET_ID: '請填寫你的來源試算表ID',
  // 來源分頁名稱（若不指定則預設讀取第一個分頁）
  SOURCE_SHEET_NAME: '',
  // 來源儲存格位置
  CELL_TOTAL_ASSETS: 'N2',
  CELL_STOCK_PNL: 'O2',

  // 目標試算表內紀錄歷史的分頁名稱
  HISTORY_SHEET_NAME: 'history',
  // 時區（台灣）
  TIMEZONE: 'Asia/Taipei'
};

/**
 * Web App 進入點 (GET)
 * - ?action=history  -> 讀取 history 分頁所有紀錄
 * - ?action=snapshot -> 嘗試記錄今日數據（週末自動略過），並回傳最新紀錄
 */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'history';

    if (action === 'snapshot') {
      // 傳入 false：手動按更新也遵守「週末不記錄」規則
      recordSnapshot(false);
    }

    return buildJsonResponse({
      status: 'ok',
      data: getHistoryData()
    });
  } catch (err) {
    return buildJsonResponse({
      status: 'error',
      message: err.message || String(err)
    });
  }
}

/**
 * 記錄當日快照（供時間驅動觸發條件或 doGet 呼叫）
 * @param {boolean|Object} force - 只有嚴格傳入 true 才會強制無視週末；GAS 排程會傳入事件物件，會被視為非強制
 */
function recordSnapshot(force) {
  const now = new Date();
  const dayOfWeek = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, 'u')); // 1=週一 ... 6=週六, 7=週日

  // 嚴格比對 force !== true，避免 GAS 觸發器自動傳入的事件物件被誤判為 true
  if (force !== true && (dayOfWeek === 6 || dayOfWeek === 7)) {
    Logger.log('今日為週末，已略過記錄。');
    return;
  }

  const todayStr = Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyyy-MM-dd');

  // 1. 開啟來源試算表並讀取數值
  const sourceSs = SpreadsheetApp.openById(CONFIG.SOURCE_SHEET_ID);
  const sourceSheet = CONFIG.SOURCE_SHEET_NAME
    ? sourceSs.getSheetByName(CONFIG.SOURCE_SHEET_NAME)
    : sourceSs.getSheets()[0];

  if (!sourceSheet) {
    throw new Error('找不到來源分頁');
  }

  // 強制刷新快取並讀取
  SpreadsheetApp.flush();
  const rawAssets = sourceSheet.getRange(CONFIG.CELL_TOTAL_ASSETS).getValue();
  const rawPnl = sourceSheet.getRange(CONFIG.CELL_STOCK_PNL).getValue();

  const totalAssets = Math.round(parseNumber(rawAssets));
  const stockPnl = Math.round(parseNumber(rawPnl));

  // 2. 取得或建立目標試算表的 history 分頁
  const targetSheet = getOrCreateHistorySheet();
  const lastRow = targetSheet.getLastRow();

  // 3. 檢查是否已存在今天的紀錄（同日則覆蓋，否則新增）
  if (lastRow >= 2) {
    const dates = targetSheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    for (let i = 0; i < dates.length; i++) {
      if (String(dates[i][0]).trim() === todayStr) {
        const rowIndex = i + 2;
        targetSheet.getRange(rowIndex, 2, 1, 2).setValues([[totalAssets, stockPnl]]);
        Logger.log(`已覆蓋 ${todayStr} 數據：總資產=${totalAssets}, 證券損益=${stockPnl}`);
        return;
      }
    }
  }

  targetSheet.appendRow([todayStr, totalAssets, stockPnl]);
  Logger.log(`已新增 ${todayStr} 數據：總資產=${totalAssets}, 證券損益=${stockPnl}`);
}

/**
 * 讀取 history 分頁並轉為陣列物件
 */
function getHistoryData() {
  const sheet = getOrCreateHistorySheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  const result = [];

  for (let i = 0; i < values.length; i++) {
    const rawDate = values[i][0];
    if (!rawDate) continue;

    let dateStr = '';
    if (rawDate instanceof Date) {
      dateStr = Utilities.formatDate(rawDate, CONFIG.TIMEZONE, 'yyyy-MM-dd');
    } else {
      dateStr = String(rawDate).trim();
    }

    result.push({
      date: dateStr,
      totalAssets: Math.round(parseNumber(values[i][1])),
      stockPnl: Math.round(parseNumber(values[i][2]))
    });
  }

  // 確保依日期由舊到新排序
  result.sort((a, b) => a.date.localeCompare(b.date));
  return result;
}

/**
 * 取得或初始化 history 分頁
 */
function getOrCreateHistorySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.HISTORY_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.HISTORY_SHEET_NAME);
    sheet.appendRow(['日期', '總資產', '證券損益']);
  }
  return sheet;
}

/**
 * 安全將儲存格內容轉為數值（排除千分位逗號與貨幣符號）
 */
function parseNumber(val) {
  if (typeof val === 'number') return val;
  if (!val) return 0;
  const cleaned = String(val).replace(/[,$\sNT元]/gi, '');
  const num = Number(cleaned);
  return isNaN(num) ? 0 : num;
}

/**
 * 回傳 JSON 格式回應
 */
function buildJsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

