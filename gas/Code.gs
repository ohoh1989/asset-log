/**
 * ==========================================
 * 資產與證券損益紀錄工具 - Google Apps Script
 * 部署位置：目標 Google Sheet（用來存放歷史紀錄的試算表）
 * ==========================================
 */

// ★★★ 請修改以下設定常數 ★★★
const CONFIG = {
  // 1. 來源試算表的 ID（從來源 Google Sheet 網址列的 /d/ 與 /edit 之間複製）
  SOURCE_SPREADSHEET_ID: '請填入來源試算表ID',

  // 2. 來源試算表的分頁名稱（放有 N2 總資產、O2 證券損益的那個分頁）
  SOURCE_SHEET_NAME: '請填入來源分頁名稱',

  // 3. 要讀取的儲存格座標
  CELL_TOTAL_ASSETS: 'N2',
  CELL_STOCK_PNL: 'O2',

  // 4. 目標試算表用來存歷史紀錄的分頁名稱（若不存在會自動建立）
  TARGET_SHEET_NAME: 'history',

  // 5. 時區設定
  TIMEZONE: 'Asia/Taipei'
};

/**
 * 處理 GET 請求
 * - 預設 (無參數)：回傳所有歷史紀錄給前端畫圖
 * - ?action=snapshot：手動觸發抓取並覆蓋/寫入當日紀錄
 */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'history';

    if (action === 'snapshot') {
      const record = recordSnapshot(true); // 手動觸發：force = true（週末也可強制補抓）
      const history = getHistoryData();
      return createJsonResponse({
        status: 'ok',
        action: 'snapshot',
        updated: record,
        data: history
      });
    }

    const history = getHistoryData();
    return createJsonResponse({
      status: 'ok',
      action: 'history',
      data: history
    });

  } catch (err) {
    return createJsonResponse({
      status: 'error',
      message: err.message
    });
  }
}

/**
 * 核心函式：從來源 Sheet 讀取 N2/O2，寫入目標 Sheet 的 history 分頁
 * - 綁定給「時間驅動觸發條件」執行時，請直接選擇此函式（recordSnapshot）
 * - @param {boolean} force - 是否強制執行（忽略週末檢查）。觸發器呼叫時預設為 false
 */
function recordSnapshot(force = false) {
  const now = new Date();
  const dayOfWeek = now.getDay(); // 0 = 週日, 6 = 週六

  // 自動排程模式：遇到週末跳過不抓（平日國定假日照抓）
  if (!force && (dayOfWeek === 0 || dayOfWeek === 6)) {
    Logger.log('今日為週末，略過自動抓取。');
    return { skipped: true, reason: 'weekend' };
  }

  // 1. 讀取來源 Sheet
  const sourceSS = SpreadsheetApp.openById(CONFIG.SOURCE_SPREADSHEET_ID);
  const sourceSheet = sourceSS.getSheetByName(CONFIG.SOURCE_SHEET_NAME);
  if (!sourceSheet) {
    throw new Error(`找不到來源分頁：「${CONFIG.SOURCE_SHEET_NAME}」`);
  }

  const rawAssets = sourceSheet.getRange(CONFIG.CELL_TOTAL_ASSETS).getValue();
  const rawPnl = sourceSheet.getRange(CONFIG.CELL_STOCK_PNL).getValue();

  const totalAssets = parseNumber(rawAssets);
  const stockPnl = parseNumber(rawPnl);

  // 2. 取得或建立目標分頁
  const targetSS = SpreadsheetApp.getActiveSpreadsheet();
  let targetSheet = targetSS.getSheetByName(CONFIG.TARGET_SHEET_NAME);
  if (!targetSheet) {
    targetSheet = targetSS.insertSheet(CONFIG.TARGET_SHEET_NAME);
    targetSheet.appendRow(['日期', '總資產', '證券損益']);
  }

  const todayStr = Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyyy-MM-dd');

  // 3. 檢查是否已有今天的紀錄（有則覆蓋，無則新增）
  const lastRow = targetSheet.getLastRow();
  let foundRowIndex = -1;

  if (lastRow >= 2) {
    const dateValues = targetSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < dateValues.length; i++) {
      const cellDate = formatCellDate(dateValues[i][0]);
      if (cellDate === todayStr) {
        foundRowIndex = i + 2; // 轉回實際列號
        break;
      }
    }
  }

  if (foundRowIndex > 0) {
    targetSheet.getRange(foundRowIndex, 2, 1, 2).setValues([[totalAssets, stockPnl]]);
  } else {
    targetSheet.appendRow([todayStr, totalAssets, stockPnl]);
  }

  return {
    date: todayStr,
    totalAssets: totalAssets,
    stockPnl: stockPnl,
    mode: foundRowIndex > 0 ? 'updated' : 'inserted'
  };
}

/**
 * 讀取目標 Sheet 的所有歷史紀錄並依日期排序
 */
function getHistoryData() {
  const targetSS = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheet = targetSS.getSheetByName(CONFIG.TARGET_SHEET_NAME);
  if (!targetSheet || targetSheet.getLastRow() < 2) {
    return [];
  }

  const rows = targetSheet.getRange(2, 1, targetSheet.getLastRow() - 1, 3).getValues();
  const result = rows
    .filter(row => row[0] !== '')
    .map(row => ({
      date: formatCellDate(row[0]),
      totalAssets: parseNumber(row[1]),
      stockPnl: parseNumber(row[2])
    }))
    .sort((a, b) => a.date.localeCompare(b.date));

  return result;
}

/**
 * 數字清理工具（處理可能包含逗號或字串格式的數字）
 */
function parseNumber(val) {
  if (typeof val === 'number') return val;
  const cleaned = String(val).replace(/,/g, '').trim();
  const num = Number(cleaned);
  return isNaN(num) ? 0 : num;
}

/**
 * 日期格式化工具（統一轉成 yyyy-MM-dd）
 */
function formatCellDate(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  }
  return String(val).trim();
}

/**
 * 回傳 JSON 格式
 */
function createJsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
