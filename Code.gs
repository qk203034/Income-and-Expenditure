/**
 * 個人記帳與投資管理系統 — Google Apps Script 後端 API (Code.gs) v2.1-cash
 * 升級重點：
 * 1. 支援 14 欄新版「股市投資紀錄」：自動偵測 KPI 期初可用資金 (K5) 與目前可使用資金 (M5)、
 *    流水帳 M 欄「目前可使用資金」公式與 N 欄「備註」，寫入交易時絕不覆蓋 M 欄公式（相容舊版 13 欄）。
 * 2. 新增「更新期初可用資金」（updateInitialCash），可從手機 App 直接修改 K5 並即時重算目前可使用資金。
 * 3. 維持動態偵測列號、新增標的自動建檔、編輯標的欄位與多層股價備援。
 * 對應分頁：收入支出表 / 股市投資紀錄 / 各銀行帳戶存款
 */
const API_VERSION = 'v2.1-cash';
const API_TOKEN = '19700910'; // ★ 安全鎖：專屬存取密碼
const DRIVE_FOLDER_ID = '11CzlNOZ9rpvj67vkJdXS13rSZTgZD5HY'; // ★ 「收入支出表」雲端硬碟資料夾 ID

const SHEET_NAMES = {
  BUDGET: '收入支出表',
  STOCKS: '股市投資紀錄',
  BANKS: '各銀行帳戶存款',
};

const DEFAULT_CATEGORIES = [
  '房租', '電費', '醫療險+意外險', '郵局儲蓄險0214', '學貸',
  '電話費', '餐費', '交通費', '日常用品', '美容', '娛樂', '服飾', '其他'
];

function verifyToken_(token) {
  if (!API_TOKEN) return;
  if (String(token || '') !== String(API_TOKEN)) {
    throw new Error('存取密鑰錯誤（Unauthorized），請確認網頁設定頁的「專屬存取密鑰」與 Code.gs 一致');
  }
}

function listMonthSpreadsheets_() {
  const list = [];
  if (DRIVE_FOLDER_ID) {
    try {
      const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
      const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
      while (files.hasNext()) {
        const f = files.next();
        const name = f.getName();
        list.push({
          id: f.getId(),
          name: name,
          sortKey: parseMonthSortKey_(name),
          updatedAt: f.getLastUpdated().getTime(),
        });
      }
    } catch (e) {}
  }
  if (!list.length) {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) {
      list.push({
        id: active.getId(),
        name: active.getName(),
        sortKey: parseMonthSortKey_(active.getName()),
        updatedAt: Date.now(),
      });
    }
  }
  list.sort(function (a, b) {
    if (b.sortKey !== a.sortKey) return b.sortKey - a.sortKey;
    return b.updatedAt - a.updatedAt;
  });
  return list.map(function (item) {
    return { id: item.id, name: item.name };
  });
}

function parseMonthSortKey_(name) {
  const m = String(name || '').match(/(\d{4})\D+(\d{1,2})/);
  return m ? Number(m[1]) * 100 + Number(m[2]) : 0;
}

function resolveSpreadsheet_(requestedId, availableSheets) {
  const sheets = availableSheets || listMonthSpreadsheets_();
  let targetId = String(requestedId || '').trim();
  if (!targetId && sheets.length) targetId = sheets[0].id;
  return targetId ? SpreadsheetApp.openById(targetId) : SpreadsheetApp.getActiveSpreadsheet();
}

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    verifyToken_(p.token);
    const action = String(p.action || 'getAll');

    if (action === 'lookupStock') {
      const meta = lookupTaiwanStockMeta_(p.symbol);
      return jsonResponse({
        ok: true,
        apiVersion: API_VERSION,
        action: 'lookupStock',
        stock: meta,
      });
    }

    const availableSheets = listMonthSpreadsheets_();
    const ss = resolveSpreadsheet_(p.sheetId, availableSheets);
    if (action === 'ping') {
      return jsonResponse({
        ok: true,
        apiVersion: API_VERSION,
        spreadsheetId: ss.getId(),
        spreadsheetName: ss.getName(),
        availableSheets: availableSheets,
        syncedAt: new Date().toISOString(),
      });
    }
    return jsonResponse(readAllData_(ss, availableSheets));
  } catch (err) {
    return jsonResponse({
      ok: false,
      apiVersion: API_VERSION,
      error: err && err.message ? err.message : String(err),
    });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    verifyToken_(payload.token);
    const availableSheets = listMonthSpreadsheets_();
    const ss = resolveSpreadsheet_(payload.sheetId, availableSheets);

    let message = '已成功寫入試算表';
    if (payload.action === 'addExpense') message = handleAddExpense_(ss, payload);
    else if (payload.action === 'updateIncome') message = handleUpdateIncome_(ss, payload);
    else if (payload.action === 'addTransaction') message = handleAddTransaction_(ss, payload);
    else if (payload.action === 'addStockHolding') message = handleAddStockHolding_(ss, payload);
    else if (payload.action === 'updateStockHolding') message = handleUpdateStockHolding_(ss, payload);
    else if (payload.action === 'updateStockPrice') message = handleUpdateStockPrice_(ss, payload);
    else if (payload.action === 'syncStockPrices') message = handleSyncStockPrices_(ss);
    else if (payload.action === 'updateInitialCash') message = handleUpdateInitialCash_(ss, payload);
    else if (payload.action === 'updateBankBalance') message = handleUpdateBankBalance_(ss, payload);
    else throw new Error('不支援的操作類型：' + payload.action);

    SpreadsheetApp.flush();
    const freshData = readAllData_(ss, availableSheets);
    freshData.message = message;
    return jsonResponse(freshData);
  } catch (err) {
    return jsonResponse({
      ok: false,
      apiVersion: API_VERSION,
      error: err && err.message ? err.message : String(err),
    });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

/* ============================================================================
 * 動態偵測「股市投資紀錄」表格邊界（徹底解決增減標的導致列號位移的問題）
 * ========================================================================== */
function getStocksLayout_(sheet) {
  const lastRow = Math.max(sheet.getLastRow(), 30);
  const scanCols = Math.min(Math.max(sheet.getLastColumn(), 14), 20);
  const scanAB = sheet.getRange(1, 1, lastRow, 2).getDisplayValues();

  let holdingsHeaderRow = -1;
  let totalRow = -1;
  let txHeaderRow = -1;

  for (let i = 0; i < scanAB.length; i++) {
    const a = String(scanAB[i][0] || '').trim();
    const b = String(scanAB[i][1] || '').trim();
    const rowNum = i + 1;

    if (holdingsHeaderRow === -1 && a === '代號' && b.indexOf('標的') !== -1) {
      holdingsHeaderRow = rowNum;
      continue;
    }
    if (holdingsHeaderRow !== -1 && totalRow === -1 && (a === '合計' || b.indexOf('目前庫存總計') !== -1)) {
      totalRow = rowNum;
      continue;
    }
    if (totalRow !== -1 && txHeaderRow === -1 && a.indexOf('交易日期') !== -1 && b.indexOf('交易類型') !== -1) {
      txHeaderRow = rowNum;
      break;
    }
  }

  // 安全後備值（對齊目前 2026.12 結構：16 檔 A9:M24、合計列 25、流水帳表頭 29、資料 30~76）
  if (holdingsHeaderRow === -1) holdingsHeaderRow = 8;
  const holdingsStartRow = holdingsHeaderRow + 1;
  if (totalRow === -1) totalRow = Math.max(holdingsStartRow, 25);
  const holdingsEndRow = Math.max(holdingsStartRow, totalRow - 1);
  if (txHeaderRow === -1) txHeaderRow = totalRow + 4;
  const txStartRow = txHeaderRow + 1;
  const txEndRow = Math.max(txStartRow, lastRow);

  // 偵測流水帳欄位（13 欄舊版：M 欄備註；14 欄新版：M 欄目前可使用資金、N 欄備註）
  const txHeaderRowVals = sheet.getRange(txHeaderRow, 1, 1, scanCols).getDisplayValues()[0];
  let noteCol = -1;
  let cashBalCol = -1;
  for (let c = 0; c < txHeaderRowVals.length; c++) {
    const h = String(txHeaderRowVals[c] || '').trim();
    if (!h) continue;
    if (cashBalCol === -1 && h.indexOf('期初') === -1 && (h.indexOf('可使用資金') !== -1 || h.indexOf('可用資金') !== -1 || h.indexOf('可用餘額') !== -1)) {
      cashBalCol = c + 1;
    }
    if (noteCol === -1 && h.indexOf('備註') !== -1) {
      noteCol = c + 1;
    }
  }
  if (noteCol === -1) {
    noteCol = (cashBalCol === 13) ? 14 : 13;
  }
  const txCols = Math.max(13, noteCol, cashBalCol > 0 ? cashBalCol : 13);

  // 偵測上方 KPI 列（第 3 列標題、第 5 列數值）之「期初可用資金 (K5)」與「目前可使用資金 (M5)」
  const kpiHeaderVals = sheet.getRange(3, 1, 1, scanCols).getDisplayValues()[0];
  let initCashCol = -1;
  let availCashCol = -1;
  for (let c = 0; c < kpiHeaderVals.length; c++) {
    const h = String(kpiHeaderVals[c] || '').trim();
    if (!h) continue;
    if (initCashCol === -1 && h.indexOf('期初') !== -1 && (h.indexOf('可使用資金') !== -1 || h.indexOf('可用資金') !== -1)) {
      initCashCol = c + 1;
    } else if (availCashCol === -1 && (h.indexOf('可使用資金') !== -1 || h.indexOf('可用資金') !== -1)) {
      availCashCol = c + 1;
    }
  }
  const hasCashKpi = initCashCol > 0 && availCashCol > 0;
  const kpiCols = Math.max(13, availCashCol > 0 ? Math.min(scanCols, availCashCol + 1) : 13);

  return {
    holdingsHeaderRow: holdingsHeaderRow,
    holdingsStartRow: holdingsStartRow,
    holdingsEndRow: holdingsEndRow,
    totalRow: totalRow,
    txHeaderRow: txHeaderRow,
    txStartRow: txStartRow,
    txEndRow: txEndRow,
    maxTxRows: Math.max(0, txEndRow - txStartRow + 1),
    txCols: txCols,
    noteCol: noteCol,
    cashBalCol: cashBalCol,
    initCashCol: initCashCol,
    availCashCol: availCashCol,
    hasCashKpi: hasCashKpi,
    kpiCols: kpiCols,
  };
}

/**
 * 將公式中符合 startRow:oldEndRow 的範圍自動擴充為 startRow:newEndRow
 * 例如：SUM(D9:D24) -> SUM(D9:D25)、VLOOKUP(C30,$A$9:$B$24,2,FALSE) -> $A$9:$B$25
 */
function expandRangeFormula_(formula, startRow, oldEndRow, newEndRow) {
  if (!formula || typeof formula !== 'string' || formula.charAt(0) !== '=') return formula;
  const re = new RegExp('(\\$?[A-Za-z]+\\$?)' + startRow + ':(\\$?[A-Za-z]+\\$?)' + oldEndRow + '(?![0-9])', 'g');
  return formula.replace(re, function (_, c1, c2) {
    return c1 + startRow + ':' + c2 + newEndRow;
  });
}

/* ============================================================================
 * 盤後每日自動排程同步（週一至週五 14:45 左右自動抓最新月份試算表全部持股股價）
 * 啟用方式：在 Apps Script 上方函式選單選「setupDailyStockTrigger」按一次「執行」
 * ========================================================================== */
function autoSyncDailyStockPrices() {
  const day = Number(Utilities.formatDate(new Date(), 'Asia/Taipei', 'u')); // 1=週一 .. 7=週日
  if (day >= 6) {
    Logger.log('[autoSyncDailyStockPrices] 週末休市略過');
    return;
  }
  const availableSheets = listMonthSpreadsheets_();
  const ss = resolveSpreadsheet_(null, availableSheets);
  const msg = handleSyncStockPrices_(ss);
  SpreadsheetApp.flush();
  Logger.log('[autoSyncDailyStockPrices] ' + ss.getName() + ' -> ' + msg);
}

function setupDailyStockTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'autoSyncDailyStockPrices') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('autoSyncDailyStockPrices')
    .timeBased()
    .atHour(14)
    .nearMinute(45)
    .everyDays(1)
    .inTimezone('Asia/Taipei')
    .create();
  Logger.log('已建立每日約 14:45 盤後自動更新股價排程（Asia/Taipei）');
}

function handleSyncStockPrices_(ss) {
  const sheet = ss.getSheetByName(SHEET_NAMES.STOCKS);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.STOCKS + '」');

  const layout = getStocksLayout_(sheet);
  const count = layout.holdingsEndRow - layout.holdingsStartRow + 1;
  if (count <= 0) throw new Error('庫存總表沒有任何列可同步');

  const symDisplays = sheet.getRange(layout.holdingsStartRow, 1, count, 1).getDisplayValues();
  const priceValues = sheet.getRange(layout.holdingsStartRow, 9, count, 1).getValues();
  const symbols = [];
  for (let i = 0; i < symDisplays.length; i++) {
    const s = String(symDisplays[i][0] || '').trim().toUpperCase();
    if (s) symbols.push(s);
  }
  if (!symbols.length) {
    throw new Error('第 ' + layout.holdingsStartRow + '~' + layout.holdingsEndRow + ' 列沒有任何股票代號');
  }

  const quoteResult = fetchTaiwanStockQuotes_(symbols);
  const priceMap = quoteResult.prices;
  let updatedCount = 0;
  const failedSyms = [];

  for (let i = 0; i < symDisplays.length; i++) {
    const sym = String(symDisplays[i][0] || '').trim().toUpperCase();
    if (!sym) continue;
    const p = priceMap[sym];
    if (p && isFinite(p) && p > 0) {
      priceValues[i][0] = p;
      updatedCount++;
    } else {
      failedSyms.push(sym);
    }
  }

  sheet.getRange(layout.holdingsStartRow, 9, count, 1).setValues(priceValues);
  const timeStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'HH:mm');
  return '已同步 ' + updatedCount + '/' + symbols.length + ' 檔最新股價（' + timeStr + ' 更新 · 第 ' +
    layout.holdingsStartRow + '~' + layout.holdingsEndRow + ' 列）' +
    (failedSyms.length ? '（未取得：' + failedSyms.join(', ') + '）' : '');
}

/* ============================================================================
 * 台股多層報價與標的資訊查詢（支援上市 / 創新板 / 上櫃 / 主動式與槓桿型 ETF）
 * ========================================================================== */
function cleanPrice_(raw) {
  if (raw === null || raw === undefined) return NaN;
  const s = String(raw).replace(/,/g, '').trim();
  if (!s || s === '-' || s === '--' || s === '---' || s === '----' || /^n\/a$/i.test(s)) return NaN;
  const n = parseFloat(s);
  return isFinite(n) && n > 0 ? n : NaN;
}

function inferStockCategory_(symbol, market) {
  const sym = String(symbol || '').trim().toUpperCase();
  if (/^00/.test(sym)) {
    if (/L$/.test(sym)) return '槓桿型ETF';
    if (/R$/.test(sym)) return '反向型ETF';
    if (/A$/.test(sym)) return '主動型ETF';
    if (/B$/.test(sym)) return '債券型ETF';
    return 'ETF';
  }
  if (market === 'otc') return '上櫃個股';
  if (market === 'tse') return '上市個股';
  return '台股個股';
}

function fetchMisBatch_(symbols, livePrices, prevPrices, names, markets, sources) {
  if (!symbols.length) return;
  const CHUNK_SIZE = 10; // 每批最多 10 檔（20 個 channel）避免網址過長
  for (let start = 0; start < symbols.length; start += CHUNK_SIZE) {
    const chunk = symbols.slice(start, start + CHUNK_SIZE);
    const channels = [];
    for (let i = 0; i < chunk.length; i++) {
      channels.push('tse_' + chunk[i] + '.tw');
      channels.push('otc_' + chunk[i] + '.tw');
    }
    try {
      const misUrl = 'https://mis.twse.com.tw/stock/api/getStockInfo.jsp?json=1&delay=0&ex_ch=' + encodeURIComponent(channels.join('|'));
      const res = UrlFetchApp.fetch(misUrl, {
        muteHttpExceptions: true,
        headers: {
          'User-Agent': 'Mozilla/5.0',
          'Accept': 'application/json',
        },
      });
      if (!res || res.getResponseCode() !== 200) continue;
      const text = res.getContentText();
      if (!text || text.trim().charAt(0) !== '{') continue;
      const json = JSON.parse(text);
      const arr = (json && json.msgArray) || [];
      for (let i = 0; i < arr.length; i++) {
        const item = arr[i];
        const code = String(item.c || '').trim().toUpperCase();
        if (!code) continue;
        const name = String(item.n || '').trim();
        const ex = String(item.ex || '').trim().toLowerCase();
        if (name && !names[code]) names[code] = name;
        if (ex && !markets[code]) markets[code] = ex;

        const z = cleanPrice_(item.z);
        const y = cleanPrice_(item.y);
        if (isFinite(z) && !livePrices[code]) {
          livePrices[code] = z;
          sources[code] = 'MIS';
        }
        if (isFinite(y) && !prevPrices[code]) {
          prevPrices[code] = y;
        }
      }
    } catch (e) {}
  }
}

function fetchYahooBatch_(symbols, suffix, livePrices, names, markets, sources) {
  if (!symbols.length) return;
  const reqs = symbols.map(function (sym) {
    return {
      url: 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(sym + suffix) + '?interval=1d&range=1d',
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'Mozilla/5.0' },
    };
  });
  let responses = [];
  try {
    if (typeof UrlFetchApp.fetchAll === 'function') {
      responses = UrlFetchApp.fetchAll(reqs);
    } else {
      responses = reqs.map(function (r) { return UrlFetchApp.fetch(r.url, r); });
    }
  } catch (e) {
    responses = reqs.map(function (r) {
      try { return UrlFetchApp.fetch(r.url, r); } catch (ignore) { return null; }
    });
  }
  for (let i = 0; i < symbols.length; i++) {
    const res = responses[i];
    if (!res || res.getResponseCode() !== 200) continue;
    try {
      const text = res.getContentText();
      if (!text || text.trim().charAt(0) !== '{') continue; // 避開 "Edge: Not Found" 非 JSON
      const yj = JSON.parse(text);
      const meta = yj && yj.chart && yj.chart.result && yj.chart.result[0] && yj.chart.result[0].meta;
      if (!meta) continue;
      const sym = symbols[i];
      const p = cleanPrice_(meta.regularMarketPrice);
      const yName = String(meta.shortName || meta.longName || '').trim();
      if (yName && !names[sym]) names[sym] = yName;
      if (!markets[sym]) markets[sym] = suffix === '.TWO' ? 'otc' : 'tse';
      if (isFinite(p) && !livePrices[sym]) {
        livePrices[sym] = p;
        sources[sym] = 'Yahoo';
      }
    } catch (e) {}
  }
}

function fetchTaiwanStockQuotes_(symbols) {
  const uniqueSyms = [];
  const seen = {};
  for (let i = 0; i < symbols.length; i++) {
    const s = String(symbols[i] || '').trim().toUpperCase();
    if (s && !seen[s]) {
      seen[s] = true;
      uniqueSyms.push(s);
    }
  }

  const livePrices = {};
  const prevPrices = {};
  const names = {};
  const markets = {};
  const sources = {};

  // 1. 第一層：TWSE/TPEx 官方 MIS 即時/收盤撮合價（無延遲，含中文名稱與高價千分位清洗）
  fetchMisBatch_(uniqueSyms, livePrices, prevPrices, names, markets, sources);

  // 2. 第二層：Yahoo Finance Chart API（補齊 MIS 無成交價 "-" 的標的，含主動式 ETF 與創新板/上櫃）
  let missing = uniqueSyms.filter(function (s) { return !livePrices[s]; });
  if (missing.length) {
    fetchYahooBatch_(missing, '.TW', livePrices, names, markets, sources);
    missing = uniqueSyms.filter(function (s) { return !livePrices[s]; });
    if (missing.length) {
      fetchYahooBatch_(missing, '.TWO', livePrices, names, markets, sources);
    }
  }

  // 3. 第三層：證交所 TWSE OpenAPI (STOCK_DAY_ALL)
  missing = uniqueSyms.filter(function (s) { return !livePrices[s] || !names[s]; });
  if (missing.length) {
    try {
      const r1 = UrlFetchApp.fetch('https://openapi.twse.com.tw/v1/exchangeReport/STOCK_DAY_ALL', {
        muteHttpExceptions: true,
        headers: { 'User-Agent': 'Mozilla/5.0' },
      });
      if (r1 && r1.getResponseCode() === 200) {
        const txt1 = r1.getContentText();
        if (txt1 && txt1.trim().charAt(0) === '[') {
          const list1 = JSON.parse(txt1);
          const want = {};
          missing.forEach(function (s) { want[s] = true; });
          for (let i = 0; i < list1.length; i++) {
            const c = String(list1[i].Code || '').trim().toUpperCase();
            if (!want[c]) continue;
            const n = String(list1[i].Name || '').trim();
            if (n && !names[c]) names[c] = n;
            if (!markets[c]) markets[c] = 'tse';
            const p = cleanPrice_(list1[i].ClosingPrice);
            if (isFinite(p) && !livePrices[c]) {
              livePrices[c] = p;
              sources[c] = 'TWSE-OpenAPI';
            }
          }
        }
      }
    } catch (e) {}
  }

  // 4. 第四層：櫃買中心 TPEx OpenAPI
  missing = uniqueSyms.filter(function (s) { return !livePrices[s] || !names[s]; });
  if (missing.length) {
    const tpexUrls = [
      'https://www.tpex.org.tw/openapi/v1/tpex_mainboard_daily_close_quotes',
      'https://www.tpex.org.tw/openapi/v1/tpex_mainboard_quotes',
    ];
    for (let u = 0; u < tpexUrls.length && missing.length; u++) {
      try {
        const r2 = UrlFetchApp.fetch(tpexUrls[u], {
          muteHttpExceptions: true,
          headers: { 'User-Agent': 'Mozilla/5.0' },
        });
        if (r2 && r2.getResponseCode() === 200) {
          const txt2 = r2.getContentText();
          if (txt2 && txt2.trim().charAt(0) === '[') {
            const list2 = JSON.parse(txt2);
            const want = {};
            missing.forEach(function (s) { want[s] = true; });
            for (let i = 0; i < list2.length; i++) {
              const c = String(list2[i].SecuritiesCompanyCode || '').trim().toUpperCase();
              if (!want[c]) continue;
              const n = String(list2[i].CompanyName || '').trim();
              if (n && !names[c]) names[c] = n;
              if (!markets[c]) markets[c] = 'otc';
              const p = cleanPrice_(list2[i].Close);
              if (isFinite(p) && !livePrices[c]) {
                livePrices[c] = p;
                sources[c] = 'TPEx-OpenAPI';
              }
            }
          }
        }
      } catch (e) {}
      missing = uniqueSyms.filter(function (s) { return !livePrices[s] || !names[s]; });
    }
  }

  // 5. 若當日尚無成交價（開盤前/冷門股），以 MIS 昨收參考價補齊
  for (let i = 0; i < uniqueSyms.length; i++) {
    const sym = uniqueSyms[i];
    if (!livePrices[sym] && prevPrices[sym]) {
      livePrices[sym] = prevPrices[sym];
      sources[sym] = 'MIS-昨收';
    }
  }

  return {
    prices: livePrices,
    names: names,
    markets: markets,
    sources: sources,
  };
}

function fetchTaiwanStockPrices_(symbols) {
  return fetchTaiwanStockQuotes_(symbols).prices;
}

function lookupTaiwanStockMeta_(symbol) {
  const sym = String(symbol || '').trim().toUpperCase();
  if (!sym) throw new Error('請輸入股票或 ETF 代號');
  const q = fetchTaiwanStockQuotes_([sym]);
  const market = q.markets[sym] || '';
  const name = q.names[sym] || '';
  const price = q.prices[sym] || 0;
  return {
    symbol: sym,
    name: name,
    price: price,
    market: market,
    category: inferStockCategory_(sym, market),
    source: q.sources[sym] || '',
    found: Boolean(name || price > 0),
  };
}

/* ============================================================================
 * 讀取全部三個分頁資料
 * ========================================================================== */
function readAllData_(ss, availableSheets) {
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
  return {
    ok: true,
    apiVersion: API_VERSION,
    syncedAt: new Date().toISOString(),
    spreadsheetId: ss.getId(),
    spreadsheetName: ss.getName(),
    availableSheets: availableSheets || listMonthSpreadsheets_(),
    timeZone: tz,
    budget: readBudgetSheet_(ss, tz),
    stocks: readStocksSheet_(ss, tz),
    banks: readBanksSheet_(ss),
  };
}

function readBudgetSheet_(ss, tz) {
  const sheet = ss.getSheetByName(SHEET_NAMES.BUDGET);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.BUDGET + '」');
  const values = sheet.getRange('A1:S39').getValues();
  const displays = sheet.getRange('A1:S39').getDisplayValues();
  const rawS2 = values[1][18];
  const incomeRaw = (rawS2 !== '' && rawS2 !== null && !isNaN(Number(rawS2))) ? Number(rawS2) : null;

  const categories = [];
  for (let c = 1; c <= 13; c++) {
    categories.push({
      colIndex: c + 1,
      colLetter: columnToLetter_(c + 1),
      name: String(displays[7][c] || displays[0][c] || DEFAULT_CATEGORIES[c - 1]).trim(),
      fixedNote: String(displays[1][c] || '').trim(),
      monthlyBudget: toNum_(values[2][c]),
      lastMonthRemaining: toNum_(values[3][c]),
      totalBudget: toNum_(values[4][c]),
      actualSpent: toNum_(values[5][c]),
      remaining: toNum_(values[6][c]),
    });
  }

  const dailyRows = [];
  for (let r = 8; r <= 38; r++) {
    const amounts = {};
    let rowSum = 0;
    for (let c = 1; c <= 13; c++) {
      const amt = toNum_(values[r][c]);
      amounts[categories[c - 1].name] = amt;
      rowSum += amt;
    }
    dailyRows.push({
      row: r + 1,
      date: formatDateCell_(values[r][0], displays[r][0], tz),
      amounts: amounts,
      note: String(displays[r][14] || '').trim(),
      subtotal: toNum_(values[r][15]) || rowSum,
    });
  }

  return {
    incomeRaw: incomeRaw,
    categories: categories,
    dailyRows: dailyRows,
    sheetSummary: {
      totalBudgetP3: toNum_(values[2][15]),
      lastMonthRemainingP4: toNum_(values[3][15]),
      combinedBudgetP5: toNum_(values[4][15]),
      totalSpentP6: toNum_(values[5][15]),
      remainingP7: toNum_(values[6][15]),
      stockNetInvestS4: toNum_(values[3][18]),
      netCashBalanceS5: toNum_(values[4][18]),
      savingsRateS6: toNum_(values[5][18]),
    },
  };
}

function readStocksSheet_(ss, tz) {
  const sheet = ss.getSheetByName(SHEET_NAMES.STOCKS);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.STOCKS + '」');

  const layout = getStocksLayout_(sheet);
  const holdCount = Math.max(0, layout.holdingsEndRow - layout.holdingsStartRow + 1);
  const holdings = [];

  if (holdCount > 0) {
    const holdRange = sheet.getRange(layout.holdingsStartRow, 1, holdCount, 13);
    const holdV = holdRange.getValues();
    const holdD = holdRange.getDisplayValues();
    for (let i = 0; i < holdV.length; i++) {
      const symbol = String(holdD[i][0] || '').trim();
      const name = String(holdD[i][1] || '').trim();
      if (!symbol && !name) continue;
      holdings.push({
        row: layout.holdingsStartRow + i,
        symbol: symbol,
        name: name,
        category: String(holdD[i][2] || '').trim(),
        initShares: toNum_(holdV[i][3]),
        initCost: toNum_(holdV[i][4]),
        currentPrice: toNum_(holdV[i][8]),
        sheetShares: toNum_(holdV[i][5]),
        sheetCost: toNum_(holdV[i][6]),
        sheetMarketValue: toNum_(holdV[i][9]),
        sheetDividends: toNum_(holdV[i][10]),
        sheetPnL: toNum_(holdV[i][11]),
      });
    }
  }

  let sheetTotals = null;
  try {
    const totV = sheet.getRange(layout.totalRow, 1, 1, 13).getValues()[0];
    sheetTotals = {
      initShares: toNum_(totV[3]),
      initCost: toNum_(totV[4]),
      currentShares: toNum_(totV[5]),
      currentCost: toNum_(totV[6]),
      marketValue: toNum_(totV[9]),
      dividends: toNum_(totV[10]),
      pnlWithDiv: toNum_(totV[11]),
      roi: toNum_(totV[12]),
    };
  } catch (e) {}

  let cashInfo = {
    supported: false,
    initialCash: null,
    availableCash: null,
    initCashCell: '',
    availCashCell: '',
  };
  if (layout.hasCashKpi) {
    try {
      const kpiRow5 = sheet.getRange(5, 1, 1, layout.kpiCols).getValues()[0];
      cashInfo = {
        supported: true,
        initialCash: toNum_(kpiRow5[layout.initCashCol - 1]),
        availableCash: toNum_(kpiRow5[layout.availCashCol - 1]),
        initCashCell: columnToLetter_(layout.initCashCol) + '5',
        availCashCell: columnToLetter_(layout.availCashCol) + '5',
      };
    } catch (e) {}
  }

  const txCount = Math.max(0, layout.txEndRow - layout.txStartRow + 1);
  const transactions = [];
  if (txCount > 0) {
    const txRange = sheet.getRange(layout.txStartRow, 1, txCount, layout.txCols);
    const txV = txRange.getValues();
    const txD = txRange.getDisplayValues();
    for (let i = 0; i < txV.length; i++) {
      const type = String(txD[i][1] || '').trim();
      if (!type) continue;
      let runningCash = null;
      let runningCashDisplay = '';
      if (layout.cashBalCol > 0 && layout.cashBalCol <= layout.txCols) {
        const rawBal = txV[i][layout.cashBalCol - 1];
        runningCashDisplay = String(txD[i][layout.cashBalCol - 1] || '').trim();
        if (rawBal !== '' && rawBal !== null && typeof rawBal === 'number' && isFinite(rawBal)) {
          runningCash = rawBal;
        }
      }
      transactions.push({
        row: layout.txStartRow + i,
        date: formatDateCell_(txV[i][0], txD[i][0], tz),
        type: type,
        symbol: String(txD[i][2] || '').trim(),
        name: String(txD[i][3] || '').trim(),
        broker: String(txD[i][4] || '').trim(),
        shares: toNum_(txV[i][5]),
        priceOrAmount: toNum_(txV[i][6]),
        runningCash: runningCash,
        runningCashDisplay: runningCashDisplay,
        note: String(txD[i][layout.noteCol - 1] || '').trim(),
      });
    }
  }

  return {
    holdings: holdings,
    transactions: transactions,
    maxTxRows: layout.maxTxRows,
    layout: layout,
    sheetTotals: sheetTotals,
    cashInfo: cashInfo,
  };
}

function readBanksSheet_(ss) {
  const sheet = ss.getSheetByName(SHEET_NAMES.BANKS);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.BANKS + '」');
  const lastRow = Math.max(sheet.getLastRow(), 16);
  const rowCount = lastRow - 3;
  const values = sheet.getRange(4, 1, rowCount, 7).getValues();
  const displays = sheet.getRange(4, 1, rowCount, 7).getDisplayValues();
  const accounts = [];
  for (let i = 0; i < values.length; i++) {
    const group = String(displays[i][0] || '').trim();
    const bankName = String(displays[i][1] || '').trim();
    if (group === '小計' || group === '投資資產' || group === '總計') break;
    if (!bankName) continue;
    const rawEnd = values[i][4];
    const hasEnd = rawEnd !== '' && rawEnd !== null && !isNaN(Number(rawEnd));
    accounts.push({
      row: 4 + i,
      group: group,
      bankName: bankName,
      purpose: String(displays[i][2] || '').trim(),
      openingBalance: toNum_(values[i][3]),
      endingBalance: hasEnd ? Number(rawEnd) : null,
      note: String(displays[i][6] || '').trim(),
    });
  }
  return { accounts: accounts };
}

/* ============================================================================
 * 寫入操作處理函式
 * ========================================================================== */
function handleAddExpense_(ss, payload) {
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
  const sheet = ss.getSheetByName(SHEET_NAMES.BUDGET);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.BUDGET + '」');
  const dateStr = String(payload.date || '').trim();
  const category = String(payload.category || '').trim();
  const amount = Number(payload.amount);
  const note = String(payload.note || '').trim();
  if (!dateStr) throw new Error('請選擇日期');
  if (!category) throw new Error('請選擇消費分類');
  if (!isFinite(amount) || amount <= 0) throw new Error('請輸入大於 0 的金額');

  const h8 = sheet.getRange('B8:N8').getDisplayValues()[0];
  const h1 = sheet.getRange('B1:N1').getDisplayValues()[0];
  let colIndex = -1;
  for (let i = 0; i < 13; i++) {
    if (String(h8[i] || '').trim() === category || String(h1[i] || '').trim() === category) { colIndex = i + 2; break; }
  }
  if (colIndex === -1 && DEFAULT_CATEGORIES.indexOf(category) !== -1) colIndex = DEFAULT_CATEGORIES.indexOf(category) + 2;
  if (colIndex === -1) throw new Error('找不到對應的消費分類欄位：' + category);

  const dV = sheet.getRange('A9:A39').getValues();
  const dD = sheet.getRange('A9:A39').getDisplayValues();
  let targetRow = -1;
  for (let i = 0; i < dV.length; i++) {
    if (formatDateCell_(dV[i][0], dD[i][0], tz) === dateStr) { targetRow = 9 + i; break; }
  }
  if (targetRow === -1) {
    const p = dateStr.split('-');
    if (p.length === 3 && parseInt(p[2], 10) >= 1 && parseInt(p[2], 10) <= 31) targetRow = 8 + parseInt(p[2], 10);
  }
  if (targetRow < 9 || targetRow > 39) throw new Error('找不到對應日期列：' + dateStr);

  const cell = sheet.getRange(targetRow, colIndex);
  const nextVal = Math.round((toNum_(cell.getValue()) + amount) * 100) / 100;
  cell.setValue(nextVal);
  if (note) {
    const noteCell = sheet.getRange(targetRow, 15);
    const oldNote = String(noteCell.getDisplayValue() || '').trim();
    const entry = '[' + category + ' $' + amount + '] ' + note;
    noteCell.setValue(oldNote ? oldNote + '；' + entry : entry);
  }
  return '已記錄 ' + dateStr + '「' + category + '」$' + amount + '（累計 $' + nextVal + '）';
}

function handleUpdateIncome_(ss, payload) {
  const sheet = ss.getSheetByName(SHEET_NAMES.BUDGET);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.BUDGET + '」');
  const income = Number(payload.income);
  if (!isFinite(income) || income < 0) throw new Error('請輸入有效的總收入金額');
  sheet.getRange('S2').setValue(income);
  return '已更新本月總收入 (S2) 為 $' + income;
}

function handleUpdateInitialCash_(ss, payload) {
  const sheet = ss.getSheetByName(SHEET_NAMES.STOCKS);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.STOCKS + '」');
  const layout = getStocksLayout_(sheet);
  if (!layout.hasCashKpi) {
    throw new Error('此試算表尚未設定「期初可用資金 (K5)」欄位');
  }
  const initialCash = Number(payload.initialCash);
  if (!isFinite(initialCash)) throw new Error('請輸入有效的期初可用資金數字');
  const cellA1 = columnToLetter_(layout.initCashCol) + '5';
  sheet.getRange(5, layout.initCashCol).setValue(initialCash);
  return '已更新期初可用資金 (' + cellA1 + ') 為 $' + initialCash;
}

/**
 * 安全插入一列新標的至「合計」上方，保留全部計算公式、格式，
 * 並自動擴充「合計列」、「KPI列」與「流水帳 D 欄標的名稱公式」的查詢範圍
 */
function insertStockHoldingRow_(sheet, info) {
  const symbol = String(info.symbol || '').trim().toUpperCase();
  if (!symbol) throw new Error('請輸入股票或 ETF 代號');

  let layout = getStocksLayout_(sheet);
  const holdCount = layout.holdingsEndRow - layout.holdingsStartRow + 1;
  const existRows = sheet.getRange(layout.holdingsStartRow, 1, holdCount, 2).getDisplayValues();
  let emptyRow = -1;

  for (let i = 0; i < existRows.length; i++) {
    const curSym = String(existRows[i][0] || '').trim().toUpperCase();
    const curName = String(existRows[i][1] || '').trim();
    if (curSym === symbol) {
      return { row: layout.holdingsStartRow + i, existed: true, symbol: symbol, layout: layout };
    }
    if (emptyRow === -1 && !curSym && !curName) {
      emptyRow = layout.holdingsStartRow + i;
    }
  }

  let name = String(info.name || '').trim();
  let category = String(info.category || '').trim();
  let currentPrice = (info.currentPrice !== '' && info.currentPrice !== null && info.currentPrice !== undefined)
    ? Number(info.currentPrice)
    : NaN;
  const initShares = (info.initShares !== '' && info.initShares !== null && info.initShares !== undefined)
    ? Number(info.initShares)
    : 0;
  const initCost = (info.initCost !== '' && info.initCost !== null && info.initCost !== undefined)
    ? Number(info.initCost)
    : 0;

  if (!name || !category || !isFinite(currentPrice) || currentPrice <= 0) {
    try {
      const meta = lookupTaiwanStockMeta_(symbol);
      if (!name && meta.name) name = meta.name;
      if (!category && meta.category) category = meta.category;
      if ((!isFinite(currentPrice) || currentPrice <= 0) && meta.price > 0) currentPrice = meta.price;
    } catch (e) {}
  }

  if (!name) name = symbol;
  if (!category) category = inferStockCategory_(symbol, '');
  if (!isFinite(currentPrice) || currentPrice < 0) currentPrice = 0;

  let targetRow = emptyRow;
  if (targetRow === -1) {
    const oldStart = layout.holdingsStartRow;
    const oldEnd = layout.holdingsEndRow;
    const templateRow = oldEnd;
    targetRow = layout.totalRow; // 插入在「合計」列之前
    const newEnd = oldEnd + 1;

    sheet.insertRowBefore(targetRow);
    // 複製上一列格式與計算公式（Google Sheets 已先自動調整對下方流水帳的絕對列號引用）
    sheet.getRange(templateRow, 1, 1, 13).copyTo(sheet.getRange(targetRow, 1, 1, 13), { contentsOnly: false });

    // 重新計算新的動態邊界
    layout = getStocksLayout_(sheet);
    const newTotalRow = layout.totalRow;

    // 1. 擴充合計列公式範圍（例如 SUM(D9:D24) -> SUM(D9:D25)）
    const totalRange = sheet.getRange(newTotalRow, 1, 1, 13);
    const totalFormulas = totalRange.getFormulas()[0];
    for (let c = 0; c < totalFormulas.length; c++) {
      if (totalFormulas[c]) {
        const updated = expandRangeFormula_(totalFormulas[c], oldStart, oldEnd, newEnd);
        if (updated !== totalFormulas[c]) {
          sheet.getRange(newTotalRow, c + 1).setFormula(updated);
        }
      }
    }
    // 若 C 欄「X 檔持有中」是純文字而非公式，同步更新檔數
    if (!totalFormulas[2]) {
      const cText = String(sheet.getRange(newTotalRow, 3).getDisplayValue() || '');
      if (/\d+\s*檔/.test(cText)) {
        const newCountText = cText.replace(/\d+(\s*檔)/, (newEnd - oldStart + 1) + '$1');
        sheet.getRange(newTotalRow, 3).setValue(newCountText);
      }
    }

    // 2. 檢查並擴充 KPI 列（第 5 列，含 14 欄 M5）內若直接寫死範圍的公式
    const kpiRange = sheet.getRange(5, 1, 1, layout.kpiCols);
    const kpiFormulas = kpiRange.getFormulas()[0];
    for (let c = 0; c < kpiFormulas.length; c++) {
      if (kpiFormulas[c]) {
        const updated = expandRangeFormula_(kpiFormulas[c], oldStart, oldEnd, newEnd);
        if (updated !== kpiFormulas[c]) {
          sheet.getRange(5, c + 1).setFormula(updated);
        }
      }
    }

    // 3. 擴充流水帳 D 欄（標的名稱自動查詢 VLOOKUP / INDEX-MATCH）範圍
    const txRowsCount = layout.txEndRow - layout.txStartRow + 1;
    if (txRowsCount > 0) {
      const txDRange = sheet.getRange(layout.txStartRow, 4, txRowsCount, 1);
      const txDFormulas = txDRange.getFormulas();
      let dChanged = false;
      for (let i = 0; i < txDFormulas.length; i++) {
        if (txDFormulas[i][0]) {
          const updated = expandRangeFormula_(txDFormulas[i][0], oldStart, oldEnd, newEnd);
          if (updated !== txDFormulas[i][0]) {
            txDFormulas[i][0] = updated;
            dChanged = true;
          }
        }
      }
      if (dChanged) {
        txDRange.setFormulas(txDFormulas);
      }
    }
  }

  // 寫入新標的輸入欄（A, B, C, D, E, I），保留計算欄（F, G, H, J, K, L, M）公式
  sheet.getRange(targetRow, 1).setNumberFormat('@').setValue(symbol);
  sheet.getRange(targetRow, 2).setValue(name);
  sheet.getRange(targetRow, 3).setValue(category);
  sheet.getRange(targetRow, 4).setValue(isFinite(initShares) ? initShares : 0);
  sheet.getRange(targetRow, 5).setValue(isFinite(initCost) ? initCost : 0);
  sheet.getRange(targetRow, 9).setValue(currentPrice);

  return {
    row: targetRow,
    existed: false,
    symbol: symbol,
    name: name,
    category: category,
    price: currentPrice,
    layout: getStocksLayout_(sheet),
  };
}

function handleAddStockHolding_(ss, payload) {
  const sheet = ss.getSheetByName(SHEET_NAMES.STOCKS);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.STOCKS + '」');
  const res = insertStockHoldingRow_(sheet, {
    symbol: payload.symbol,
    name: payload.name,
    category: payload.category,
    initShares: payload.initShares,
    initCost: payload.initCost,
    currentPrice: payload.currentPrice,
  });
  if (res.existed) {
    throw new Error('代號「' + res.symbol + '」已在庫存總表中（第 ' + res.row + ' 列），可直接點擊卡片「編輯」或新增買進交易');
  }
  return '已新增標的「' + res.symbol + ' ' + res.name + '」至第 ' + res.row + ' 列（現價 $' + res.price + '），合計與查詢公式已自動擴充';
}

function handleUpdateStockHolding_(ss, payload) {
  const sheet = ss.getSheetByName(SHEET_NAMES.STOCKS);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.STOCKS + '」');

  const layout = getStocksLayout_(sheet);
  const symbol = String(payload.symbol || '').trim().toUpperCase();
  let targetRow = Number(payload.row);

  if (symbol) {
    const count = layout.holdingsEndRow - layout.holdingsStartRow + 1;
    const syms = sheet.getRange(layout.holdingsStartRow, 1, count, 1).getDisplayValues();
    for (let i = 0; i < syms.length; i++) {
      if (String(syms[i][0] || '').trim().toUpperCase() === symbol) {
        targetRow = layout.holdingsStartRow + i;
        break;
      }
    }
  }
  if (!isFinite(targetRow) || targetRow < layout.holdingsStartRow || targetRow > layout.holdingsEndRow) {
    throw new Error('找不到持股列：' + (symbol || payload.row));
  }

  if (payload.name !== undefined && payload.name !== null && String(payload.name).trim() !== '') {
    sheet.getRange(targetRow, 2).setValue(String(payload.name).trim());
  }
  if (payload.category !== undefined && payload.category !== null && String(payload.category).trim() !== '') {
    sheet.getRange(targetRow, 3).setValue(String(payload.category).trim());
  }
  if (payload.initShares !== undefined && payload.initShares !== null && payload.initShares !== '') {
    const sh = Number(payload.initShares);
    if (!isFinite(sh) || sh < 0) throw new Error('請輸入有效的期初股數');
    sheet.getRange(targetRow, 4).setValue(sh);
  }
  if (payload.initCost !== undefined && payload.initCost !== null && payload.initCost !== '') {
    const cost = Number(payload.initCost);
    if (!isFinite(cost) || cost < 0) throw new Error('請輸入有效的期初成本');
    sheet.getRange(targetRow, 5).setValue(cost);
  }
  if (payload.currentPrice !== undefined && payload.currentPrice !== null && payload.currentPrice !== '') {
    const p = Number(payload.currentPrice);
    if (!isFinite(p) || p < 0) throw new Error('請輸入有效的目前股價');
    sheet.getRange(targetRow, 9).setValue(p);
  }

  return '已更新 ' + (symbol || '第 ' + targetRow + ' 列') + ' 標的資料（計算公式已完整保留）';
}

function handleAddTransaction_(ss, payload) {
  const sheet = ss.getSheetByName(SHEET_NAMES.STOCKS);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.STOCKS + '」');
  const validTypes = ['買進', '賣出', '股息入帳', '轉入交割戶', '領回活存'];
  const dateStr = String(payload.date || '').trim();
  const type = String(payload.type || '').trim();
  const symbol = String(payload.symbol || '').trim().toUpperCase();
  const broker = String(payload.broker || '國泰證券').trim();
  const shares = (payload.shares !== '' && payload.shares !== null && payload.shares !== undefined) ? Number(payload.shares) : null;
  const priceOrAmount = Number(payload.priceOrAmount);
  const note = String(payload.note || '').trim();

  if (!dateStr) throw new Error('請選擇交易日期');
  if (validTypes.indexOf(type) === -1) throw new Error('不支援的交易類型：' + type);
  if (!isFinite(priceOrAmount) || priceOrAmount <= 0) throw new Error('請輸入大於 0 的單價或金額');
  if ((type === '買進' || type === '賣出' || type === '股息入帳') && !symbol) throw new Error('請選擇或輸入股票代號');
  if ((type === '買進' || type === '賣出') && (!isFinite(shares) || shares <= 0)) throw new Error('買進或賣出必須輸入成交股數');

  // 若交易標的尚未存在上方庫存總表，先自動新增標的列（會同步更新流水帳起訖列）
  let autoAddedMsg = '';
  if ((type === '買進' || type === '賣出' || type === '股息入帳') && symbol) {
    const added = insertStockHoldingRow_(sheet, {
      symbol: symbol,
      name: payload.name || '',
      category: payload.category || '',
      initShares: 0,
      initCost: 0,
      currentPrice: type === '買進' ? priceOrAmount : '',
    });
    if (!added.existed) {
      autoAddedMsg = '（並已自動建檔新標的「' + added.symbol + ' ' + added.name + '」至第 ' + added.row + ' 列）';
    }
  }

  // 重新讀取最新動態列號（若上方有插列，流水帳已自動順移）
  const layout = getStocksLayout_(sheet);
  const txCount = Math.max(0, layout.txEndRow - layout.txStartRow + 1);
  let targetRow = -1;
  if (txCount > 0) {
    const typeCol = sheet.getRange(layout.txStartRow, 2, txCount, 1).getDisplayValues();
    for (let i = 0; i < typeCol.length; i++) {
      if (!String(typeCol[i][0] || '').trim()) {
        targetRow = layout.txStartRow + i;
        break;
      }
    }
  }

  // 若流水帳列數已滿，自動在最後一列下方新增一列並複製計算公式（含 M 欄可用資金公式）
  if (targetRow === -1) {
    const templateTxRow = layout.txEndRow;
    sheet.insertRowAfter(templateTxRow);
    targetRow = templateTxRow + 1;
    sheet.getRange(templateTxRow, 1, 1, layout.txCols).copyTo(sheet.getRange(targetRow, 1, 1, layout.txCols), { contentsOnly: false });
    sheet.getRange(targetRow, 1, 1, 3).clearContent();
    sheet.getRange(targetRow, 5, 1, 3).clearContent();
    sheet.getRange(targetRow, layout.noteCol).clearContent();
  }

  const p = dateStr.split('-');
  if (p.length === 3) {
    sheet.getRange(targetRow, 1).setValue(new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]))).setNumberFormat('yyyy/mm/dd');
  } else {
    sheet.getRange(targetRow, 1).setValue(dateStr);
  }

  sheet.getRange(targetRow, 2).setValue(type);
  if (symbol) sheet.getRange(targetRow, 3).setNumberFormat('@').setValue(symbol);
  else sheet.getRange(targetRow, 3).clearContent();

  sheet.getRange(targetRow, 5).setValue(broker);
  if (type === '買進' || type === '賣出') sheet.getRange(targetRow, 6).setValue(shares);
  else sheet.getRange(targetRow, 6).clearContent();
  sheet.getRange(targetRow, 7).setValue(priceOrAmount);
  // 寫入動態偵測之備註欄（14 欄新版為 N 欄、13 欄舊版為 M 欄），絕不覆蓋 M 欄可用資金公式
  if (note) sheet.getRange(targetRow, layout.noteCol).setValue(note);
  else sheet.getRange(targetRow, layout.noteCol).clearContent();

  return '已新增「' + type + '」' + (symbol ? ' ' + symbol : '') + ' 至第 ' + targetRow + ' 列' + autoAddedMsg;
}

function handleUpdateStockPrice_(ss, payload) {
  const sheet = ss.getSheetByName(SHEET_NAMES.STOCKS);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.STOCKS + '」');

  const layout = getStocksLayout_(sheet);
  const symbol = String(payload.symbol || '').trim().toUpperCase();
  const price = Number(payload.price);
  if (!isFinite(price) || price < 0) throw new Error('請輸入有效的股價');

  let targetRow = Number(payload.row);
  if (symbol) {
    const count = layout.holdingsEndRow - layout.holdingsStartRow + 1;
    const syms = sheet.getRange(layout.holdingsStartRow, 1, count, 1).getDisplayValues();
    for (let i = 0; i < syms.length; i++) {
      if (String(syms[i][0] || '').trim().toUpperCase() === symbol) {
        targetRow = layout.holdingsStartRow + i;
        break;
      }
    }
  }
  if (!isFinite(targetRow) || targetRow < layout.holdingsStartRow || targetRow > layout.holdingsEndRow) {
    throw new Error('找不到持股列：' + symbol);
  }
  sheet.getRange(targetRow, 9).setValue(price);
  return '已更新 ' + (symbol || '第 ' + targetRow + ' 列') + ' 目前股價為 $' + price;
}

function handleUpdateBankBalance_(ss, payload) {
  const sheet = ss.getSheetByName(SHEET_NAMES.BANKS);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAMES.BANKS + '」');
  const bankName = String(payload.bankName || '').trim();
  const lastRow = Math.max(sheet.getLastRow(), 16);
  let targetRow = Number(payload.row);
  if (bankName) {
    const names = sheet.getRange(4, 2, lastRow - 3, 1).getDisplayValues();
    for (let i = 0; i < names.length; i++) {
      if (String(names[i][0] || '').trim() === bankName) { targetRow = 4 + i; break; }
    }
  }
  if (!isFinite(targetRow) || targetRow < 4 || targetRow > lastRow) throw new Error('找不到銀行帳戶列：' + bankName);
  const cell = sheet.getRange(targetRow, 5);
  if (payload.endingBalance === null || payload.endingBalance === '' || payload.endingBalance === undefined) {
    cell.clearContent();
    return '已清除「' + bankName + '」期末餘額（改沿用期初）';
  }
  const balance = Number(payload.endingBalance);
  if (!isFinite(balance)) throw new Error('請輸入有效的餘額數字');
  cell.setValue(balance);
  return '已更新「' + bankName + '」期末餘額為 $' + balance;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function toNum_(val) {
  if (val === '' || val === null || val === undefined) return 0;
  const n = Number(val);
  return isFinite(n) ? n : 0;
}

function formatDateCell_(rawVal, displayVal, tz) {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) return Utilities.formatDate(rawVal, tz, 'yyyy-MM-dd');
  const s = String(displayVal || rawVal || '').trim();
  const m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : s;
}

function columnToLetter_(col) {
  let letter = '', temp = col;
  while (temp > 0) {
    const mod = (temp - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    temp = Math.floor((temp - mod) / 26);
  }
  return letter;
}