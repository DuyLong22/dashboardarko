// ==========================================
// ARKO KPI PERFORMANCE DASHBOARD - BACKEND
// Google Apps Script (Code.gs)
// Spreadsheet ID: 1cUeRvErR9jyH7zB2fIsM4p8styRINOCtIi8mYQZ7z1M
// ==========================================

// --- SHEET NAMES ---
const KPI_SHEET_NAME = 'Actual & KPI (Accounts)';
const SALES_SHEET_NAME = 'Actual sales';
const CACHE_DURATION_MS = 5 * 60 * 1000; // 5 minutes

// --- COLUMN INDICES (0-based) for KPI sheet ---
const KPI_COLS = {
  CHANNEL:    0, // A - Phân loại khách hàng (ECOMMERCE, GT, MT)
  ACCOUNT:    1, // B - Mã khách hàng (SHOPEE-AP, TIKTOK-AP, NPP, etc.)
  MONTH:      2, // C - Tháng (date)
  TYPE:       3, // D - Type (KPI or Actual)
  BUDGET:     4, // E - Budget
  REV_VAT:    5, // F - Revenue (+VAT)
  REV_NO_VAT: 6  // G - Revenue (-VAT)
};

// --- COLUMN INDICES (0-based) for Sales sheet ---
const SALES_COLS = {
  DATE:           0,  // A - Ngày hạch toán
  DOC_NO:         1,  // B - Số chứng từ
  DESC:           2,  // C - Diễn giải chung
  CUST_CODE:      3,  // D - Mã khách hàng
  CUST_NAME:      4,  // E - Tên khách hàng
  PROD_CODE:      5,  // F - Mã hàng
  PROD_NAME:      6,  // G - Tên hàng
  UNIT:           7,  // H - ĐVT
  PROMO_QTY:      8,  // I - SL bán khuyến mại
  SELL_QTY:       9,  // J - SL bán
  TOTAL_QTY:      10, // K - Tổng số lượng bán
  UNIT_PRICE:     11, // L - Đơn giá
  GROSS_SALES:    12, // M - Doanh số bán
  DISCOUNT:       13, // N - Chiết khấu
  RETURN_QTY:     14, // O - Tổng SL trả lại
  RETURN_VAL:     15, // P - Giá trị trả lại
  WAREHOUSE:      16, // Q - Mã kho
  SALES_REP:      17, // R - Tên NVBH
  BU_CODE:        18, // S - Mã ĐVKD
  BU_NAME:        19, // T - Tên ĐVKD
  STAT_CODE:      20, // U - Mã thống kê
  NET_REVENUE:    21, // V - Doanh thu thuần
  VAT:            22, // W - Thuế GTGT
  TOTAL_PAYMENT:  23, // X - Tổng thanh toán
  NET_PRICE:      24, // Y - Net sale (Đơn giá)
  CHANNEL:        25, // Z - Phân loại khách hàng
  YEAR:           26, // AA - Năm
  MONTH_NUM:      27, // AB - Tháng
  KEY_LOOKUP:     28, // AC - key_lookup
  MKT_COST:       29, // AD - Chi phí marketing
  COGS_UNIT:      30, // AE - Giá vốn (Đơn)
  TOTAL_COGS:     31, // AF - Tổng giá vốn
  OP_COST:        32, // AG - Chi phí vận hành
  GROSS_PROFIT:   33, // AH - Gross profit
  NET_PROFIT:     34, // AI - Net profit
  CUST_FORMATTED: 35  // AJ - Tên khách hàng_formatted
};

// In-memory caches
var kpiDataCache = null;
var salesDataCache = null;

// ==========================================
// ENTRY POINT
// ==========================================
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('ARKO — KPI Performance Dashboard')
    .setFaviconUrl('https://arkopharmavietnam.com/wp-content/uploads/2022/01/cropped-Logo-Arko-32x32.png')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ==========================================
// AUTHENTICATION
// ==========================================
function verifyPassword(inputPassword) {
  try {
    const stored = PropertiesService.getScriptProperties().getProperty('user_password');
    if (!stored) {
      Logger.log('[AUTH] WARNING: user_password not set in Script Properties');
      return false;
    }
    return inputPassword === stored;
  } catch (e) {
    Logger.log('[AUTH] Error verifying password: ' + e.message);
    return false;
  }
}

// ==========================================
// MAIN API
// ==========================================
function getInitialDashboardState(clientVersion) {
  try {
    const startTime = new Date().getTime();
    Logger.log('[INIT] getInitialDashboardState: START');

    const { data: kpiData, version: kpiVersion } = getCachedKPIData_();
    const { data: salesData } = getCachedSalesData_();

    if (clientVersion && clientVersion === kpiVersion) {
      const filterOptions = buildFilterOptions_(kpiData, salesData);
      return JSON.stringify({
        status: 'not_modified',
        version: kpiVersion,
        filterOptions: filterOptions
      });
    }

    const filterOptions = buildFilterOptions_(kpiData, salesData);

    const result = {
      status: 'success',
      version: kpiVersion,
      filterOptions: filterOptions,
      rawKPI: {
        data: kpiData,
        cols: KPI_COLS
      },
      rawSales: {
        data: salesData,
        cols: SALES_COLS
      },
      serverTimeMs: new Date().getTime() - startTime
    };

    Logger.log('[INIT] SUCCESS in ' + result.serverTimeMs + 'ms. KPI rows: ' + kpiData.length + ', Sales rows: ' + salesData.length);
    return JSON.stringify(result);

  } catch (error) {
    Logger.log('[INIT] ERROR: ' + error.stack);
    return JSON.stringify({ status: 'error', message: error.toString() });
  }
}

function clearAllCaches() {
  kpiDataCache = null;
  salesDataCache = null;
  try {
    const cache = CacheService.getScriptCache();
    cache.removeAll(['KPI_VERSION', 'SALES_VERSION']);
    const chunkKeys = [];
    for (let i = 0; i < 80; i++) {
      chunkKeys.push('KPI_DATA_' + i);
      chunkKeys.push('SALES_DATA_' + i);
    }
    try { cache.removeAll(chunkKeys); } catch (e) {}
  } catch (e) {
    Logger.log('[CACHE] clear error: ' + e.message);
  }
  return true;
}

function keepAlive() {
  try {
    getCachedKPIData_();
    getCachedSalesData_();
    Logger.log('[WARMUP] Caches warmed OK');
  } catch (e) {
    Logger.log('[WARMUP] Error: ' + e.message);
  }
}

// ==========================================
// CACHING (Chunked)
// ==========================================
const CHUNK_SIZE = 85000;

function putChunkedCache_(prefix, str, ttl) {
  const cache = CacheService.getScriptCache();
  const total = Math.ceil(str.length / CHUNK_SIZE);
  const entries = {};
  for (let i = 0; i < total; i++) {
    entries[prefix + '_' + i] = str.substring(i * CHUNK_SIZE, (i + 1) * CHUNK_SIZE);
  }
  entries[prefix + '_META'] = String(total);
  try { cache.putAll(entries, ttl); } catch (e) {
    Logger.log('[CACHE] putAll error for ' + prefix + ': ' + e.message);
  }
}

function getChunkedCache_(prefix) {
  const cache = CacheService.getScriptCache();
  const meta = cache.get(prefix + '_META');
  if (!meta) return null;
  const total = parseInt(meta, 10);
  const keys = [];
  for (let i = 0; i < total; i++) keys.push(prefix + '_' + i);
  const parts = cache.getAll(keys);
  let str = '';
  for (let i = 0; i < total; i++) {
    const chunk = parts[prefix + '_' + i];
    if (!chunk) return null;
    str += chunk;
  }
  try { return JSON.parse(str); } catch (e) { return null; }
}

function getCachedKPIData_() {
  const now = new Date().getTime();
  if (kpiDataCache && (now - kpiDataCache.timestamp < CACHE_DURATION_MS)) {
    return { data: kpiDataCache.data, version: kpiDataCache.version };
  }
  const cache = CacheService.getScriptCache();
  const cachedVersion = cache.get('KPI_VERSION');
  if (cachedVersion) {
    const parsed = getChunkedCache_('KPI_DATA');
    if (parsed) {
      kpiDataCache = { data: parsed, version: cachedVersion, timestamp: now };
      return { data: parsed, version: cachedVersion };
    }
  }
  const ss = SpreadsheetApp.openById('1cUeRvErR9jyH7zB2fIsM4p8styRINOCtIi8mYQZ7z1M');
  const sheet = ss.getSheetByName(KPI_SHEET_NAME);
  if (!sheet) throw new Error('Sheet "' + KPI_SHEET_NAME + '" not found');
  const values = sheet.getDataRange().getValues();
  const data = values.slice(1).filter(row => row[KPI_COLS.CHANNEL] && row[KPI_COLS.TYPE] && row[KPI_COLS.REV_VAT]);
  const newVersion = now.toString();
  kpiDataCache = { data: data, version: newVersion, timestamp: now };
  try {
    putChunkedCache_('KPI_DATA', JSON.stringify(data), 21600);
    cache.put('KPI_VERSION', newVersion, 21600);
  } catch (e) { Logger.log('[CACHE] Save error: ' + e.message); }
  return { data: data, version: newVersion };
}

function getCachedSalesData_() {
  const now = new Date().getTime();
  if (salesDataCache && (now - salesDataCache.timestamp < CACHE_DURATION_MS)) {
    return { data: salesDataCache.data };
  }
  const parsed = getChunkedCache_('SALES_DATA');
  if (parsed) {
    salesDataCache = { data: parsed, timestamp: now };
    return { data: parsed };
  }
  const ss = SpreadsheetApp.openById('1cUeRvErR9jyH7zB2fIsM4p8styRINOCtIi8mYQZ7z1M');
  const sheet = ss.getSheetByName(SALES_SHEET_NAME);
  if (!sheet) throw new Error('Sheet "' + SALES_SHEET_NAME + '" not found');
  const values = sheet.getDataRange().getValues();
  // Filter: only rows with date, net revenue > 0, valid year/month
  const data = values.slice(1).filter(row => {
    return row[SALES_COLS.DATE] &&
           typeof row[SALES_COLS.YEAR] === 'number' &&
           typeof row[SALES_COLS.MONTH_NUM] === 'number' &&
           typeof row[SALES_COLS.NET_REVENUE] === 'number' &&
           row[SALES_COLS.NET_REVENUE] !== 0;
  }).map(row => {
    // Serialize date to yyyy-mm-dd
    const d = row[SALES_COLS.DATE];
    let dateStr = '';
    if (d instanceof Date) {
      dateStr = Utilities.formatDate(d, 'GMT+7', 'yyyy-MM-dd');
    }
    const newRow = row.slice();
    newRow[SALES_COLS.DATE] = dateStr;
    return newRow;
  });
  salesDataCache = { data: data, timestamp: now };
  try {
    putChunkedCache_('SALES_DATA', JSON.stringify(data), 21600);
  } catch (e) { Logger.log('[CACHE] Save error: ' + e.message); }
  return { data: data };
}

// ==========================================
// FILTER OPTIONS BUILDER
// ==========================================
function buildFilterOptions_(kpiData, salesData) {
  const channels = new Set();
  const accounts = new Set();
  const years = new Set();
  const salesReps = new Set();
  const products = new Set();
  const customers = new Set();
  let kpiMinYear = 9999, kpiMaxYear = 0;

  kpiData.forEach(row => {
    const ch = row[KPI_COLS.CHANNEL];
    const ac = row[KPI_COLS.ACCOUNT];
    const dt = row[KPI_COLS.MONTH];
    if (ch) channels.add(ch.toString().trim());
    if (ac) accounts.add(ac.toString().trim());
    if (dt instanceof Date) {
      if (dt.getFullYear() < kpiMinYear) kpiMinYear = dt.getFullYear();
      if (dt.getFullYear() > kpiMaxYear) kpiMaxYear = dt.getFullYear();
    }
  });

  salesData.forEach(row => {
    const yr = row[SALES_COLS.YEAR];
    const rep = row[SALES_COLS.SALES_REP];
    const prod = row[SALES_COLS.PROD_NAME];
    const cust = row[SALES_COLS.CUST_FORMATTED] || row[SALES_COLS.CUST_NAME];
    if (typeof yr === 'number') years.add(yr);
    if (rep) salesReps.add(rep.toString().trim());
    if (prod) products.add(prod.toString().trim());
    if (cust) customers.add(cust.toString().trim());
  });

  return {
    channels: Array.from(channels).sort(),
    accounts: Array.from(accounts).sort(),
    years: Array.from(years).sort(),
    salesReps: Array.from(salesReps).sort(),
    products: Array.from(products).sort(),
    customers: Array.from(customers).sort(),
    kpiYearRange: { min: kpiMinYear, max: kpiMaxYear }
  };
}
