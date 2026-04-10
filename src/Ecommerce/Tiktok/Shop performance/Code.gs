
/************ CẤU HÌNH ************/
var APP_KEY = '6icoqpi3murfg';
var APP_SECRET = '98aa9b06cfe35b217ab124f72166dd98c853dbf4';

var BASE_URL = 'https://open-api.tiktokglobalshop.com';

// ⚙️ CẤU HÌNH THỜI GIAN MẶC ĐỊNH
var DEFAULT_DAYS_BACK = 30; // Lấy dữ liệu 30 ngày gần nhất
var MAX_EXECUTION_TIME = 4.5 * 60 * 1000; // 4.5 phút - để tránh timeout
var LOCK_KEY = 'SHOP_PERF_LOCK'; // Lock key để tránh chạy đồng thời
var PROPERTY_PREFIX = 'SHOP_PERF_';  // ✅ NEW: Prefix for properties

/************ ✅ HELPER: GET LATEST ACCESS_TOKEN FROM SHEET ************/
function getLatestAccessToken() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = 'RefreshAccessToken(Link)';
    var sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      throw new Error('SHEET_NOT_FOUND: Sheet "' + sheetName + '" not found in this spreadsheet. Please ensure IMPORTRANGE is working correctly.');
    }
    
    var dataRange = sheet.getDataRange();
    var values = dataRange.getValues();
    
    if (values.length < 2) {
      throw new Error('NO_DATA: Sheet "' + sheetName + '" has no data. Please check if IMPORTRANGE is importing data correctly.');
    }
    
    // Find row with latest access_token_expire_in (Column F)
    var latestRow = null;
    var latestExpireTime = null;
    
    for (var i = 1; i < values.length; i++) { // Skip header row
      var expireTimeCell = values[i][5]; // Column F (index 5)
      
      if (!expireTimeCell) continue; // Skip empty rows
      
      var expireTime;
      if (expireTimeCell instanceof Date) {
        expireTime = expireTimeCell;
      } else if (typeof expireTimeCell === 'string') {
        expireTime = new Date(expireTimeCell);
      } else {
        continue;
      }
      
      if (isNaN(expireTime.getTime())) continue; // Invalid date
      
      if (!latestExpireTime || expireTime > latestExpireTime) {
        latestExpireTime = expireTime;
        latestRow = i;
      }
    }
    
    if (latestRow === null) {
      throw new Error('NO_VALID_DATA: No valid expire time found in column F of sheet "' + sheetName + '". Please check data format (expected: mm/dd/yyyy hh:mm:ss).');
    }
    
    var accessToken = values[latestRow][3]; // Column D (index 3)
    
    if (!accessToken || accessToken === '') {
      throw new Error('EMPTY_TOKEN: Access token is empty in the latest row (expire time: ' + latestExpireTime + '). Please refresh the token.');
    }
    
    Logger.log('✅ Using access_token with expire time: ' + latestExpireTime);
    
    return String(accessToken).trim();
    
  } catch (error) {
    if (error.message.startsWith('SHEET_NOT_FOUND') || 
        error.message.startsWith('NO_DATA') || 
        error.message.startsWith('NO_VALID_DATA') || 
        error.message.startsWith('EMPTY_TOKEN')) {
      throw error; // Rethrow custom errors
    }
    
    throw new Error('TOKEN_FETCH_ERROR: Failed to get access token from sheet "RefreshAccessToken(Link)". Error: ' + error.toString() + '\n\nPlease check:\n1. Sheet exists\n2. IMPORTRANGE is working\n3. Data format is correct');
  }
}

/************ HÀM TẠO SIGN ************/
function generateSign(appSecret, baseUrl, path, queryParams, bodyObj, contentType) {
  var keys = Object.keys(queryParams)
    .filter(function(k) { return k !== 'sign' && k !== 'access_token'; })
    .sort();

  var paramString = '';
  keys.forEach(function(k) {
    paramString += k + String(queryParams[k]);
  });

  var signString = path + paramString;

  if (contentType !== 'multipart/form-data' && bodyObj && Object.keys(bodyObj).length > 0) {
    var bodyStr = JSON.stringify(bodyObj);
    signString += bodyStr;
  }

  var wrapped = appSecret + signString + appSecret;

  var signatureBytes = Utilities.computeHmacSha256Signature(wrapped, appSecret);
  var sign = signatureBytes.map(function(b) {
    var v = (b < 0 ? b + 256 : b);
    return ('0' + v.toString(16)).slice(-2);
  }).join('');

  return sign;
}


/************ HÀM LẤY SHOP_CIPHER ************/
function getFirstShopCipher() {
  var timestamp = Math.floor(Date.now() / 1000);

  var queryParams = {
    app_key: APP_KEY,
    timestamp: timestamp
  };

  var path = '/authorization/202309/shops';
  var bodyObj = {};
  var contentType = 'application/json';

  var sign = generateSign(APP_SECRET, BASE_URL, path, queryParams, bodyObj, contentType);
  queryParams.sign = sign;

  var queryStr = Object.keys(queryParams)
    .map(function(k) { return encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]); })
    .join('&');
  var url = BASE_URL + path + '?' + queryStr;

  var headers = {
    'content-type': contentType,
    'x-tts-access-token': getLatestAccessToken() // ✅ Dynamic token
  };

  var options = {
    method: 'get',
    headers: headers,
    muteHttpExceptions: true
  };

  var res = UrlFetchApp.fetch(url, options);

  if (res.getResponseCode() !== 200) {
    throw new Error('GetAuthorizedShops failed: ' + res.getContentText());
  }

  var data = JSON.parse(res.getContentText());

  if (!data.data || !data.data.shops || data.data.shops.length === 0) {
    throw new Error('No shops returned from GetAuthorizedShops');
  }

  return data.data.shops[0].cipher;
}


/************ 🆕 HÀM GỌI SHOP PERFORMANCE API ************/
function fetchShopPerformance(shopCipher, startDate, endDate, withComparison, granularity, currency) {
  var timestamp = Math.floor(Date.now() / 1000);

  var queryParams = {
    app_key: APP_KEY,
    timestamp: timestamp,
    shop_cipher: shopCipher,
    start_date_ge: startDate,  // Format: YYYY-MM-DD
    end_date_lt: endDate,      // Format: YYYY-MM-DD
    version: '202405'
  };

  // Thêm các tham số tùy chọn nếu có
  if (withComparison !== undefined) {
    queryParams.with_comparison = withComparison;
  }
  if (granularity) {
    queryParams.granularity = granularity; // 'ALL' hoặc '1D'
  }
  if (currency) {
    queryParams.currency = currency; // 'USD' hoặc 'LOCAL'
  }

  var path = '/analytics/202405/shop/performance';
  var contentType = 'application/json';
  var bodyObj = {};

  var sign = generateSign(APP_SECRET, BASE_URL, path, queryParams, bodyObj, contentType);
  queryParams.sign = sign;

  var queryStr = Object.keys(queryParams)
    .map(function(k) { return encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]); })
    .join('&');
  var url = BASE_URL + path + '?' + queryStr;

  var headers = {
    'content-type': contentType,
    'x-tts-access-token': getLatestAccessToken() // ✅ Dynamic token
  };

  var options = {
    method: 'get',
    headers: headers,
    muteHttpExceptions: true
  };

  Logger.log('🔗 Calling API: ' + url);

  var res = UrlFetchApp.fetch(url, options);
  
  if (res.getResponseCode() !== 200) {
    throw new Error('GetShopPerformance failed: ' + res.getContentText());
  }

  return JSON.parse(res.getContentText());
}


/************ 🆕 HELPER: LẤY GIÁ TRỊ TỪ BREAKDOWN ARRAY ************/
function getBreakdownValue(breakdownArray, type) {
  if (!breakdownArray || !Array.isArray(breakdownArray)) {
    return '';
  }
  
  for (var i = 0; i < breakdownArray.length; i++) {
    if (breakdownArray[i].type === type) {
      return breakdownArray[i].amount || '';
    }
  }
  
  return '';
}


/************ 🆕 CHUYỂN ĐỔI PERFORMANCE DATA → ROWS ************/
function convertPerformanceToRows(performanceData, latestAvailableDate) {
  var allRows = [];
  
  if (!performanceData || !performanceData.intervals) {
    return allRows;
  }
  
  performanceData.intervals.forEach(function(interval) {
    var row = [
      // Thông tin ngày
      interval.start_date || '',
      interval.end_date || '',
      latestAvailableDate || '',
      
      // Average Order Value
      interval.avg_order_value ? interval.avg_order_value.amount : '',
      interval.avg_order_value ? interval.avg_order_value.currency : '',
      
      // Average Product Page Visitors
      interval.avg_product_page_visitors || '',
      getBreakdownValue(interval.avg_product_page_visitor_breakdowns, 'LIVE'),
      getBreakdownValue(interval.avg_product_page_visitor_breakdowns, 'VIDEO'),
      getBreakdownValue(interval.avg_product_page_visitor_breakdowns, 'PRODUCT_CARD'),
      
      // Buyers
      interval.buyers || '',
      getBreakdownValue(interval.buyer_breakdowns, 'LIVE'),
      getBreakdownValue(interval.buyer_breakdowns, 'VIDEO'),
      getBreakdownValue(interval.buyer_breakdowns, 'PRODUCT_CARD'),
      
      // Cancellations and Returns
      interval.cancellations_and_returns || '',
      
      // GMV (Gross Merchandise Value)
      interval.gmv ? interval.gmv.amount : '',
      interval.gmv ? interval.gmv.currency : '',
      getBreakdownValue(interval.gmv_breakdowns, 'LIVE'),
      getBreakdownValue(interval.gmv_breakdowns, 'VIDEO'),
      getBreakdownValue(interval.gmv_breakdowns, 'PRODUCT_CARD'),
      
      // Orders
      interval.orders || '',
      
      // Product Impressions
      interval.product_impressions || '',
      getBreakdownValue(interval.product_impression_breakdowns, 'LIVE'),
      getBreakdownValue(interval.product_impression_breakdowns, 'VIDEO'),
      getBreakdownValue(interval.product_impression_breakdowns, 'PRODUCT_CARD'),
      
      // Product Page Views
      interval.product_page_views || '',
      getBreakdownValue(interval.product_page_view_breakdowns, 'LIVE'),
      getBreakdownValue(interval.product_page_view_breakdowns, 'VIDEO'),
      getBreakdownValue(interval.product_page_view_breakdowns, 'PRODUCT_CARD'),
      
      // Refunds
      interval.refunds ? interval.refunds.amount : '',
      interval.refunds ? interval.refunds.currency : '',
      
      // SKU Orders & Units Sold
      interval.sku_orders || '',
      interval.units_sold || ''
    ];
    
    allRows.push(row);
  });
  
  return allRows;
}

/************ 🆕 SETUP SHEET VỚI HEADER - IMPROVED ************/
function setupPerformanceSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = 'Shop Performance';
  var sheet = ss.getSheetByName(sheetName);
  
  var headers = [
    'Start Date',
    'End Date',
    'Latest Available Date',
    'Avg Order Value (Amount)',
    'Avg Order Value (Currency)',
    'Avg Product Page Visitors',
    'Avg Product Page Visitors (LIVE)',
    'Avg Product Page Visitors (VIDEO)',
    'Avg Product Page Visitors (PRODUCT_CARD)',
    'Buyers',
    'Buyers (LIVE)',
    'Buyers (VIDEO)',
    'Buyers (PRODUCT_CARD)',
    'Cancellations and Returns',
    'GMV (Amount)',
    'GMV (Currency)',
    'GMV (LIVE)',
    'GMV (VIDEO)',
    'GMV (PRODUCT_CARD)',
    'Orders',
    'Product Impressions',
    'Product Impressions (LIVE)',
    'Product Impressions (VIDEO)',
    'Product Impressions (PRODUCT_CARD)',
    'Product Page Views',
    'Product Page Views (LIVE)',
    'Product Page Views (VIDEO)',
    'Product Page Views (PRODUCT_CARD)',
    'Refunds (Amount)',
    'Refunds (Currency)',
    'SKU Orders',
    'Units Sold'
  ];
  
  // ✅ TỰ ĐỘNG XÁC ĐỊNH - không hard code
  var numHeaderColumns = headers.length;
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    Logger.log('📄 Created new sheet: ' + sheetName);
  } else {
    // ✅ CHANGED: Do NOT clear data - preserve old data outside rolling window
    Logger.log('📊 Sheet exists - preserving data outside rolling window');
  }
  
  // Write headers
  sheet.getRange(1, 1, 1, numHeaderColumns).setValues([headers]);
  
  var headerRange = sheet.getRange(1, 1, 1, numHeaderColumns);
  headerRange.setBackground('#4285f4')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);
  
  sheet.setFrozenRows(1);
  
  Logger.log('✅ Sheet setup complete (' + numHeaderColumns + ' columns). Formula columns safe.');
  
  return { sheet: sheet, numColumns: numHeaderColumns };
}

/************ 🆕 GHI ROWS VÀO SHEET ************/
function writePerformanceRows(sheet, rows) {
  if (rows.length === 0) {
    Logger.log('⚠️ No data to write');
    return 0;
  }
  
  var startRow = 2; // Bắt đầu từ row 2 (sau header)
  
  sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
  
  Logger.log('📝 Wrote ' + rows.length + ' rows to sheet');
  
  return rows.length;
}

/************ 🆕 SMART WRITE WITH ROLLING WINDOW ************/
function smartWritePerformanceRows(sheet, newRows, rollingDays) {
  if (newRows.length === 0) {
    Logger.log('⚠️ No new data to write');
    return 0;
  }
  
  // Calculate rolling window cutoff date
  var today = new Date();
  var cutoffDate = new Date(today);
  cutoffDate.setDate(cutoffDate.getDate() - rollingDays);
  var cutoffDateStr = Utilities.formatDate(cutoffDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  
  Logger.log('📅 Rolling window cutoff: ' + cutoffDateStr + ' (keeping data older than this)');
  
  // Read existing data
  var lastRow = sheet.getLastRow();
  var existingRows = [];
  var preservedCount = 0;
  
  if (lastRow > 1) {
    var existingData = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    
    // Keep rows older than cutoff date
    existingData.forEach(function(row) {
      var startDate = row[0]; // Column A: Start Date
      
      if (startDate) {
        var startDateStr;
        if (startDate instanceof Date) {
          startDateStr = Utilities.formatDate(startDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        } else {
          startDateStr = startDate.toString();
        }
        
        // Keep if older than cutoff
        if (startDateStr < cutoffDateStr) {
          existingRows.push(row);
          preservedCount++;
        }
      }
    });
  }
  
  Logger.log('🔒 Preserved ' + preservedCount + ' rows older than ' + cutoffDateStr);
  Logger.log('🔄 Adding ' + newRows.length + ' rows in rolling window');
  
  // Combine: old data + new data
  var allRows = existingRows.concat(newRows);
  
  // Clear old data (only columns 1-32, preserving formula columns)
  if (lastRow > 1) {
    var numColumns = newRows[0].length;
    sheet.getRange(2, 1, lastRow - 1, numColumns).clearContent();
  }
  
  // Write combined data
  if (allRows.length > 0) {
    sheet.getRange(2, 1, allRows.length, allRows[0].length).setValues(allRows);
  }
  
  Logger.log('✅ Total rows in sheet: ' + allRows.length + ' (preserved: ' + preservedCount + ', new: ' + newRows.length + ')');
  
  return allRows.length;
}

/************ ALTERNATIVE: Get numDataColumns dynamically from headers ************/
function autoResizePerformanceColumnsDynamic(sheet) {
  // ✅ Đọc số cột từ header row để tự động
  var headerRange = sheet.getRange(1, 1, 1, sheet.getLastColumn());
  var headers = headerRange.getValues()[0];
  
  // Đếm số header không rỗng
  var numDataColumns = 0;
  for (var i = 0; i < headers.length; i++) {
    if (headers[i] === '') {
      break; // Dừng khi gặp header rỗng
    }
    numDataColumns++;
  }
  
  Logger.log('📊 Detected ' + numDataColumns + ' data columns');
  
  for (var i = 1; i <= numDataColumns; i++) {
    try {
      sheet.autoResizeColumn(i);
    } catch (e) {
      // Ignore errors
    }
  }
  
  Logger.log('✅ Columns 1-' + numDataColumns + ' auto-resized. Columns ' + (numDataColumns + 1) + '+ remain unchanged.');
}

/************ AUTO RESIZE PERFORMANCE COLUMNS (STATIC: 32 columns) ************/
function autoResizePerformanceColumns(sheet, numColumns) {
  // ✅ TỰ ĐỘNG - không hard code
  // numColumns được truyền từ setupPerformanceSheet()
  
  Logger.log('📊 Resizing columns 1-' + numColumns + '...');
  
  for (var i = 1; i <= numColumns; i++) {
    try {
      sheet.autoResizeColumn(i);
    } catch (e) {
      // Ignore errors
    }
  }
  
  Logger.log('✅ Columns 1-' + numColumns + ' auto-resized. Formula columns preserved.');
}

/************ 🆕 FORMAT NUMBER COLUMNS ************/
function formatPerformanceColumns(sheet, totalRows) {
  if (totalRows < 1) return;
  
  // Format amount columns (GMV, Refunds, etc.)
  var amountColumns = [4, 15, 17, 18, 19, 29]; // Các cột chứa số tiền
  
  amountColumns.forEach(function(col) {
    try {
      var range = sheet.getRange(2, col, totalRows, 1);
      range.setNumberFormat('#,##0.00');
    } catch (e) {
      Logger.log('⚠️ Could not format column ' + col + ': ' + e.toString());
    }
  });
  
  // Format number columns (Orders, Visitors, etc.)
  var numberColumns = [6, 7, 8, 9, 10, 11, 12, 13, 14, 20, 21, 22, 23, 24, 25, 26, 27, 28, 31, 32];
  
  numberColumns.forEach(function(col) {
    try {
      var range = sheet.getRange(2, col, totalRows, 1);
      range.setNumberFormat('#,##0');
    } catch (e) {
      Logger.log('⚠️ Could not format column ' + col + ': ' + e.toString());
    }
  });
  
  Logger.log('✅ Columns formatted');
}


/************ 🆕 HÀM CHÍNH - FETCH SHOP PERFORMANCE ************/
function mainFetchShopPerformance() {
  var lock = acquireLock();
  if (!lock) {
    Logger.log('⚠️ Another instance is running. Exiting...');
    return;
  }
  
  // ✅ Detect if manual run or trigger run
  var isManualRun = false;
  try {
    SpreadsheetApp.getUi();
    isManualRun = true;
  } catch (e) {
    isManualRun = false;
  }
  
  try {
    Logger.clear();
    
    Logger.log('╔═══════════════════════════════════════════╗');
    Logger.log('📊 TIKTOK SHOP - FETCH SHOP PERFORMANCE');
    Logger.log('╚═══════════════════════════════════════════╝\n');
    
    var startTime = Date.now();
    
    // 1. Lấy shop_cipher
    Logger.log('🔍 Getting shop cipher...');
    var shopCipher = getFirstShopCipher();
    Logger.log('✅ Shop cipher: ' + shopCipher);
    
    // 2. Tính toán ngày bắt đầu và kết thúc
    var today = new Date();
    var endDate = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    
    var startDateObj = new Date(today);
    startDateObj.setDate(startDateObj.getDate() - DEFAULT_DAYS_BACK);
    var startDate = Utilities.formatDate(startDateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    
    Logger.log('📅 Date range: ' + startDate + ' to ' + endDate);
    
    // 3. Gọi API
    Logger.log('\n🌐 Fetching shop performance data...');
    var json = fetchShopPerformance(
      shopCipher,
      startDate,
      endDate,
      false,
      '1D',
      'LOCAL'
    );
    
    if (json.code !== 0) {
      throw new Error('API Error - code: ' + json.code + ', message: ' + json.message);
    }
    
    Logger.log('✅ API response received');
    
    // 4. Parse dữ liệu
    var latestAvailableDate = json.data.latest_available_date || '';
    var performanceData = json.data.performance || {};
    
    Logger.log('📊 Latest available date: ' + latestAvailableDate);
    
    var rows = convertPerformanceToRows(performanceData, latestAvailableDate);
    Logger.log('📋 Converted to ' + rows.length + ' rows');
    
    // 5. Setup sheet và ghi dữ liệu
    Logger.log('\n📝 Writing to sheet...');
    var sheetInfo = setupPerformanceSheet();
    var sheet = sheetInfo.sheet;
    var numColumns = sheetInfo.numColumns;
    
    // ✅ CHANGED: Use smart write to preserve data outside rolling window
    var rowsWritten = smartWritePerformanceRows(sheet, rows, DEFAULT_DAYS_BACK);
    
    // 6. Format và resize - CHỈ data columns
    formatPerformanceColumns(sheet, rowsWritten);
    autoResizePerformanceColumns(sheet, numColumns);
    
    // ✅ Lưu thời gian sync
    saveLastSyncTime();
    
    var duration = (Date.now() - startTime) / 1000;
    
    Logger.log('\n╔═══════════════════════════════════════════╗');
    Logger.log('✅ PROCESS COMPLETED');
    Logger.log('   Total rows: ' + rowsWritten);
    Logger.log('   Date range: ' + startDate + ' to ' + endDate);
    Logger.log('   Duration: ' + duration.toFixed(2) + ' seconds');
    Logger.log('╚═══════════════════════════════════════════╝');
    
    // ✅ Show alert only if manual run
    if (isManualRun) {
      SpreadsheetApp.getUi().alert(
        '✅ Success!\n\n' +
        'Total rows: ' + rowsWritten + '\n' +
        'Date range: ' + startDate + ' to ' + endDate + '\n' +
        'Duration: ' + duration.toFixed(2) + 's\n' +
        'Sheet: Shop Performance'
      );
    }
    
  } catch (error) {
    Logger.log('❌ ERROR: ' + error.toString());
    Logger.log('Stack: ' + error.stack);
    
    // ✅ Show alert only if manual run
    if (isManualRun) {
      SpreadsheetApp.getUi().alert('❌ Error: ' + error.toString());
    }
  } finally {
    if (lock) {
      lock.releaseLock();
      Logger.log('🔓 Lock released');
    }
  }
}

/************ 🆕 LƯU THỜI GIAN SYNC CUỐI CÙNG ************/
function saveLastSyncTime() {
  var props = PropertiesService.getScriptProperties();
  var timestamp = Math.floor(Date.now() / 1000);
  props.setProperty(PROPERTY_PREFIX + 'lastSyncTime', String(timestamp));
  Logger.log('💾 Saved last sync time: ' + new Date(timestamp * 1000).toString());
}

function getLastSyncTime() {
  var props = PropertiesService.getScriptProperties();
  var lastSync = props.getProperty(PROPERTY_PREFIX + 'lastSyncTime');
  return lastSync ? parseInt(lastSync) : null;
}

/************ 🆕 SYNC CHỈ DỮ LIỆU MỚI ************/
function syncIncrementalPerformance() {
  var lock = acquireLock();
  if (!lock) {
    Logger.log('⚠️ Another instance is running. Exiting...');
    return;
  }
  
  // ✅ Detect if manual run or trigger run
  var isManualRun = false;
  try {
    SpreadsheetApp.getUi();
    isManualRun = true;
  } catch (e) {
    isManualRun = false;
  }
  
  try {
    Logger.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
    Logger.log('🔄 INCREMENTAL SYNC - SHOP PERFORMANCE');
    Logger.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n');
    
    var startTime = Date.now();
    
    var lastSyncTime = getLastSyncTime();
    
    if (!lastSyncTime) {
      Logger.log('⚠️ No previous sync found. Running full sync...');
      
      // ✅ Show alert only if manual run
      if (isManualRun) {
        SpreadsheetApp.getUi().alert(
          '⚠️ No Previous Sync',
          'No sync history found.\nRunning full sync for last 30 days...',
          SpreadsheetApp.getUi().ButtonSet.OK
        );
      }
      
      // Release lock before calling mainFetchShopPerformance
      if (lock) {
        lock.releaseLock();
        Logger.log('🔓 Lock released before full sync');
      }
      
      mainFetchShopPerformance();
      return;
    }
    
    var syncFromDate = new Date(lastSyncTime * 1000);
    Logger.log('📅 Last sync: ' + syncFromDate.toString());
    
    // Tính số ngày từ lần sync cuối đến hôm nay
    var today = new Date();
    var daysSinceSync = Math.ceil((today - syncFromDate) / (1000 * 60 * 60 * 24));
    
    Logger.log('📊 Days since last sync: ' + daysSinceSync);
    
    // Nếu đã quá 60 ngày, chạy full sync
    if (daysSinceSync > 60) {
      Logger.log('⚠️ Too many days since last sync. Running full sync...');
      
      // ✅ Show alert only if manual run
      if (isManualRun) {
        SpreadsheetApp.getUi().alert(
          '⚠️ Long Time Since Last Sync',
          'Last sync was ' + daysSinceSync + ' days ago.\nRunning full sync for last 30 days...',
          SpreadsheetApp.getUi().ButtonSet.OK
        );
      }
      
      // Release lock before calling mainFetchShopPerformance
      if (lock) {
        lock.releaseLock();
        Logger.log('🔓 Lock released before full sync');
      }
      
      mainFetchShopPerformance();
      return;
    }
    
    // Lấy shop_cipher
    Logger.log('🔍 Getting shop cipher...');
    var shopCipher = getFirstShopCipher();
    Logger.log('✅ Shop cipher: ' + shopCipher);
    
    // ✅ CHANGED: Fetch full rolling window (30 days) for clean sync
    var startDateObj = new Date(today);
    startDateObj.setDate(startDateObj.getDate() - DEFAULT_DAYS_BACK);
    var startDate = Utilities.formatDate(startDateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var endDate = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    
    Logger.log('📅 Syncing rolling window: ' + startDate + ' to ' + endDate + ' (' + DEFAULT_DAYS_BACK + ' days)');
    
    // Gọi API
    Logger.log('\n🌐 Fetching updated performance data...');
    var json = fetchShopPerformance(
      shopCipher,
      startDate,
      endDate,
      false,
      '1D',
      'LOCAL'
    );
    
    if (json.code !== 0) {
      throw new Error('API Error - code: ' + json.code + ', message: ' + json.message);
    }
    
    Logger.log('✅ API response received');
    
    var latestAvailableDate = json.data.latest_available_date || '';
    var performanceData = json.data.performance || {};
    
    var rows = convertPerformanceToRows(performanceData, latestAvailableDate);
    Logger.log('📋 Converted to ' + rows.length + ' rows');
    
    if (rows.length === 0) {
      Logger.log('ℹ️ No new data to sync');
      
      // ✅ Show alert only if manual run
      if (isManualRun) {
        SpreadsheetApp.getUi().alert(
          'ℹ️ No New Data',
          'No updates found since last sync.',
          SpreadsheetApp.getUi().ButtonSet.OK
        );
      }
      return;
    }
    
    // Get existing sheet
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Shop Performance');
    
    if (!sheet) {
      Logger.log('⚠️ Sheet not found. Creating new sheet...');
      var sheetInfo = setupPerformanceSheet();
      sheet = sheetInfo.sheet;
    }
    
    // ✅ CHANGED: Use rolling window approach instead of incremental update
    Logger.log('\n📝 Updating sheet with rolling window...');
    
    // Use smartWritePerformanceRows with DEFAULT_DAYS_BACK
    // This will:
    // 1. Keep data older than 30 days
    // 2. Clear data in rolling window (last 30 days)
    // 3. Write fresh data for rolling window
    // → Guarantees no duplicates
    var rowsWritten = smartWritePerformanceRows(sheet, rows, DEFAULT_DAYS_BACK);
    
    // Format - get column count from sheet
    var numColumns = sheet.getRange(1, 1, 1, sheet.getMaxColumns()).getValues()[0].filter(String).length;
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      formatPerformanceColumns(sheet, lastRow - 1);
      autoResizePerformanceColumns(sheet, numColumns);
    }
    
    // Lưu sync time mới
    saveLastSyncTime();
    
    var duration = (Date.now() - startTime) / 1000;
    
    Logger.log('\n━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
    Logger.log('✅ INCREMENTAL SYNC COMPLETED');
    Logger.log('   Rows processed: ' + rows.length);
    Logger.log('   Date range: ' + startDate + ' to ' + endDate);
    Logger.log('   Duration: ' + duration.toFixed(2) + 's');
    Logger.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
    
    // ✅ Show alert only if manual run
    if (isManualRun) {
      SpreadsheetApp.getUi().alert(
        '✅ Sync Complete!\n\n' +
        'Rows processed: ' + rows.length + '\n' +
        'Date range: ' + startDate + ' to ' + endDate + '\n' +
        'Duration: ' + duration.toFixed(2) + 's'
      );
    }
    
  } catch (error) {
    Logger.log('❌ ERROR: ' + error.toString());
    Logger.log('Stack: ' + error.stack);
    
    // ✅ Show alert only if manual run
    if (isManualRun) {
      SpreadsheetApp.getUi().alert('❌ Error: ' + error.toString());
    }
  } finally {
    if (lock) {
      lock.releaseLock();
      Logger.log('🔓 Lock released');
    }
  }
}


/************ 🆕 CẬP NHẬT DỮ LIỆU VÀO SHEET ************/
function updatePerformanceData(sheet, newRows) {
  var dataRange = sheet.getDataRange();
  var existingData = dataRange.getValues();
  
  // Tạo map của existing data (key = start_date)
  var existingMap = {};
  for (var i = 1; i < existingData.length; i++) { // Skip header
    var startDate = existingData[i][0]; // Column A: Start Date
    if (startDate) {
      existingMap[startDate.toString()] = i + 1; // Store row number (1-indexed)
    }
  }
  
  var updatedCount = 0;
  var addedCount = 0;
  
  newRows.forEach(function(row) {
    var startDate = row[0];
    var rowNumber = existingMap[startDate.toString()];
    
    if (rowNumber) {
      // Update existing row
      sheet.getRange(rowNumber, 1, 1, row.length).setValues([row]);
      updatedCount++;
      Logger.log('   ✏️ Updated: ' + startDate);
    } else {
      // Append new row
      var lastRow = sheet.getLastRow();
      sheet.getRange(lastRow + 1, 1, 1, row.length).setValues([row]);
      addedCount++;
      Logger.log('   ➕ Added: ' + startDate);
    }
  });
  
  Logger.log('📊 Updated: ' + updatedCount + ' rows, Added: ' + addedCount + ' rows');
  
  SpreadsheetApp.flush();
}

/************ 🆕 SETUP AUTO SYNC ************/
function setupDailySync() {
  var ui = SpreadsheetApp.getUi();
  
  // Bước 1: Chọn loại trigger
  var typeResponse = ui.prompt(
    '⏰ Setup Auto Sync',
    'Choose sync interval type:\n\n' +
    '1 = Every X Minutes (starts now)\n' +
    '2 = Every X Hours (starts now)\n' +
    '3 = Every X Days (runs at 2:00 AM)\n\n' +
    'Enter number (1-3):',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (typeResponse.getSelectedButton() != ui.Button.OK) {
    return;
  }
  
  var typeChoice = parseInt(typeResponse.getResponseText());
  
  if (typeChoice < 1 || typeChoice > 3 || isNaN(typeChoice)) {
    ui.alert('❌ Invalid choice. Please enter 1, 2, or 3');
    return;
  }
  
  // Bước 2: Nhập interval value
  var promptText, minValue, maxValue, type;
  
  if (typeChoice == 1) {
    promptText = 'Enter interval in MINUTES (1-1440):';
    minValue = 1;
    maxValue = 1440;
    type = 'minutes';
  } else if (typeChoice == 2) {
    promptText = 'Enter interval in HOURS (1-24):';
    minValue = 1;
    maxValue = 24;
    type = 'hours';
  } else {
    promptText = 'Enter interval in DAYS (1-365):\n(Will run at 2:00 AM)';
    minValue = 1;
    maxValue = 365;
    type = 'days';
  }
  
  var valueResponse = ui.prompt(
    '⏰ Setup Auto Sync',
    promptText,
    ui.ButtonSet.OK_CANCEL
  );
  
  if (valueResponse.getSelectedButton() != ui.Button.OK) {
    return;
  }
  
  var value = parseInt(valueResponse.getResponseText());
  
  if (isNaN(value) || value < minValue || value > maxValue) {
    ui.alert('❌ Invalid value. Must be between ' + minValue + ' and ' + maxValue);
    return;
  }
  
  // Bước 3: Tạo trigger
  try {
    var message = createAutoSyncTrigger(type, value);
    ui.alert('✅ Success!', message, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('❌ Error', 'Failed to create trigger: ' + error.toString(), ui.ButtonSet.OK);
  }
}


/************ 🆕 TẠO AUTO SYNC TRIGGER ************/
function createAutoSyncTrigger(type, value) {
  // Xóa tất cả trigger cũ
  var triggers = ScriptApp.getProjectTriggers();
  var removedCount = 0;
  
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'syncIncrementalPerformance') {
      ScriptApp.deleteTrigger(trigger);
      removedCount++;
    }
  });
  
  if (removedCount > 0) {
    Logger.log('🗑️ Removed ' + removedCount + ' old sync trigger(s)');
  }
  
  var trigger;
  var message;
  
  if (type === 'minutes') {
    trigger = ScriptApp.newTrigger('syncIncrementalPerformance')
      .timeBased()
      .everyMinutes(value)
      .create();
    message = 'Auto sync enabled!\n\nSyncs every ' + value + ' minute(s)\nStarts from now.';
    
  } else if (type === 'hours') {
    trigger = ScriptApp.newTrigger('syncIncrementalPerformance')
      .timeBased()
      .everyHours(value)
      .create();
    message = 'Auto sync enabled!\n\nSyncs every ' + value + ' hour(s)\nStarts from now.';
    
  } else if (type === 'days') {
    trigger = ScriptApp.newTrigger('syncIncrementalPerformance')
      .timeBased()
      .everyDays(value)
      .atHour(2)
      .create();
    message = 'Auto sync enabled!\n\nSyncs every ' + value + ' day(s)\nRuns at 2:00 AM.';
  } else {
    throw new Error('Invalid trigger type: ' + type);
  }
  
  Logger.log('✅ Auto sync trigger created: ' + type + ' = ' + value);
  
  return message;
}


/************ 🆕 XÓA AUTO SYNC TRIGGER ************/
function removeDailySync() {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'syncIncrementalPerformance') {
      ScriptApp.deleteTrigger(trigger);
      removed++;
    }
  });
  
  Logger.log('🗑️ Removed ' + removed + ' auto sync trigger(s)');
  
  var ui = SpreadsheetApp.getUi();
  ui.alert(
    '✅ Auto Sync Disabled',
    removed > 0 
      ? 'Removed ' + removed + ' auto sync trigger(s)' 
      : 'No auto sync triggers found',
    ui.ButtonSet.OK
  );
}

/************ 🆕 VIEW: Display current access_token ************/
function viewCurrentAccessToken() {
  var ui = SpreadsheetApp.getUi();
  
  try {
    var accessToken = getLatestAccessToken();
    
    // Get expire time info
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('RefreshAccessToken(Link)');
    var dataRange = sheet.getDataRange();
    var values = dataRange.getValues();
    
    var latestRow = null;
    var latestExpireTime = null;
    
    for (var i = 1; i < values.length; i++) {
      var expireTimeCell = values[i][5]; // Column F
      if (!expireTimeCell) continue;
      
      var expireTime = (expireTimeCell instanceof Date) ? expireTimeCell : new Date(expireTimeCell);
      if (isNaN(expireTime.getTime())) continue;
      
      if (!latestExpireTime || expireTime > latestExpireTime) {
        latestExpireTime = expireTime;
        latestRow = i;
      }
    }
    
    var refreshTime = values[latestRow][0] || 'N/A'; // Column A - timestamp_call
    
    var maskedToken = accessToken.substring(0, 12) + '...' + accessToken.substring(accessToken.length - 12);
    
    ui.alert(
      '🔑 Current Access Token',
      'Token (masked): ' + maskedToken + '\n\n' +
      'Full token: ' + accessToken + '\n\n' +
      'Refreshed at: ' + refreshTime + '\n' +
      'Expires at: ' + latestExpireTime + '\n\n' +
      'Source: Sheet "RefreshAccessToken(Link)"',
      ui.ButtonSet.OK
    );
    
  } catch (error) {
    ui.alert(
      '❌ Error',
      'Failed to get access token:\n\n' + error.message + '\n\n' +
      'Please check:\n' +
      '1. Sheet "RefreshAccessToken(Link)" exists\n' +
      '2. IMPORTRANGE is working\n' +
      '3. Data is being refreshed',
      ui.ButtonSet.OK
    );
  }
}


/************ 🆕 VIEW: Display active auto sync triggers ************/
function viewAutoSyncTriggers() {
  var ui = SpreadsheetApp.getUi();
  
  try {
    var triggers = ScriptApp.getProjectTriggers();
    var syncTriggers = [];
    
    triggers.forEach(function(trigger) {
      if (trigger.getHandlerFunction() === 'syncIncrementalPerformance') {
        var eventType = trigger.getEventType();
        
        if (eventType === ScriptApp.EventType.CLOCK) {
          // Time-based trigger
          var triggerSource = trigger.getTriggerSource();
          
          if (triggerSource === ScriptApp.TriggerSource.CLOCK) {
            syncTriggers.push({
              id: trigger.getUniqueId(),
              handler: trigger.getHandlerFunction(),
              type: 'Time-based'
            });
          }
        }
      }
    });
    
    if (syncTriggers.length === 0) {
      ui.alert(
        'ℹ️ No Auto Sync Triggers',
        'No automatic sync triggers found.\n\n' +
        'To enable auto sync:\n' +
        '1. Click "⏰ Enable Auto Sync" from menu\n' +
        '2. Choose interval (minutes/hours/days)',
        ui.ButtonSet.OK
      );
      return;
    }
    
    var message = 'Found ' + syncTriggers.length + ' active auto sync trigger(s):\n\n';
    
    syncTriggers.forEach(function(trigger, index) {
      message += (index + 1) + '. ' + trigger.handler + '\n';
      message += '   Type: ' + trigger.type + '\n';
      message += '   ID: ' + trigger.id.substring(0, 16) + '...\n\n';
    });
    
    message += 'To disable auto sync:\n';
    message += 'Click "⏹️ Disable Auto Sync" from menu';
    
    ui.alert(
      '⏰ Active Auto Sync Triggers',
      message,
      ui.ButtonSet.OK
    );
    
  } catch (error) {
    ui.alert(
      '❌ Error',
      'Failed to retrieve triggers:\n\n' + error.toString(),
      ui.ButtonSet.OK
    );
  }
}

/************ 🆕 HÀM FETCH VỚI CUSTOM DATE RANGE ************/
function fetchShopPerformanceCustom() {
  var ui = SpreadsheetApp.getUi();
  
  // Nhập start date
  var startResponse = ui.prompt(
    '📅 Start Date',
    'Enter start date (YYYY-MM-DD):',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (startResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  var startDate = startResponse.getResponseText().trim();
  
  // Nhập end date
  var endResponse = ui.prompt(
    '📅 End Date',
    'Enter end date (YYYY-MM-DD):',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (endResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  var endDate = endResponse.getResponseText().trim();
  
  // Validate date format
  var dateRegex = /^\d{4}-\d{2}-\d{2}$/;
  if (!dateRegex.test(startDate) || !dateRegex.test(endDate)) {
    ui.alert('❌ Invalid date format. Please use YYYY-MM-DD format.');
    return;
  }
  
  try {
    Logger.clear();
    
    Logger.log('╔═══════════════════════════════════════════╗');
    Logger.log('📊 TIKTOK SHOP - CUSTOM DATE RANGE');
    Logger.log('╚═══════════════════════════════════════════╝\n');
    
    var startTime = Date.now();
    
    Logger.log('🔍 Getting shop cipher...');
    var shopCipher = getFirstShopCipher();
    Logger.log('✅ Shop cipher: ' + shopCipher);
    Logger.log('📅 Date range: ' + startDate + ' to ' + endDate);
    
    Logger.log('\n🌐 Fetching shop performance data...');
    var json = fetchShopPerformance(
      shopCipher,
      startDate,
      endDate,
      false,
      '1D',
      'LOCAL'
    );
    
    if (json.code !== 0) {
      throw new Error('API Error - code: ' + json.code + ', message: ' + json.message);
    }
    
    Logger.log('✅ API response received');
    
    var latestAvailableDate = json.data.latest_available_date || '';
    var performanceData = json.data.performance || {};
    
    Logger.log('📊 Latest available date: ' + latestAvailableDate);
    
    var rows = convertPerformanceToRows(performanceData, latestAvailableDate);
    Logger.log('📋 Converted to ' + rows.length + ' rows');
    
    Logger.log('\n📝 Writing to sheet...');
    var sheetInfo = setupPerformanceSheet();  // ✅ Get object with sheet and numColumns
    var sheet = sheetInfo.sheet;              // ✅ Extract sheet from object
    var numColumns = sheetInfo.numColumns;    // ✅ Extract numColumns from object
    
    // ✅ CHANGED: Custom date range - calculate rolling days from range
    var customStartDate = new Date(startDate);
    var customEndDate = new Date(endDate);
    var customRollingDays = Math.ceil((customEndDate - customStartDate) / (1000 * 60 * 60 * 24));
    
    var rowsWritten = smartWritePerformanceRows(sheet, rows, customRollingDays);
    
    formatPerformanceColumns(sheet, rowsWritten);
    autoResizePerformanceColumns(sheet, numColumns);  // ✅ Pass numColumns parameter
    
    var duration = (Date.now() - startTime) / 1000;
    
    Logger.log('\n╔═══════════════════════════════════════════╗');
    Logger.log('✅ PROCESS COMPLETED');
    Logger.log('   Total rows: ' + rowsWritten);
    Logger.log('   Date range: ' + startDate + ' to ' + endDate);
    Logger.log('   Duration: ' + duration.toFixed(2) + ' seconds');
    Logger.log('╚═══════════════════════════════════════════╝');
    
    ui.alert(
      '✅ Success!\n\n' +
      'Total rows: ' + rowsWritten + '\n' +
      'Date range: ' + startDate + ' to ' + endDate + '\n' +
      'Duration: ' + duration.toFixed(2) + 's\n' +
      'Sheet: Shop Performance'
    );
    
  } catch (error) {
    Logger.log('❌ ERROR: ' + error.toString());
    Logger.log('Stack: ' + error.stack);
    ui.alert('❌ Error: ' + error.toString());
  }
}

/************ HÀM TẠO MENU TRONG GOOGLE SHEET ************/
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('📊 TikTok Shop Analytics')
    .addItem('📈 Fetch Shop Performance (Last 30 days)', 'mainFetchShopPerformance')
    .addItem('📅 Fetch Custom Date Range', 'fetchShopPerformanceCustom')
    .addSeparator()
    .addItem('🔄 Sync Updated Data', 'syncIncrementalPerformance')
    .addSeparator()
    .addItem('⏰ Enable Auto Sync', 'setupDailySync')
    .addItem('⏹️ Disable Auto Sync', 'removeDailySync')
    .addItem('👁️ View Auto Sync', 'viewAutoSyncTriggers')
    .addSeparator()
    .addItem('🔑 View Access Token', 'viewCurrentAccessToken')
    .addSeparator()
    .addItem('⚙️ View Logs', 'showLogs')
    .addItem('🔍 Debug: View Properties', 'debugViewAllProperties')  // ✅ NEW
    .addToUi();
}

function showLogs() {
  var ui = SpreadsheetApp.getUi();
  ui.alert('📋 Logs', 'Check: Extensions → Apps Script → Execution log', ui.ButtonSet.OK);
}

/************ 🆕 LOCK MECHANISM ************/
function acquireLock() {
  var lock = LockService.getScriptLock();
  try {
    if (lock.tryLock(10000)) {
      return lock;
    } else {
      return null;
    }
  } catch (e) {
    Logger.log('❌ Error acquiring lock: ' + e.toString());
    return null;
  }
}

/************ 🔍 DEBUG: View all stored properties ************/
function debugViewAllProperties() {
  var props = PropertiesService.getScriptProperties();
  var keys = props.getKeys();
  
  Logger.log('📊 ALL STORED PROPERTIES:');
  Logger.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
  
  if (keys.length === 0) {
    Logger.log('  (No properties stored)');
  } else {
    keys.sort();
    keys.forEach(function(key) {
      var value = props.getProperty(key);
      
      // Mask sensitive data
      if (key.indexOf('token') !== -1 || key.indexOf('Token') !== -1) {
        value = value.substring(0, 12) + '...' + value.substring(value.length - 8);
      }
      
      Logger.log('  ' + key + ' = ' + value);
    });
  }
  
  Logger.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
  Logger.log('Total keys: ' + keys.length);
}

/************ USAGE EXAMPLE ************/
function exampleUsage() {
  var sheet = setupPerformanceSheet();
  
  // ... fetch and write data ...
  
  // ✅ Chỉ resize 32 cột đầu
  autoResizePerformanceColumns(sheet);
  
  // Hoặc dùng version dynamic:
  // autoResizePerformanceColumnsDynamic(sheet);
  
  Logger.log('📊 Data columns: 1-32 (API data)');
  Logger.log('🧮 Formula columns: 33+ (your calculations)');
  Logger.log('✅ Formula columns are safe and will not be affected!');
}
