/********************************************************************
 * SHOPEE API - GET ESCROW DETAIL
 * 
 * Flow:
 * 1. User chọn date range (popup UI)
 * 2. Fetch order_list để lấy danh sách order_sn (chunking 15 days)
 * 3. Fetch escrow_detail cho từng order_sn
 * 4. Write detailed data to sheet "get_escrow_detail"
 ********************************************************************/

/************ CONSTANTS ************/
const PARTNER_ID   = 2014257;
const PARTNER_KEY  = 'shpk686d615367736e734e796251724969594763674d6c56735a6f4c6f69764f';
const SHOP_ID      = 862437930;
const BASE_URL     = 'https://partner.shopeemobile.com';
const PROPERTY_PREFIX = 'SHOPEE_ESCROW_';
const SHEET_NAME = 'get_escrow_detail'; // ✅ Default sheet name (nếu user không chọn)
const DEFAULT_SHEET_NAME = 'get_escrow_detail'; // ✅ NEW: Backup default name

/************ 🆕 TIMEOUT PROTECTION CONSTANTS ************/
const MAX_ROWS_PER_RUN = 10000;           // Stop nếu vượt quá số rows này
const MAX_EXECUTION_TIME = 5 * 60 * 1000; // 5 phút (để buffer)
const BATCH_SIZE = 100;                    // Số orders xử lý mỗi batch
const SAVE_PROGRESS_EVERY = 50;            // Save progress sau mỗi N orders
const API_RETRY_ATTEMPTS = 3;              // Số lần retry khi gặp lỗi API
const API_RETRY_INITIAL_DELAY = 3000;      // Delay ban đầu (ms) khi retry
const CHUNK_DELAY = 1000;                  // Delay giữa các chunks (ms)
const AUTO_RESUME_DELAY_SECONDS = 15;       // Delay trước khi auto-resume (giây)
const QUOTA_RESUME_DELAY_SECONDS = 60;      // Delay khi gặp lỗi Quota (giây) - chờ lâu hơn
const AUTO_RESUME_TRIGGER_NAME = 'autoResumeEscrowFetch'; // Tên trigger

/************ 🆕 HELPER: Get Escrow Headers ************/
/************ 🆕 HELPER: Get Escrow Headers (PnL Focused - 116 fields) ************/
function getEscrowHeaders() {
  return [
    // 1. Order & Item Identity
    'order_sn',
    'create_time', 'update_time', 'order_status',
    'item_id', 'item_name', 'item_sku',
    'is_main_item',
    'quantity_purchased',
    'activity_type', 'activity_id',
    
    // 2. Revenue (Gross Details)
    'original_price', 'original_price_pri',
    'selling_price', 'discounted_price', // Item level
    'order_original_price', // Order level
    'buyer_total_amount',
    'buyer_payment_method',
    
    // 3. Discounts & Vouchers (Deductions)
    'seller_discount', 'order_seller_discount',
    'voucher_from_seller', 'seller_voucher_code',
    'voucher_from_shopee',
    'discount_from_voucher_seller',
    'discount_from_voucher_shopee',
    'credit_card_promotion',
    
    // 4. Shipping & Logistics (Expenses/Rebates)
    'buyer_paid_shipping_fee',
    'actual_shipping_fee',
    'estimated_shipping_fee',
    'final_shipping_fee',
    'shopee_shipping_rebate',
    
    // 5. Fees (Marketplace Expenses)
    'commission_fee',
    'service_fee',
    'seller_transaction_fee',
    'ams_commission_fee', 'order_ams_commission_fee',
    'credit_card_transaction_fee',
    'payment_promotion',
    
    // 6. Taxes
    'tax_registration_code',
    
    // 7. Returns & Adjustments
    'seller_return_refund',
    'final_return_to_seller_shipping_fee',
    'drc_adjustable_refund',
    
    // 9. Net Settlement (Final PnL)
    'escrow_amount',
    'escrow_amount_after_adjustment',
    'cost_of_goods_sold', 'original_cost_of_goods_sold'
  ];
}

/************ HELPER: Convert Unix timestamp to VN datetime ************/
function unixToVNTimeEscrow(unixTimestamp) {
  if (!unixTimestamp || unixTimestamp === '' || unixTimestamp === 0) {
    return '';
  }
  
  try {
    return new Date(unixTimestamp * 1000);
  } catch (e) {
    return '';
  }
}

/************ HELPER: Split date range into smaller chunks (10 days) ************/
function splitEscrowDateRangeIntoChunks(fromTimestamp, toTimestamp) {
  // REDUCED to 10 days (User requested)
  var CHUNK_SIZE = 10 * 24 * 60 * 60; 
  var chunks = [];
  var currentFrom = fromTimestamp;
  
  while (currentFrom < toTimestamp) {
    var currentTo = Math.min(currentFrom + CHUNK_SIZE, toTimestamp);
    chunks.push({ time_from: currentFrom, time_to: currentTo });
    currentFrom = currentTo;
  }
  
  return chunks;
}

/************ 🆕 HELPER: Get or create sheet ************/
function getOrCreateSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    Logger.log('📄 Sheet "' + sheetName + '" not found. Creating new sheet...');
    sheet = ss.insertSheet(sheetName);
    Logger.log('✅ Created new sheet: ' + sheetName);
  } else {
    Logger.log('✅ Found existing sheet: ' + sheetName);
  }
  
  return sheet;
}

/************ 🆕 HELPER: Progress tracking - IMPROVED ************/
function saveProgress(processedCount, totalOrders, sheetName, timeFrom, timeTo, isAutoSync, chunks, currentChunkIndex, grandTotalProcessed) {
  var props = PropertiesService.getScriptProperties();
  var progressData = {
    processedCount: processedCount,
    total: totalOrders,
    sheetName: sheetName,
    timeFrom: timeFrom,
    timeTo: timeTo,
    isAutoSync: isAutoSync,
    chunks: chunks,
    currentChunkIndex: currentChunkIndex,
    grandTotalProcessed: grandTotalProcessed || 0, // NEW: Persist global count
    timestamp: Date.now()
  };
  
  props.setProperty(PROPERTY_PREFIX + 'progress', JSON.stringify(progressData));
  Logger.log('💾 Progress saved: Chunk ' + (currentChunkIndex + 1) + ', Offset ' + processedCount + ' for sheet: ' + sheetName);
}

function getProgress() {
  var props = PropertiesService.getScriptProperties();
  var progress = props.getProperty(PROPERTY_PREFIX + 'progress');
  return progress ? JSON.parse(progress) : null;
}

function clearProgress() {
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty(PROPERTY_PREFIX + 'progress');
  Logger.log('🗑️ Progress cleared');
}

function clearProgress() {
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty(PROPERTY_PREFIX + 'progress');
  Logger.log('🗑️ Progress cleared');
}

/************ 🆕 HELPER: Config Sheet Functions ************/
function getOrInitConfigSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Config');
  
  var expectedHeaders = ['Sheet Name', 'Start Date', 'End Date', 'Selected Metrics', 'Status', 'Last Updated', 'Last Sync', 'Last Message'];
  
  if (!sheet) {
    sheet = ss.insertSheet('Config');
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    sheet.getRange(1, 1, 1, expectedHeaders.length).setFontWeight('bold').setBackground('#f3f3f3');
    sheet.setFrozenRows(1);
    
    // Set some widths
    sheet.setColumnWidth(1, 150); // Sheet Name
    sheet.setColumnWidth(4, 250); // Metrics (JSON)
    sheet.setColumnWidth(8, 300); // Last Message
  } else {
    // Auto-Heal: Check and fix headers
    checkAndFixHeaders(sheet, expectedHeaders);
  }
  
  return sheet;
}

/**
 * Ensures headers match the expected format. If row 1 is empty or mismatched, fixes it.
 */
function checkAndFixHeaders(sheet, expectedHeaders) {
  var actualHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn() || expectedHeaders.length).getValues()[0];
  var needsFix = false;
  
  if (actualHeaders.length < expectedHeaders.length) {
    needsFix = true;
  } else {
    for (var i = 0; i < expectedHeaders.length; i++) {
        // Compare loosely to handle minor casing/spacing differences
        if (!actualHeaders[i] || actualHeaders[i].toString().trim().toLowerCase() !== expectedHeaders[i].toLowerCase()) {
            needsFix = true;
            break;
        }
    }
  }
  
  if (needsFix) {
    Logger.log('🛠️ Auto-Healing headers for sheet: ' + sheet.getName());
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    sheet.getRange(1, 1, 1, expectedHeaders.length).setFontWeight('bold').setBackground('#f3f3f3');
  }
}

// 🆕 NEW: Simplified Config Data Model
function getSheetConfig(sheetName) {
  var sheet = getOrInitConfigSheet();
  var data = sheet.getDataRange().getValues();
  
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === sheetName) {
      return {
        sheetName: data[i][0],
        startDate: data[i][1],
        endDate: data[i][2],
        selectedMetrics: data[i][3] ? JSON.parse(data[i][3]) : null,
        status: data[i][4] || 'Active',
        lastUpdated: data[i][5],
        lastSync: data[i][6],
        lastMessage: data[i][7]
      };
    }
  }
  return null;
}

function setSheetConfig(sheetName, configObj) {
  var sheet = getOrInitConfigSheet();
  var data = sheet.getDataRange().getValues();
  var rowIndex = -1;
  
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === sheetName) {
      rowIndex = i + 1;
      break;
    }
  }
  
  var rowData = [
    sheetName,
    configObj.startDate || '',
    configObj.endDate || '',
    configObj.selectedMetrics ? JSON.stringify(configObj.selectedMetrics) : '',
    configObj.status || 'Active',
    new Date(), // lastUpdated set to current time
    configObj.lastSync || '',
    configObj.lastMessage || ''
  ];
  
  if (rowIndex > 0) {
    sheet.getRange(rowIndex, 1, 1, 8).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
  }
}

/**
 * 🆕 Update specifically the Status and Last Message columns in Config
 * Status is col 5, Last Message is col 8
 */
function updateHealthCheck(sheetName, message) {
  try {
    var sheet = getOrInitConfigSheet();
    var data = sheet.getDataRange().getValues();
    var rowIndex = -1;
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === sheetName) {
        rowIndex = i + 1;
        break;
      }
    }
    
    if (rowIndex > 0) {
      // Update Status (Col 5) and Last Message (Col 8)
      // and also Last Updated (Col 6)
      var now = new Date();
      // Phase 12: Smarter Status Update
      var newStatus = 'Error';
      if (message.indexOf('Success') !== -1) newStatus = 'Active';
      else if (message.indexOf('Running') !== -1) newStatus = 'Active';
      else if (message.indexOf('Locked') !== -1) newStatus = 'Active'; // Keep Active for Locks
      else if (message.indexOf('Warning') !== -1) newStatus = 'Active'; // Keep Active for Warnings

      sheet.getRange(rowIndex, 5).setValue(newStatus);
      sheet.getRange(rowIndex, 6).setValue(now);
      sheet.getRange(rowIndex, 8).setValue(message);
    } else {
      // If sheet not in config, add it with default values
      setSheetConfig(sheetName, {
        status: 'Active',
        lastMessage: message
      });
    }
  } catch (e) {
    Logger.log('⚠️ Failed to update health check for ' + sheetName + ': ' + e.toString());
  }
}

// 🆕 NEW: Get date range from Config Sheet
function getConfigDateRange(sheetName) {
  var configSheet = getOrInitConfigSheet();
  var data = configSheet.getDataRange().getValues();
  
  // Skip header row
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === sheetName) {
      var startDateStr = data[i][1];
      var endDateStr = data[i][2];
      
      if (startDateStr && endDateStr) {
        // ✅ FIX: Ensure local time parsing
        var sDateStr = String(startDateStr).replace(/-/g, "/");
        var eDateStr = String(endDateStr).replace(/-/g, "/");
        return {
          startDate: startDateStr,
          endDate: endDateStr,
          timeFrom: Math.floor(new Date(sDateStr).getTime() / 1000),
          timeTo: Math.floor(new Date(eDateStr).getTime() / 1000)
        };
      }
    }
  }
  return null;
}

// 🆕 NEW: Save complete sheet config with dates and metrics (Backward compatibility shim)
function setSheetConfigLegacy(sheetName, startDate, endDate, metrics) {
  setSheetConfig(sheetName, {
    startDate: startDate,
    endDate: endDate,
    selectedMetrics: metrics
  });
}


// 🆕 NEW: Get target sheet name (first Active sheet)
function getTargetSheetName() {
  var configSheet = getOrInitConfigSheet();
  var data = configSheet.getDataRange().getValues();
  
  for (var i = 1; i < data.length; i++) {
    if (data[i][4] === 'Active') { // Status column
      return data[i][0]; // Sheet name
    }
  }
  return 'get_escrow_detail'; // Default fallback
}

/************ 🆕 HELPER: Save Last Sync Time to Config ************/
function saveEscrowLastSyncTime(sheetName, timestamp) {
  try {
    var sheet = getOrInitConfigSheet();
    var data = sheet.getDataRange().getValues();
    var rowIndex = -1;
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === sheetName) {
        rowIndex = i + 1;
        break;
      }
    }
    
    if (rowIndex > 0) {
      sheet.getRange(rowIndex, 7).setValue(timestamp); // Col 7 is Last Sync
      Logger.log('   ✅ Updated Last Sync for ' + sheetName + ': ' + timestamp);
    }
  } catch (e) {
    Logger.log('⚠️ Failed to save last sync: ' + e.toString());
  }
}

function getEscrowLastSyncTime(sheetName) {
  var config = getSheetConfig(sheetName);
  return config ? config.lastSync : null;
}
function createAutoResumeTrigger(customDelaySeconds) {
  var delaySeconds = customDelaySeconds || AUTO_RESUME_DELAY_SECONDS;
  try {
    // Remove existing auto-resume triggers first
    removeAutoResumeTrigger();
    
    // Create new trigger to run after the specified delay
    var trigger = ScriptApp.newTrigger(AUTO_RESUME_TRIGGER_NAME)
      .timeBased()
      .after(delaySeconds * 1000)
      .create();
    
    Logger.log('⏰ Auto-resume trigger created: Will resume in ' + delaySeconds + ' second(s)');
    Logger.log('   Trigger ID: ' + trigger.getUniqueId());
    
    return trigger;
  } catch (error) {
    Logger.log('⚠️ Failed to create auto-resume trigger: ' + error.toString());
    return null;
  }
}

/************ 🆕 HELPER: Remove auto-resume trigger ************/
function removeAutoResumeTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  var removedCount = 0;
  
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === AUTO_RESUME_TRIGGER_NAME) {
      ScriptApp.deleteTrigger(trigger);
      removedCount++;
    }
  });
  
  if (removedCount > 0) {
    Logger.log('🗑️ Removed ' + removedCount + ' auto-resume trigger(s)');
  }
  
  return removedCount;
}

/************ 🆕 AUTO-RESUME FUNCTION (called by trigger) ************/
function autoResumeEscrowFetch() {
  Logger.log('\n╔═══════════════════════════════════════════════╗');
  Logger.log('🔄 AUTO-RESUME TRIGGERED');
  Logger.log('╚═══════════════════════════════════════════════╝\n');
  
  // Remove this trigger after execution
  removeAutoResumeTrigger();
  
  // Resume the fetch
  fetchEscrowDetails();
}

function checkExecutionTime(startTime) {
  var elapsed = Date.now() - startTime;
  var remaining = MAX_EXECUTION_TIME - elapsed;
  return {
    elapsed: elapsed,
    remaining: remaining,
    shouldStop: remaining < 30000 // Stop if < 30 seconds left
  };
}

/**
 * Detects if an error is a Google Quota/Rate limit error
 */
function isQuotaError(error) {
  var msg = error.toString().toLowerCase();
  return (
    msg.indexOf('invoked too many times') > -1 ||
    msg.indexOf('limit exceeded') > -1 ||
    msg.indexOf('quota') > -1 ||
    msg.indexOf('urlfetch') > -1 ||
    msg.indexOf('rate limit') > -1
  );
}

/************ TOKEN CACHE: Read once, refresh only on auth error ************/
var _cachedAccessToken = null;

function getCachedAccessToken() {
  if (!_cachedAccessToken) {
    _cachedAccessToken = getLatestAccessTokenEscrow();
  }
  return _cachedAccessToken;
}

function invalidateTokenCache() {
  Logger.log('🔄 Token cache invalidated. Will re-read from sheet on next call.');
  _cachedAccessToken = null;
}

function isAuthError(errorMsg) {
  var msg = (typeof errorMsg === 'string' ? errorMsg : errorMsg.toString()).toLowerCase();
  return (
    msg.indexOf('error_auth') > -1 ||
    msg.indexOf('invalid token') > -1 ||
    msg.indexOf('token expired') > -1 ||
    msg.indexOf('unauthorized') > -1 ||
    msg.indexOf('permission') > -1 ||
    msg.indexOf('invalid_acceess_token') > -1 // Handle Shopee API typo
  );
}

/************ HELPER: Get latest access_token from RefreshAccessToken(Link) sheet ************/
function getLatestAccessTokenEscrow() {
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
    
    var latestRow = null;
    var latestTimestamp = null;
    
    for (var i = 1; i < values.length; i++) {
      var timestampCell = values[i][0];
      
      if (!timestampCell) continue;
      
      var timestamp;
      if (timestampCell instanceof Date) {
        timestamp = timestampCell;
      } else if (typeof timestampCell === 'string') {
        timestamp = new Date(timestampCell);
      } else {
        continue;
      }
      
      if (isNaN(timestamp.getTime())) continue;
      
      if (!latestTimestamp || timestamp > latestTimestamp) {
        latestTimestamp = timestamp;
        latestRow = i;
      }
    }
    
    if (latestRow === null) {
      throw new Error('NO_VALID_DATA: No valid timestamp found in column A of sheet "' + sheetName + '". Please check data format (expected: mm/dd/yyyy hh:mm:ss).');
    }
    
    var accessToken = values[latestRow][4];
    
    if (!accessToken || accessToken === '') {
      throw new Error('EMPTY_TOKEN: Access token is empty in the latest row (timestamp: ' + latestTimestamp + '). Please refresh the token.');
    }
    
    Logger.log('✅ Using access_token from: ' + latestTimestamp);
    
    return String(accessToken).trim();
    
  } catch (error) {
    if (error.message.startsWith('SHEET_NOT_FOUND') || 
        error.message.startsWith('NO_DATA') || 
        error.message.startsWith('NO_VALID_DATA') || 
        error.message.startsWith('EMPTY_TOKEN')) {
      throw error;
    }
    
    throw new Error('TOKEN_FETCH_ERROR: Failed to get access token from sheet "RefreshAccessToken(Link)". Error: ' + error.toString() + '\n\nPlease check:\n1. Sheet exists\n2. IMPORTRANGE is working\n3. Data format is correct');
  }
}


/************ HELPER: Find and update/insert orders in sheet ************/
function updateEscrowOrderInSheet(sheet, orderSn, newRows) {
  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  
  var rowsToDelete = [];
  
  // ✅ Find all existing rows with this order_sn
  for (var i = 1; i < values.length; i++) {
    if (values[i][0] === orderSn) {
      rowsToDelete.push(i + 1); // Row numbers (1-indexed)
    }
  }
  
  if (rowsToDelete.length > 0) {
    // ✅ FIXED: Delete from bottom to top để tránh shift index
    for (var j = rowsToDelete.length - 1; j >= 0; j--) {
      sheet.deleteRow(rowsToDelete[j]);
    }
    
    // ✅ FIXED: Append to end thay vì insert ở vị trí cũ (tránh duplicate)
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
    
    Logger.log('   ✏️ Updated Order ' + orderSn + ': Deleted ' + rowsToDelete.length + ' old rows, added ' + newRows.length + ' new rows');
    return newRows.length;
    
  } else {
    // ✅ Order chưa tồn tại, thêm mới
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
    
    Logger.log('   ➕ Added new Order ' + orderSn + ': ' + newRows.length + ' rows');
    return newRows.length;
  }
}

/************ 🆕 HELPER: Retry với exponential backoff ************/
function apiCallWithRetry(apiFunction, maxRetries, initialDelay) {
  maxRetries = maxRetries || 3;
  initialDelay = initialDelay || 2000;
  
  for (var attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      return apiFunction();
    } catch (error) {
      var errorMsg = error.toString();
      
      // LAYER 1: Quota errors are FATAL - do NOT retry, throw immediately
      if (isQuotaError(error)) {
        Logger.log('🚫 QUOTA EXCEEDED detected. Stopping immediately (no retry).');
        throw error;
      }
      
      // Auth error: invalidate token cache and retry once
      if (isAuthError(errorMsg)) {
        Logger.log('🔑 Auth error detected. Refreshing token and retrying...');
        invalidateTokenCache();
        if (attempt < maxRetries) {
          Utilities.sleep(1000);
          continue; // Retry with fresh token
        } else {
          Logger.log('❌ Auth error persists after token refresh.');
          throw error;
        }
      }
      
      // Retryable errors: rate limit or address unavailable
      if (errorMsg.indexOf('Address unavailable') > -1 || 
          errorMsg.indexOf('rate') > -1) {
        
        if (attempt < maxRetries) {
          var delay = initialDelay * Math.pow(2, attempt - 1);
          Logger.log('⚠️ API rate limited (attempt ' + attempt + '/' + maxRetries + '). Waiting ' + (delay/1000) + 's...');
          Utilities.sleep(delay);
        } else {
          Logger.log('❌ Max retries reached for API call');
          throw error;
        }
      } else {
        // Other errors, throw immediately
        throw error;
      }
    }
  }
}

/************ API: GET ORDER LIST (for getting order_sn list) ************/
/************ API: GET ORDER LIST (for getting order_sn list) ************/
function getEscrowOrderList(timeFrom, timeTo, cursor, timeoutCallback, timeField, allOrders) {
  const PATH = '/api/v2/order/get_order_list';
  timeField = timeField || 'create_time';
  
  if (!allOrders) {
    allOrders = [];
  }

  // Support for timeout stopping
  if (timeoutCallback && typeof timeoutCallback === 'function') {
    if (timeoutCallback()) {
      Logger.log('   ⏰ Stopping listing early due to imminent timeout.');
      return allOrders;
    }
  }

  const timestamp = Math.floor(Date.now() / 1000);
  const accessToken = getCachedAccessToken();
  const signBase = PARTNER_ID + PATH + timestamp + accessToken + SHOP_ID;
  const signatureBytes = Utilities.computeHmacSha256Signature(signBase, PARTNER_KEY);
  const sign = signatureBytes
    .map(b => ('0' + ((b < 0 ? b + 256 : b).toString(16))).slice(-2))
    .join('');
  
  const params = {
    partner_id: PARTNER_ID,
    timestamp: timestamp,
    access_token: accessToken,
    shop_id: SHOP_ID,
    sign: sign,
    time_range_field: timeField,
    time_from: timeFrom,
    time_to: timeTo,
    page_size: 100
  };
    
  if (cursor) params.cursor = cursor;

  const query = Object.keys(params)
    .map(k => encodeURIComponent(k) + '=' + encodeURIComponent(params[k]))
    .join('&');

  const url = BASE_URL + PATH + '?' + query;
  
  const data = apiCallWithRetry(function() {
    const response = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
    const responseData = JSON.parse(response.getContentText());
    
    if (responseData.error) {
      throw new Error('Shopee API Error: ' + responseData.error + ' - ' + responseData.message);
    }
    return responseData.response;
  });

  if (data.order_list && data.order_list.length > 0) {
    allOrders = allOrders.concat(data.order_list);
    Logger.log('   📦 Collected ' + data.order_list.length + ' orders (total: ' + allOrders.length + ')');
  }

  if (data.more && data.next_cursor) {
    Utilities.sleep(500);
    return getEscrowOrderList(timeFrom, timeTo, data.next_cursor, timeoutCallback, timeField, allOrders);
  }

  return allOrders;
}

/************ HELPER: Build Request Object for fetchAll ************/
function buildEscrowDetailRequest(orderSn) {
  const PATH = '/api/v2/payment/get_escrow_detail';
  const timestamp = Math.floor(Date.now() / 1000);
  const accessToken = getCachedAccessToken();
  const signBase = PARTNER_ID + PATH + timestamp + accessToken + SHOP_ID;
  const signatureBytes = Utilities.computeHmacSha256Signature(signBase, PARTNER_KEY);
  const sign = signatureBytes
    .map(b => ('0' + ((b < 0 ? b + 256 : b).toString(16))).slice(-2))
    .join('');
  
  const params = {
    partner_id: PARTNER_ID,
    timestamp: timestamp,
    access_token: accessToken,
    shop_id: SHOP_ID,
    sign: sign,
    order_sn: orderSn
  };

  const query = Object.keys(params)
    .map(k => encodeURIComponent(k) + '=' + encodeURIComponent(params[k]))
    .join('&');

  return {
    url: BASE_URL + PATH + '?' + query,
    method: 'get',
    muteHttpExceptions: true
  };
}

/************ API: GET ORDER DETAIL BATCH (Step 2 of Triple-API) ************/
function getBatchOrderDetails(orderSnList) {
  if (!orderSnList || orderSnList.length === 0) return {};
  
  const request = buildBatchOrderDetailRequest(orderSnList);
  const data = apiCallWithRetry(function() {
    const response = UrlFetchApp.fetch(request.url, { method: request.method, muteHttpExceptions: true });
    const responseData = JSON.parse(response.getContentText());
    
    if (responseData.error) {
      throw new Error('Shopee API Error: ' + responseData.error + ' - ' + responseData.message);
    }
    return responseData.response;
  });

  var result = {};
  if (data.order_list) {
    data.order_list.forEach(function(order) {
      result[order.order_sn] = order;
    });
  }
  return result;
}

/************ HELPER: Build Request Object for Batch Order Details ************/
function buildBatchOrderDetailRequest(orderSnList) {
  const PATH = '/api/v2/order/get_order_detail';
  const timestamp = Math.floor(Date.now() / 1000);
  const accessToken = getCachedAccessToken();
  const signBase = PARTNER_ID + PATH + timestamp + accessToken + SHOP_ID;
  const signatureBytes = Utilities.computeHmacSha256Signature(signBase, PARTNER_KEY);
  const sign = signatureBytes
    .map(b => ('0' + ((b < 0 ? b + 256 : b).toString(16))).slice(-2))
    .join('');
    
  const params = {
    partner_id: PARTNER_ID,
    timestamp: timestamp,
    access_token: accessToken,
    shop_id: SHOP_ID,
    sign: sign,
    order_sn_list: orderSnList.join(','),
    response_optional_fields: 'order_status,create_time,update_time'
  };

  const query = Object.keys(params)
    .map(k => encodeURIComponent(k) + '=' + encodeURIComponent(params[k]))
    .join('&');

  return {
    url: BASE_URL + PATH + '?' + query,
    method: 'get',
    muteHttpExceptions: true
  };
}


/************ API: GET ESCROW DETAIL ************/
function getEscrowDetail(orderSn) {
  const PATH = '/api/v2/payment/get_escrow_detail';

  if (!orderSn || orderSn === '') {
    throw new Error('Order SN is required');
  }

  const timestamp = Math.floor(Date.now() / 1000);
  const accessToken = getLatestAccessTokenEscrow();
  const signBase = PARTNER_ID + PATH + timestamp + accessToken + SHOP_ID;
  const signatureBytes = Utilities.computeHmacSha256Signature(signBase, PARTNER_KEY);
  const sign = signatureBytes
    .map(b => {
      const v = (b < 0) ? b + 256 : b;
      return ('0' + v.toString(16)).slice(-2);
    })
    .join('');

  const params = {
    partner_id: PARTNER_ID,
    timestamp: timestamp,
    access_token: accessToken,
    shop_id: SHOP_ID,
    sign: sign,
    order_sn: orderSn
  };

  const query = Object.keys(params)
    .map(k => encodeURIComponent(k) + '=' + encodeURIComponent(params[k]))
    .join('&');

  const url = BASE_URL + PATH + '?' + query;
  const options = { method: 'get', muteHttpExceptions: true };
  const response = UrlFetchApp.fetch(url, options);
  const data = JSON.parse(response.getContentText());

  if (data.error) {
    Logger.log('❌ get_escrow_detail Error: ' + data.error + ' - ' + data.message);
    throw new Error('API Error: ' + data.message);
  }

  if (!data.response) {
    Logger.log('⚠️ No response data');
    return null;
  }

  return data.response;
}


/************ 🔧 IMPROVED: GET ESCROW DETAIL WITH GRACEFUL RETRY ************/
function getEscrowDetailWithRetry(orderSn, currentIndex, totalOrders, failedOrders) {
  var MAX_RETRIES = 3;
  var RETRY_DELAY = 2000;
  
  for (var attempt = 1; attempt <= MAX_RETRIES; attempt++) {
    try {
      Logger.log('📦 Order ' + currentIndex + '/' + totalOrders + ': ' + orderSn + '... (Attempt ' + attempt + '/' + MAX_RETRIES + ')');
      
      var result = getEscrowDetail(orderSn);
      
      if (result) {
        Logger.log('   ✅ Order ' + currentIndex + ' done\n');
        return { success: true, data: result };
      } else {
        throw new Error('Empty response');
      }
      
    } catch (error) {
      Logger.log('   ❌ Attempt ' + attempt + ' failed: ' + error.toString());
      
      if (attempt < MAX_RETRIES) {
        var delay = RETRY_DELAY * attempt;
        Logger.log('   🔄 Retrying in ' + (delay/1000) + ' seconds...\n');
        Utilities.sleep(delay);
      } else {
        // 🆕 GRACEFUL FAILURE - không throw error, chỉ return failed status
        Logger.log('   ⚠️ All ' + MAX_RETRIES + ' attempts failed for order: ' + orderSn);
        Logger.log('   ➡️ Skipping and continuing with next order...\n');
        
        failedOrders.push({
          order_sn: orderSn,
          error: error.toString(),
          attempts: MAX_RETRIES,
          timestamp: new Date().toISOString()
        });
        
        return { success: false, error: error.toString(), order_sn: orderSn };
      }
    }
  }
  
  return { success: false, error: 'Max retries exceeded', order_sn: orderSn };
}


/************ WRITE: Escrow details to sheet ************/
function writeEscrowDetailsToSheet(allEscrowDetails, isIncrementalMode) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var targetSheetName = getTargetSheetName(); // ✅ NEW: Get saved sheet name
  var sheet = ss.getSheetByName(targetSheetName);

  // Filter headers based on selected metrics
  var allHeaders = getEscrowHeaders();
  var selectedMetrics = getSelectedEscrowMetrics();
  
  // Ensure we usually keep valid headers. 
  // If selectedMetrics is empty (shouldn't happen with sidebar validation), fallback to all.
  var headers = (selectedMetrics && selectedMetrics.length > 0) ? selectedMetrics : allHeaders;

  if (isIncrementalMode) {
    if (!sheet) {
      Logger.log('⚠️ Sheet not found. Cannot perform incremental sync.');
      throw new Error('Sheet "' + targetSheetName + '" does not exist. Please run full fetch first.');
    }
    
    var totalUpdated = 0;
    
    allEscrowDetails.forEach(function(escrow) {
      var rows = convertEscrowToRows(escrow, headers);
      var updated = updateEscrowOrderInSheet(sheet, escrow.order_sn, rows);
      totalUpdated += updated;
    });
    
    Logger.log('✅ Incremental mode: Updated ' + totalUpdated + ' rows');
    
    SpreadsheetApp.flush();

    sortEscrowSheet(sheet, true);
    
    return totalUpdated;
  }

  if (!sheet) {
    sheet = ss.insertSheet(targetSheetName);
    Logger.log('✅ Created new sheet: ' + targetSheetName);
  } else {
    var numColumns = headers.length;
    var maxRow = sheet.getMaxRows();

    // 🆕 Ensure enough columns
    var currentMaxCols = sheet.getMaxColumns();
    if (currentMaxCols < numColumns) {
      sheet.insertColumnsAfter(currentMaxCols, numColumns - currentMaxCols);
    }
    
    if (sheet.getLastRow() > 0) {
      sheet.getRange(1, 1, maxRow, numColumns).clearContent().clearFormat();
      Logger.log('🗑️ Cleared fetch columns (1-' + numColumns + ') in: ' + SHEET_NAME);
    }
  }

  var rows = [headers];

  allEscrowDetails.forEach(function(escrow) {
    var escrowRows = convertEscrowToRows(escrow);
    rows = rows.concat(escrowRows);
  });

  if (rows.length > 1) {
    sheet.getRange(1, 1, rows.length, headers.length).setValues(rows);
    Logger.log('✅ Wrote ' + (rows.length - 1) + ' detail rows to sheet');
  } else {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    Logger.log('⚠️ No escrow details to write');
  }


  sortEscrowSheet(sheet, false);
  
  return rows.length - 1;
}

/************ 🆕 WRITE: Append escrow details to existing sheet (for resume) ************/
function appendEscrowDetailsToSheet(allEscrowDetails) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var targetSheetName = getTargetSheetName(); // ✅ NEW: Get saved sheet name
  var sheet = ss.getSheetByName(targetSheetName);
  
  if (!sheet) {
    Logger.log('⚠️ Sheet not found. Creating new sheet and writing from scratch.');
    return writeEscrowDetailsToSheet(allEscrowDetails, false);
  }
  
  Logger.log('📝 Appending ' + allEscrowDetails.length + ' orders to existing sheet');
  
  var rows = []; // ✅ FIX: Initialize rows array

  // 🆕 Check if sheet is empty, if so add headers
  var headers = getEscrowHeaders();
  var selectedMetrics = getSelectedEscrowMetrics();
  var finalHeaders = (selectedMetrics && selectedMetrics.length > 0) ? selectedMetrics : headers;

  if (sheet.getLastRow() < 1) {
    rows.push(finalHeaders);
  }
  
  allEscrowDetails.forEach(function(escrow) {
    var escrowRows = convertEscrowToRows(escrow, finalHeaders);
    rows = rows.concat(escrowRows);
  });
  
  if (rows.length > 0) {
    var lastRow = sheet.getLastRow();
    
    // Append new rows after last row
    sheet.getRange(lastRow + 1, 1, rows.length, rows[0].length).setValues(rows);
    
    Logger.log('✅ Appended ' + rows.length + ' detail rows (starting at row ' + (lastRow + 1) + ')');
  } else {
    Logger.log('⚠️ No rows to append');
  }
  
  SpreadsheetApp.flush();
  
  Logger.log('✅ Append complete - total rows now: ' + sheet.getLastRow());
  
  return rows.length;
}

/************ HELPER: Convert single escrow response to rows ************/
function convertEscrowToRows(escrow, selectedHeaders, orderDetailsMap) {
  var rows = [];
  
  // Default to all headers if not provided
  if (!selectedHeaders) {
    selectedHeaders = getEscrowHeaders();
  }
  
  var orderSn = escrow.order_sn || '';
  var orderIncome = escrow.order_income || {};
  var items = orderIncome.items || [];
  
  // 🆕 Extra data from orderDetailsMap (Step 2 of Triple-API)
  var orderMeta = (orderDetailsMap && orderDetailsMap[orderSn]) ? orderDetailsMap[orderSn] : {};
  var createTimeStr = orderMeta.create_time ? unixToVNTimeEscrow(orderMeta.create_time) : '';
  var updateTimeStr = orderMeta.update_time ? unixToVNTimeEscrow(orderMeta.update_time) : '';
  var orderStatus = orderMeta.order_status || '';

  
  // Extract order-level vouchers
  var sellerVoucherOrder = orderIncome.voucher_from_seller || '';
  var shopeeVoucherOrder = orderIncome.voucher_from_shopee || '';
  
  // 🆕 NEW FIELDS extraction
  var escrowAmount = orderIncome.escrow_amount || '';
  var originalCostOfGoodsSold = orderIncome.original_cost_of_goods_sold || '';
  var originalShopeeDiscount = orderIncome.original_shopee_discount || '';
  var sellerReturnRefund = (orderIncome.drc_adjustable_refund && orderIncome.drc_adjustable_refund !== 0) 
                           ? orderIncome.drc_adjustable_refund 
                           : (orderIncome.seller_return_refund || '');
                           
  var sellerCoinCashBack = orderIncome.seller_coin_cash_back || '';
  var buyerPaidShippingFee = orderIncome.buyer_paid_shipping_fee || '';
  var actualShippingFee = orderIncome.actual_shipping_fee || '';
  var shopeeShippingRebate = orderIncome.shopee_shipping_rebate || '';
  var finalReturnToSellerShippingFee = orderIncome.final_return_to_seller_shipping_fee || '';
  var sellerTransactionFee = orderIncome.seller_transaction_fee || '';
  var serviceFee = orderIncome.service_fee || '';
  var commissionFee = orderIncome.commission_fee || '';
  var orderAmsCommissionFee = orderIncome.order_ams_commission_fee || '';
  var tradeInBonusBySeller = orderIncome.trade_in_bonus_by_seller || '';

  // Helper to build row based on selected headers
  function buildRow(item) {
      // Map item-level values
      var itemMap = {};
      if (item) {
          itemMap['item_id'] = item.item_id || '';
          itemMap['item_name'] = item.item_name || '';
          itemMap['item_sku'] = item.item_sku || '';
          itemMap['item_id'] = item.item_id || '';
          itemMap['item_name'] = item.item_name || '';
          itemMap['item_sku'] = item.item_sku || '';
          itemMap['original_price'] = item.original_price || '';
          itemMap['quantity_purchased'] = item.quantity_purchased || '';
          itemMap['seller_discount'] = item.seller_discount || '';
          itemMap['selling_price'] = item.selling_price || '';
          itemMap['selling_price'] = item.selling_price || '';
          itemMap['discount_from_voucher_seller'] = item.discount_from_voucher_seller || '';
          itemMap['discount_from_voucher_shopee'] = item.discount_from_voucher_shopee || '';
          itemMap['discounted_price'] = item.discounted_price || '';
          itemMap['is_main_item'] = item.is_main_item || '';
          itemMap['activity_type'] = item.activity_type || '';
          itemMap['activity_id'] = item.activity_id || '';
          itemMap['ams_commission_fee'] = item.ams_commission_fee || '';
      }
      
      // Helper to safe stringify
      function safeStringify(obj) {
        if (!obj) return '';
        try { return JSON.stringify(obj); } catch(e) { return ''; }
      }

      // Combine with order-level values (Flat Map of 116 fields)
      var fullMap = {
        // 1. Order & Item Identity
        'order_sn': orderSn,
        'create_time': createTimeStr,
        'update_time': updateTimeStr,
        'order_status': orderStatus,
        'item_id': itemMap['item_id'],
        'item_name': itemMap['item_name'],
        'item_sku': itemMap['item_sku'],
        'is_main_item': itemMap['is_main_item'],
        'quantity_purchased': itemMap['quantity_purchased'],
        'activity_type': itemMap['activity_type'],
        'activity_id': itemMap['activity_id'],
        
        // 2. Revenue
        'original_price': itemMap['original_price'],
        'original_price_pri': itemMap['original_price'], // Fallback if not separate
        'selling_price': itemMap['selling_price'],
        'discounted_price': itemMap['discounted_price'],
        'order_original_price': orderIncome.original_price || '', // Note: sometimes shared name
        'buyer_total_amount': orderIncome.buyer_total_amount || '',
        'buyer_payment_method': orderIncome.buyer_payment_method || '',
        
        // 3. Discounts
        'seller_discount': itemMap['seller_discount'],
        'order_seller_discount': orderIncome.seller_discount || '',
        'voucher_from_seller': sellerVoucherOrder,
        'seller_voucher_code': orderIncome.seller_voucher_code || '',
        'voucher_from_shopee': shopeeVoucherOrder,
        'discount_from_voucher_seller': itemMap['discount_from_voucher_seller'],
        'discount_from_voucher_shopee': itemMap['discount_from_voucher_shopee'],
        'credit_card_promotion': orderIncome.credit_card_promotion || '',
        
        // 4. Shipping
        'buyer_paid_shipping_fee': orderIncome.buyer_paid_shipping_fee || '',
        'actual_shipping_fee': orderIncome.actual_shipping_fee || '',
        'estimated_shipping_fee': orderIncome.estimated_shipping_fee || '',
        'final_shipping_fee': orderIncome.final_shipping_fee || '',
        'shopee_shipping_rebate': orderIncome.shopee_shipping_rebate || '',
        
        // 5. Fees
        'commission_fee': orderIncome.commission_fee || '',
        'service_fee': orderIncome.service_fee || '',
        'seller_transaction_fee': orderIncome.seller_transaction_fee || '',
        'ams_commission_fee': itemMap['ams_commission_fee'],
        'order_ams_commission_fee': orderIncome.order_ams_commission_fee || '',
        'credit_card_transaction_fee': orderIncome.credit_card_transaction_fee || '',
        'payment_promotion': orderIncome.payment_promotion || '',
        
        // 6. Taxes
        'tax_registration_code': orderIncome.tax_registration_code || '',
        
        // 7. Returns & Adjustments
        'seller_return_refund': sellerReturnRefund,
        'final_return_to_seller_shipping_fee': finalReturnToSellerShippingFee,
        'drc_adjustable_refund': orderIncome.drc_adjustable_refund || '',
        
        // 9. Net Settlement
        'escrow_amount': escrowAmount,
        'escrow_amount_after_adjustment': orderIncome.escrow_amount_after_adjustment || '',
        'cost_of_goods_sold': orderIncome.cost_of_goods_sold || '',
        'original_cost_of_goods_sold': originalCostOfGoodsSold
      };
      
      // Map to array based on selectedHeaders order
      return selectedHeaders.map(function(header) {
          return fullMap[header] !== undefined ? fullMap[header] : '';
      });
  }

  if (items.length === 0) {
    rows.push(buildRow(null));
  } else {
    items.forEach(function(item) {
      rows.push(buildRow(item));
    });
  }
  
  return rows;
}

/************ 🆕 HELPER: Write batch of escrow details (for incremental progress) ************/
function writeBatchToSheet(batchData, sheetName, isFirstBatch) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  
  if (!sheet || isFirstBatch) {
    // Sẽ được handle bởi writeEscrowDetailsToSheet
    return writeEscrowDetailsToSheet(batchData, false);
  }
  
  // Append batch to existing sheet
  var rows = [];
  
  // 🆕 Check if sheet is empty, if so add headers
  var headers = getEscrowHeaders();
  var selectedMetrics = getSelectedEscrowMetrics();
  var finalHeaders = (selectedMetrics && selectedMetrics.length > 0) ? selectedMetrics : headers;

  if (sheet.getLastRow() < 1) {
    rows.push(finalHeaders);
  }

  batchData.forEach(function(escrow) {
    var escrowRows = convertEscrowToRows(escrow, finalHeaders);
    rows = rows.concat(escrowRows);
  });
  
  if (rows.length > 0) {
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow + 1, 1, rows.length, rows[0].length).setValues(rows);
    Logger.log('   ✅ Batch written: ' + rows.length + ' rows appended');
  }
  
  return rows.length;
}




/************ HELPER: Sort sheet ************/
function sortEscrowSheet(sheet, isIncrementalMode) {
  var lastRow = sheet.getLastRow();
  
  if (lastRow <= 1) {
    Logger.log('ℹ️  Sheet has no data to sort (only header)');
    return;
  }
  
  var rowCount = lastRow - 1;
  
  if (rowCount > 3000 && !isIncrementalMode) {
    Logger.log('⚠️ Dataset is large (' + rowCount + ' rows). Skipping auto-sort to avoid timeout.');
    return;
  }
  
  try {
    SpreadsheetApp.flush();
    
    Logger.log('ℹ️  Sorting ' + rowCount + ' rows...');
    
    var dataRange = sheet.getRange(2, 1, rowCount, sheet.getLastColumn());
    
    dataRange.sort([{column: 1, ascending: true}]); // ✅ OLD → NEW (ascending)
    
    SpreadsheetApp.flush();
    
    Logger.log('✅ Sheet sorted by order_sn (ascending: old → new)');
    
  } catch (e) {
    Logger.log('⚠️ Sort failed: ' + e.toString());
  }
}


/************ MAIN: Fetch escrow details ************/
function fetchEscrowDetails(customTimeFrom, customTimeTo, targetSheetName, isAutoSync) {
  var lock = LockService.getScriptLock();
  var syncStartTime = new Date();
  
  // 1. RECOVER STATE (for Auto-Resume)
  var previousProgress = getProgress();
  var startChunkIndex = 0;
  var startOffsetInChunk = 0;
  var savedChunks = null;
  var isResuming = false;

  if (previousProgress && previousProgress.sheetName) {
    // CRITICAL: Only resume if NO arguments were passed (Headless/Trigger mode)
    // If user calls this with arguments, it's a manual action from sidebar, start fresh.
    if (!targetSheetName && !customTimeFrom) { 
      isResuming = true;
      targetSheetName = previousProgress.sheetName;
      customTimeFrom = previousProgress.timeFrom;
      customTimeTo = previousProgress.timeTo;
      isAutoSync = previousProgress.isAutoSync;
      startChunkIndex = previousProgress.currentChunkIndex || 0;
      startOffsetInChunk = previousProgress.processedCount || 0;
      savedChunks = previousProgress.chunks || null;
      Logger.log('🔄 STATE RECOVERED: Resuming session at Chunk ' + (startChunkIndex + 1) + ', Offset ' + startOffsetInChunk);
    }
  }

  var sheetName = targetSheetName || getTargetSheetName();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    Logger.log('📁 Created new sheet: ' + sheetName);
  }

  try {
    if (!lock.tryLock(15000)) {
      var msg = '⚠️ Another instance is running';
      Logger.log(msg);
      updateHealthCheck(sheetName, 'Warning: Script Locked'); // Changed to Warning
      return;
    }
  } catch (e) {
    Logger.log('❌ Lock error: ' + e);
    return;
  }

  try {
    Logger.log('╔═══════════════════════════════════════╗');
    Logger.log('🛒 SHOPEE - TRIPLE-API SYNC ENGINE');
    Logger.log('╚═══════════════════════════════════════╝\n');

    var timeFrom, timeTo;
    var timeField = isAutoSync ? 'update_time' : 'create_time';
    var SAFETY_BUFFER_SECONDS = 300; 

    if (customTimeFrom && customTimeTo) {
      timeFrom = customTimeFrom;
      timeTo = customTimeTo;
    } else {
      var config = getSheetConfig(sheetName);
      if (isAutoSync && config && config.lastSync) {
        timeFrom = config.lastSync - SAFETY_BUFFER_SECONDS;
        timeTo = Math.floor(Date.now() / 1000);
      } else if (config) {
        var sDateStr = String(config.startDate).replace(/-/g, "/");
        var eDateStr = String(config.endDate).replace(/-/g, "/");
        timeFrom = Math.floor(new Date(sDateStr).getTime() / 1000);
        timeTo = Math.floor(new Date(eDateStr).getTime() / 1000);
      } else {
        timeTo = Math.floor(Date.now() / 1000);
        timeFrom = timeTo - (15 * 24 * 60 * 60);
      }
    }

    Logger.log('📊 Mode: ' + (isAutoSync ? 'AUTO (Incremental/Update-time)' : 'MANUAL (Restart/Create-time)'));
    var formatStr = "dd/MM/yyyy HH:mm:ss";
    var rangeLog = Utilities.formatDate(new Date(timeFrom * 1000), "GMT+7", formatStr) + ' to ' + Utilities.formatDate(new Date(timeTo * 1000), "GMT+7", formatStr);
    Logger.log('📅 Range: ' + rangeLog);

    // ORCHESTRATION: Get all chunks
    var chunks = savedChunks || splitEscrowDateRangeIntoChunks(timeFrom, timeTo);
    Logger.log('📅 Total chunks (10-day batches): ' + chunks.length);
    
    // NEW: Initialize with recovered total or 0
    var totalProcessedCount = (isResuming && previousProgress && previousProgress.grandTotalProcessed) 
                              ? previousProgress.grandTotalProcessed 
                              : 0;
    if (isResuming) Logger.log('📊 Recovered processed count: ' + totalProcessedCount);

    // STEP 0: PREPARE SHEET (Run only at VERY START of a fresh manual sync)
    if (startChunkIndex === 0 && startOffsetInChunk === 0 && !isResuming) {
      if (!isAutoSync) {
        Logger.log('   ♻️ RESTART MODE: Clearing sheet (Fresh Start)...');
        sheet.clearContents();
      }
    }
    // Always ensure headers exist before we start any API work
    checkAndFixHeaders(sheet, getEscrowHeaders());

    // MAIN CHUNK LOOP
    for (var c = startChunkIndex; c < chunks.length; c++) {
      var chunk = chunks[c];
      var chunkStartIndex = (c === startChunkIndex) ? startOffsetInChunk : 0;
      
      Logger.log('\n📦 PROCESSING CHUNK ' + (c + 1) + '/' + chunks.length + ' (' + new Date(chunk.time_from * 1000).toLocaleDateString() + ' - ' + new Date(chunk.time_to * 1000).toLocaleDateString() + ')');

      // STEP 1: GET CHUNK ORDER LIST
      var orderSnList = [];
      Logger.log('   📋 STEP 1: Listing orders in chunk...');
      
      // LAYER 2: Wrap Step 1 in try/catch for quota protection
      var chunkOrders;
      try {
        chunkOrders = getEscrowOrderList(chunk.time_from, chunk.time_to, null, function() {
          if (checkExecutionTime(syncStartTime).shouldStop) return true;
          return false;
        }, timeField);
      } catch (step1Error) {
        if (isQuotaError(step1Error)) {
          Logger.log('   🚫 QUOTA HIT during Step 1 (Listing). Saving progress and waiting...');
          saveProgress(0, 0, sheetName, timeFrom, timeTo, isAutoSync, chunks, c, totalProcessedCount);
          createAutoResumeTrigger(QUOTA_RESUME_DELAY_SECONDS);
          updateHealthCheck(sheetName, 'Quota Paused at Chunk ' + (c + 1));
          return;
        }
        throw step1Error; // Re-throw non-quota errors
      }
      
      orderSnList = chunkOrders.map(function(o) { return o.order_sn; });
      Logger.log('   ✅ Found ' + orderSnList.length + ' orders in this chunk');

      // Timeout check after Step 1
      if (checkExecutionTime(syncStartTime).shouldStop) {
        Logger.log('   ⏰ TIMEOUT: Saving progress after listing chunk ' + (c + 1));
        saveProgress(0, 0, sheetName, timeFrom, timeTo, isAutoSync, chunks, c, totalProcessedCount); 
        createAutoResumeTrigger();
        updateHealthCheck(sheetName, 'Paused (After Listing) at Chunk ' + (c + 1));
        return;
      }

      if (orderSnList.length === 0) {
        continue;
      }

      // STEP 2: GET ORDER DETAILS (Metadata) - Parallel version WITH RETRY
      Logger.log('   📋 STEP 2: Fetching status/time metadata (Parallel)...');
      var orderDetailsMap = {};
      var metadataRequests = [];
      for (var i = 0; i < orderSnList.length; i += 50) {
        var batch = orderSnList.slice(i, i + 50);
        metadataRequests.push(buildBatchOrderDetailRequest(batch));
      }
      
      for (var m = 0; m < metadataRequests.length; m += 3) {
        if (checkExecutionTime(syncStartTime).shouldStop) {
          Logger.log('   ⏰ TIMEOUT: Saving progress during Step 2 (Metadata)');
          saveProgress(0, orderSnList.length, sheetName, timeFrom, timeTo, isAutoSync, chunks, c, totalProcessedCount);
          createAutoResumeTrigger();
          updateHealthCheck(sheetName, 'Paused (Metadata) at Chunk ' + (c + 1));
          return;
        }

        var mBatch = metadataRequests.slice(m, m + 3);
        var fetchSuccess = false;
        var attempts = 0;
        var mResponses;

        while (attempts < 3 && !fetchSuccess) {
          try {
            mResponses = UrlFetchApp.fetchAll(mBatch);
            fetchSuccess = true;
          } catch (e) {
            attempts++;
            Logger.log('      ⚠️ Metadata fetch error (Attempt ' + attempts + '/3): ' + e.toString());
            
            if (isQuotaError(e)) {
              attempts = 99; // Fatal: stop retrying
            } else if (attempts < 3) {
              Utilities.sleep(1000 * attempts); 
            }
          }
        }

        if (!fetchSuccess) {
          Logger.log('   ❌ FATAL: Metadata fetch failed (Quota/Network). Saving progress and stopping.');
          saveProgress(0, orderSnList.length, sheetName, timeFrom, timeTo, isAutoSync, chunks, c, totalProcessedCount);
          createAutoResumeTrigger(QUOTA_RESUME_DELAY_SECONDS);
          updateHealthCheck(sheetName, 'Meta Error (Stopped)');
          return;
        }

        if (mResponses) {
          mResponses.forEach(function(response) {
            if (response.getResponseCode() === 200) {
              var resObj = JSON.parse(response.getContentText());
              if (resObj.response && resObj.response.order_list) {
                resObj.response.order_list.forEach(function(o) {
                  orderDetailsMap[o.order_sn] = o;
                });
              }
            }
          });
        }
        if (m + 3 < metadataRequests.length) Utilities.sleep(500);
      }
      Logger.log('   ✅ Metadata collected for ' + Object.keys(orderDetailsMap).length + '/' + orderSnList.length + ' orders');

      // VERIFICATION & REPAIR LOGIC (Phase 10)
      var missingSNs = orderSnList.filter(function(sn) { return !orderDetailsMap[sn]; });
      
      if (missingSNs.length > 0) {
        Logger.log('   ⚠️ DETECTED ' + missingSNs.length + ' orders missing metadata! Attempting STRICT REPAIR...');
        
        repairMetadata(missingSNs, orderDetailsMap);
        
        // Re-check after repair
        missingSNs = orderSnList.filter(function(sn) { return !orderDetailsMap[sn]; });
        
        if (missingSNs.length > 0) {
           Logger.log('   ❌ FATAL: Repair failed. Still missing metadata for ' + missingSNs.length + ' orders.');
           Logger.log('   ❌ Failed SNs (Copy this to check): ' + missingSNs.join(', '));
           
           saveProgress(0, orderSnList.length, sheetName, timeFrom, timeTo, isAutoSync, chunks, c, totalProcessedCount); 
           createAutoResumeTrigger(QUOTA_RESUME_DELAY_SECONDS); 
           updateHealthCheck(sheetName, 'Fatal: Missing Metadata (Stopped)');
           return; // FAIL-STOP
        } else {
           Logger.log('   ✅ REPAIR SUCCESSFUL! All ' + orderSnList.length + ' orders validated.');
        }
      }

      // Fail-Stop check for Step 2 result (already covered by loop stop above, but keeping as safety)
      if (orderSnList.length > 0 && Object.keys(orderDetailsMap).length === 0) {
        Logger.log('   ❌ FATAL: No metadata collected. Saving progress and stopping.');
        saveProgress(0, orderSnList.length, sheetName, timeFrom, timeTo, isAutoSync, chunks, c, totalProcessedCount);
        createAutoResumeTrigger(QUOTA_RESUME_DELAY_SECONDS);
        updateHealthCheck(sheetName, 'Fatal Meta Error');
        return;
      }

      // STEP 3: CLEANUP FOR AUTO-SYNC (if applicable)
      if (isAutoSync) {
        Logger.log('   🚀 INCREMENTAL: Removing existing rows for this chunk...');
        var existingIds = sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), 1).getValues().flat();
        var rowsToDelete = [];
        for (var r = existingIds.length - 1; r >= 1; r--) {
          if (orderDetailsMap[existingIds[r]]) rowsToDelete.push(r + 1);
        }
        if (rowsToDelete.length > 0) {
          // Sort reverse to delete correctly
          rowsToDelete.sort(function(a,b){return b-a;}).forEach(function(row) { 
            sheet.deleteRow(row); 
          });
          Logger.log('   🧹 Cleaned ' + rowsToDelete.length + ' rows.');
        }
      }

      // STEP 4: FETCH ESCROW & WRITE (Parallel version)
      Logger.log('   📋 STEP 3: High-Speed Parallel Fetching Escrow...');
      var headers = getEscrowHeaders();
      var selectedMetrics = getSelectedEscrowMetrics();
      var finalHeaders = (selectedMetrics && selectedMetrics.length > 0) ? selectedMetrics : headers;
      
      var chunkProcessedCount = chunkStartIndex;
      var PARALLEL_SIZE = 10; // High-speed with Fail-Stop protection

      for (var j = chunkStartIndex; j < orderSnList.length; j += PARALLEL_SIZE) {
        if (checkExecutionTime(syncStartTime).shouldStop) {
          Logger.log('   ⏰ TIMEOUT: Saving progress at index ' + j);
          saveProgress(j, orderSnList.length, sheetName, timeFrom, timeTo, isAutoSync, chunks, c, totalProcessedCount);
          createAutoResumeTrigger();
          updateHealthCheck(sheetName, 'Paused (Escrow) at Chunk ' + (c + 1) + ', Index ' + j);
          return;
        }

        var currentBatchSns = orderSnList.slice(j, Math.min(j + PARALLEL_SIZE, orderSnList.length));
        var requests = currentBatchSns.map(function(sn) { return buildEscrowDetailRequest(sn); });
        
        var parallelData = [];
        var fetchSuccess = false;
        var attempts = 0;
        var responses;

        while (attempts < 3 && !fetchSuccess) {
          try {
            responses = UrlFetchApp.fetchAll(requests);
            fetchSuccess = true;
          } catch (e) {
            attempts++;
            Logger.log('      ⚠️ Parallel fetch error batch ' + j + ' (Attempt ' + attempts + '/3): ' + e.toString());
            
            // If it's a Quota error, don't keep hammering, just fail-stop immediately
            if (isQuotaError(e)) {
              attempts = 99; // Force exit loop
            } else if (attempts < 3) {
              Utilities.sleep(1000 * attempts); 
            }
          }
        }

        if (!fetchSuccess) {
          Logger.log('   ❌ FATAL: Fetch failed (Quota/Limit). Saving progress and stopping to avoid skipping data.');
          saveProgress(j, orderSnList.length, sheetName, timeFrom, timeTo, isAutoSync, chunks, c, totalProcessedCount);
          createAutoResumeTrigger(QUOTA_RESUME_DELAY_SECONDS);
          updateHealthCheck(sheetName, 'Quota Exceeded (Paused at ' + j + ')');
          return;
        }

        if (responses) {
          var authErrorDetected = false;
          responses.forEach(function(response, idx) {
            var responseCode = response.getResponseCode();
            if (responseCode === 200) {
              var resObj = JSON.parse(response.getContentText());
              if (resObj.error && isAuthError(resObj.error)) {
                authErrorDetected = true;
              } else if (resObj.response) {
                var escrowRows = convertEscrowToRows(resObj.response, finalHeaders, orderDetailsMap);
                parallelData = parallelData.concat(escrowRows);
              } else {
                // Phase 11: Zero-Fill for missing escrow data
                var sn = currentBatchSns[idx];
                var zeroRows = createZeroFillRows(sn, finalHeaders, orderDetailsMap);
                parallelData = parallelData.concat(zeroRows);
              }
            } else {
              Logger.log('      ⚠️ API returned ' + responseCode + ' for order ' + currentBatchSns[idx]);
            }
          });
          
          if (authErrorDetected) {
            Logger.log('🔑 Auth error in batch response. Refreshing token for next batch...');
            invalidateTokenCache();
          }
        }

        if (parallelData.length > 0) {
          var lastRow = sheet.getLastRow();
          sheet.getRange(lastRow + 1, 1, parallelData.length, parallelData[0].length).setValues(parallelData);
        }
        
        Utilities.sleep(300); // Fast throttling (Fail-Stop protects against quota)
        chunkProcessedCount += currentBatchSns.length;
        if (j % 50 === 0) {
          Logger.log('      📈 Chunk Progress: ' + chunkProcessedCount + '/' + orderSnList.length);
        }
      }
      
      totalProcessedCount += orderSnList.length;
      Logger.log('   ✅ Chunk ' + (c + 1) + ' complete. Total orders so far: ' + totalProcessedCount);
      
      // Update Health Check after each chunk
      updateHealthCheck(sheetName, 'Running: Chunk ' + (c + 1) + '/' + chunks.length + ' done');
    } // END OF CHUNK LOOP

    Logger.log('\n✅ All chunks complete: ' + totalProcessedCount + ' orders.');

    // Final sorting and cleanup
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      var sortCol = finalHeaders.indexOf('create_time') + 1;
      if (sortCol > 0) {
        Logger.log('📊 Sorting data by create_time (ASC: Col ' + sortCol + ')...');
        sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).sort({column: sortCol, ascending: true});
      } else {
        Logger.log('   ⚠️ Cannot sort: create_time not found in metrics.');
      }
    }

    clearProgress();
    removeAutoResumeTrigger();
    updateHealthCheck(sheetName, 'Success: ' + totalProcessedCount + ' orders');
    saveEscrowLastSyncTime(sheetName, timeTo);
    var duration = ((Date.now() - syncStartTime.getTime()) / 1000).toFixed(2);
    Logger.log('\n╔═══════════════════════════════════════╗');
    Logger.log('✅ SYNC COMPLETED');
    Logger.log('   Sheet: ' + sheetName);
    Logger.log('   Orders: ' + totalProcessedCount + ' (Total)');
    Logger.log('   Duration: ' + duration + 's');
    Logger.log('╚═══════════════════════════════════════╝');

    // Enhanced completion alert
    var alertTitle = '✅ Sync Complete!';
    var alertMessage = 
      'Sheet: ' + sheetName + '\n' +
      'Total Processed: ' + totalProcessedCount + ' orders\n' +
      'Duration: ' + duration + 's\n\n' +
      'Check the "Config" sheet for status updates.';
    
    try {
      SpreadsheetApp.getUi().alert(alertTitle, alertMessage, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      Logger.log('ℹ️ Headless mode: Skipping UI alert');
    }

  } catch (error) {
    Logger.log('\n❌ FATAL ERROR: ' + error.toString());
    Logger.log('Stack: ' + error.stack);
    
    // LAYER 3: Safety net - if quota error reaches here, save progress and schedule resume
    if (isQuotaError(error)) {
      Logger.log('🚫 QUOTA ERROR caught by safety net. Saving progress and scheduling resume...');
      try {
        // Try to save whatever progress we have
        var currentChunk = startChunkIndex || 0;
        saveProgress(0, 0, sheetName, timeFrom, timeTo, isAutoSync, chunks || savedChunks, currentChunk, totalProcessedCount);
        createAutoResumeTrigger(QUOTA_RESUME_DELAY_SECONDS);
        updateHealthCheck(sheetName, 'Quota Error (Will Resume)');
      } catch (saveError) {
        Logger.log('❌ Could not save progress: ' + saveError.toString());
      }
    }
    
    // Only show alert if running interactively
    try {
      SpreadsheetApp.getUi().alert('❌ Error', error.toString(), SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      Logger.log('❌ Headless Error: ' + error.toString());
    }

  } finally {
    if (lock) {
      lock.releaseLock();
    }
  }
}

/************ 🆕 RESUME: Continue from last progress ************/
function resumeEscrowFetch() {
  var ui = SpreadsheetApp.getUi();
  var progress = getProgress();
  
  if (!progress) {
    ui.alert(
      'ℹ️ No Progress Found',
      'No previous incomplete fetch found.\n\n' +
      'Please use "📥 Fetch Escrow Details" to start a new fetch.',
      ui.ButtonSet.OK
    );
    return;
  }
  
  var chunkInfo = (progress.chunks && progress.chunks.length > 0) 
      ? ((progress.currentChunkIndex || 0) + 1) + '/' + progress.chunks.length 
      : 'Unknown';
      
  var response = ui.alert(
    '📂 Resume Previous Fetch?',
    'Found incomplete fetch:\n\n' +
    'Chunk Progress: ' + chunkInfo + '\n' +
    'Offset in Chunk: ' + (progress.processedCount || 0) + '/' + (progress.total || '?') + ' orders\n' +
    'Sheet: ' + (progress.sheetName || 'Unknown') + '\n' +
    'Last run: ' + new Date(progress.timestamp).toLocaleString() + '\n\n' +
    'Continue from where it stopped?',
    ui.ButtonSet.YES_NO
  );
  
  if (response === ui.Button.YES) {
    Logger.log('🔄 Resuming previous fetch...');
    
    // ✅ NEW: Remove auto-resume trigger vì user đã manually resume
    removeAutoResumeTrigger();
    
    fetchEscrowDetails(); // Will automatically resume from progress
  } else {
    var clearResponse = ui.alert(
      '🗑️ Clear Progress?',
      'Do you want to clear the saved progress and start fresh?',
      ui.ButtonSet.YES_NO
    );
    
    if (clearResponse === ui.Button.YES) {
      clearProgress();
      ui.alert('✅ Progress cleared. You can now start a new fetch.');
    }
  }
}


/************ AUTO-SYNC & MULTI-SHEET ORCHESTRATION ************/

/**
 * Menu Item: Sync Updated Orders
 * Opens a dialog to select which sheets to sync manually.
 */
function syncIncrementalEscrowOrders() {
  var html = HtmlService.createHtmlOutputFromFile('sync_selection')
      .setWidth(400)
      .setHeight(350);
  SpreadsheetApp.getUi().showModalDialog(html, 'Sync Selection');
}

/**
 * Called from sync_selection UI
 */
function showSyncSelectionProgress(selectedSheetNames) {
  // Start the sync in "background" (as much as GAS allows)
  // We call runAutoSyncAllSheets for the selected ones
  runAutoSyncAllSheets(selectedSheetNames);
  return 'Sync triggered';
}

/**
 * Helper to get list of active sheets for UI
 */
function getActiveSheetsFromConfig() {
  var sheet = getOrInitConfigSheet();
  var data = sheet.getDataRange().getValues();
  var activeSheets = [];
  
  for (var i = 1; i < data.length; i++) {
    // Phase 12: Relaxed check - Sync unless explicitly Disabled or Inactive
    var status = data[i][4];
    if (status !== 'Disabled' && status !== 'Inactive') { 
      activeSheets.push(data[i][0]);
    }
  }
  return activeSheets;
}

/**
 * Trigger Wrapper: This is the function actually called by scheduled triggers.
 * It scans the Config sheet and syncs all 'Active' sheets.
 */
function triggerAutoSyncAll() {
  runAutoSyncAllSheets();
}

/**
 * MAIN ORCHESTRATOR for Auto-Sync (Trigger) and Manual Selection
 */
function runAutoSyncAllSheets(specificSheets) {
  var sheetNames = specificSheets;
  
  // If no specific sheets, scan Config for ALL Active sheets (Automated Trigger mode)
  if (!sheetNames || sheetNames.length === 0) {
    sheetNames = getActiveSheetsFromConfig();
  }

  if (sheetNames.length === 0) {
    Logger.log('ℹ️ No active sheets found for sync.');
    return;
  }

  Logger.log('🚀 Starting Orchestrator for ' + sheetNames.length + ' sheet(s)...');
  
  for (var i = 0; i < sheetNames.length; i++) {
    var name = sheetNames[i];
    Logger.log('\n💎 >>> SYNCING SHEET [' + (i + 1) + '/' + sheetNames.length + ']: ' + name);
    
    try {
      // isAutoSync = true for incremental update behavior
      fetchEscrowDetails(null, null, name, true);
    } catch (e) {
      Logger.log('❌ Error syncing sheet ' + name + ': ' + e.message);
      updateHealthCheck(name, 'Error: ' + e.message);
    }
    
    // Brief sleep between sheets to yield
    if (i < sheetNames.length - 1) Utilities.sleep(2000);
  }
  
  Logger.log('\n🏁 Orchestrator finished.');
}



/************ 🆕 AUTO SYNC: Setup dialog ************/
function setupEscrowAutoSync() {
  var ui = SpreadsheetApp.getUi();
  
  var typeResponse = ui.prompt(
    '⏰ Escrow - Setup Auto Sync',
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
    '⏰ Escrow - Setup Auto Sync',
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
  
  try {
    var message = createEscrowAutoSyncTrigger(type, value);
    ui.alert('✅ Success!', message, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('❌ Error', 'Failed to create trigger: ' + error.toString(), ui.ButtonSet.OK);
  }
}


/************ 🆕 AUTO SYNC: Create trigger ************/
function createEscrowAutoSyncTrigger(type, value) {
  var triggers = ScriptApp.getProjectTriggers();
  var removedCount = 0;
  
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'triggerAutoSyncAll') {
      ScriptApp.deleteTrigger(trigger);
      removedCount++;
    }
  });
  
  if (removedCount > 0) {
    Logger.log('🗑️ Removed ' + removedCount + ' old Escrow sync trigger(s)');
  }
  
  var trigger;
  var message;
  
  if (type === 'minutes') {
    trigger = ScriptApp.newTrigger('triggerAutoSyncAll')
      .timeBased()
      .everyMinutes(value)
      .create();
    message = 'Escrow syncs every ' + value + ' minute(s)\nStarts from now.';
    
  } else if (type === 'hours') {
    trigger = ScriptApp.newTrigger('triggerAutoSyncAll')
      .timeBased()
      .everyHours(value)
      .create();
    message = 'Escrow syncs every ' + value + ' hour(s)\nStarts from now.';
    
  } else if (type === 'days') {
    trigger = ScriptApp.newTrigger('triggerAutoSyncAll')
      .timeBased()
      .everyDays(value)
      .atHour(2)
      .create();
    message = 'Escrow syncs every ' + value + ' day(s)\nRuns at 2:00 AM.';
  } else {
    throw new Error('Invalid trigger type: ' + type);
  }
  
  Logger.log('✅ Escrow auto sync trigger created: ' + type + ' = ' + value);
  
  return message;
}


/************ 🆕 AUTO SYNC: Remove trigger ************/
function removeEscrowAutoSync() {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'triggerAutoSyncAll') {
      ScriptApp.deleteTrigger(trigger);
      removed++;
    }
  });
  
  Logger.log('🗑️ Removed ' + removed + ' Escrow auto sync triggers');
  
  SpreadsheetApp.getUi().alert(
    '✅ Auto Sync Disabled',
    'Removed ' + removed + ' Escrow auto sync trigger(s)',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}


/************ 🆕 CLEAR: Clear all Escrow data ************/
function clearEscrowAllData() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.alert(
    '⚠️ Confirm - Escrow',
    'This will clear:\n- Last sync time\n- All auto sync triggers\n\nContinue?',
    ui.ButtonSet.YES_NO
  );
  
  if (response === ui.Button.YES) {
    var props = PropertiesService.getScriptProperties();
    props.deleteProperty(PROPERTY_PREFIX + 'lastSyncTime');
    props.deleteProperty(PROPERTY_PREFIX + 'customFromTime');
    props.deleteProperty(PROPERTY_PREFIX + 'customToTime');
    
    removeEscrowAutoSync();
    removeAutoResumeTrigger();
    clearProgress();
    clearTargetSheetName(); // ✅ NEW: Also clear target sheet name
    
    ui.alert('✅ Cleared', 'All Escrow sync data, progress, sheet name, and triggers have been cleared.', ui.ButtonSet.OK);
  }
}


/************ 🆕 VIEW: Display current access_token ************/
function viewEscrowAccessToken() {
  var ui = SpreadsheetApp.getUi();
  
  try {
    var accessToken = getLatestAccessTokenEscrow();
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('RefreshAccessToken(Link)');
    var dataRange = sheet.getDataRange();
    var values = dataRange.getValues();
    
    var latestRow = null;
    var latestTimestamp = null;
    
    for (var i = 1; i < values.length; i++) {
      var timestampCell = values[i][0];
      if (!timestampCell) continue;
      
      var tsStr = String(timestampCell).replace(/-/g, "/");
      var timestamp = (timestampCell instanceof Date) ? timestampCell : new Date(tsStr);
      if (isNaN(timestamp.getTime())) continue;
      
      if (!latestTimestamp || timestamp > latestTimestamp) {
        latestTimestamp = timestamp;
        latestRow = i;
      }
    }
    
    var expireIn = values[latestRow][5] || 'N/A';
    var expireInVN = values[latestRow][6] || 'N/A';
    
    var maskedToken = accessToken.substring(0, 8) + '...' + accessToken.substring(accessToken.length - 8);
    
    ui.alert(
      '🔑 Current Access Token',
      'Token (masked): ' + maskedToken + '\n\n' +
      'Fetched from: ' + latestTimestamp + '\n' +
      'Expires in: ' + expireIn + ' seconds\n' +
      'Expires at: ' + expireInVN + '\n\n' +
      'Source: Sheet "RefreshAccessToken(Link)"',
      ui.ButtonSet.OK
    );
    
  } catch (error) {
    ui.alert(
      '❌ Error',
      'Failed to get access token:\n\n' + error.message,
      ui.ButtonSet.OK
    );
  }
}


/************ 🆕 VIEW: Display active auto sync triggers ************/
function viewEscrowAutoSyncTriggers() {
  var ui = SpreadsheetApp.getUi();
  
  try {
    var triggers = ScriptApp.getProjectTriggers();
    var syncTriggers = [];
    
    triggers.forEach(function(trigger) {
      if (trigger.getHandlerFunction() === 'triggerAutoSyncAll') {
        var eventType = trigger.getEventType();
        
        if (eventType === ScriptApp.EventType.CLOCK) {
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
        'ℹ️  No Auto Sync Triggers',
        'No automatic sync triggers found.\n\n' +
        'To enable auto sync:\n' +
        '1. Click "⏰ Enable Auto Sync" from menu',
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

/************ UI: Date range selection popup ************/
function showEscrowDateRangeDialog() {
  var ui = SpreadsheetApp.getUi();
  
  // ✅ STEP 1: Ask for sheet name first
  var sheetNameResponse = ui.prompt(
    '📄 Select Target Sheet',
    'Enter sheet name to fetch data into:\n\n' +
    '• If sheet exists → data will be fetched there\n' +
    '• If sheet doesn\'t exist → will be created\n\n' +
    'Default: "' + DEFAULT_SHEET_NAME + '"\n' +
    '(Press Cancel to use default)',
    ui.ButtonSet.OK_CANCEL
  );
  
  var targetSheetName = DEFAULT_SHEET_NAME; // Default
  
  if (sheetNameResponse.getSelectedButton() === ui.Button.OK) {
    var userInput = sheetNameResponse.getResponseText().trim();
    
    if (userInput && userInput !== '') {
      // Validate sheet name (không chứa ký tự đặc biệt)
      var invalidChars = /[\[\]\\\/\?\*\:]/;
      if (invalidChars.test(userInput)) {
        ui.alert(
          '❌ Invalid Sheet Name',
          'Sheet name cannot contain: [ ] \\ / ? * :\n\n' +
          'Please run again with a valid name.',
          ui.ButtonSet.OK
        );
        return;
      }
      
      targetSheetName = userInput;
      Logger.log('✅ User selected sheet: ' + targetSheetName);
    } else {
      Logger.log('ℹ️ User entered empty name, using default: ' + DEFAULT_SHEET_NAME);
    }
  } else {
    Logger.log('ℹ️ User cancelled sheet selection, using default: ' + DEFAULT_SHEET_NAME);
  }
  
  // Save target sheet name
  saveTargetSheetName(targetSheetName);
  
  // Check if sheet exists, if not confirm creation
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var existingSheet = ss.getSheetByName(targetSheetName);
  
  if (!existingSheet) {
    var createResponse = ui.alert(
      '📄 Create New Sheet?',
      'Sheet "' + targetSheetName + '" does not exist.\n\n' +
      'Create it and fetch data there?',
      ui.ButtonSet.YES_NO
    );
    
    if (createResponse !== ui.Button.YES) {
      Logger.log('ℹ️ User cancelled sheet creation');
      clearTargetSheetName();
      return;
    }
  } else {
    var overwriteResponse = ui.alert(
      '⚠️ Sheet Already Exists',
      'Sheet "' + targetSheetName + '" already exists.\n\n' +
      'Existing data will be OVERWRITTEN.\n\n' +
      'Continue?',
      ui.ButtonSet.YES_NO
    );
    
    if (overwriteResponse !== ui.Button.YES) {
      Logger.log('ℹ️ User cancelled fetch to existing sheet');
      clearTargetSheetName();
      return;
    }
  }
  
  Logger.log('✅ Target sheet confirmed: ' + targetSheetName + '\n');
  
  // ✅ STEP 2: Now ask for date range
  var response = ui.alert(
    '📅 Escrow - Select Date Range',
    'Choose a preset or select Custom:',
    ui.ButtonSet.YES_NO_CANCEL
  );
  
  if (response == ui.Button.CANCEL) {
    clearTargetSheetName(); // Clear sheet name if user cancels
    return;
  }
  
  var daysAgo;
  
  if (response == ui.Button.YES) {
    var presetResponse = ui.prompt(
      '📅 Quick Presets',
      'Enter number:\n\n' +
      '1 = Last 15 days\n' +
      '2 = Last 30 days\n' +
      '3 = Last 90 days\n' +
      '4 = Custom dates',
      ui.ButtonSet.OK_CANCEL
    );
    
    if (presetResponse.getSelectedButton() != ui.Button.OK) {
      clearTargetSheetName();
      return;
    }
    
    var choice = parseInt(presetResponse.getResponseText());
    
    if (choice == 1) {
      daysAgo = 15;
    } else if (choice == 2) {
      daysAgo = 30;
    } else if (choice == 3) {
      daysAgo = 90;
    } else if (choice == 4) {
      var fromResponse = ui.prompt(
        '📅 From Date',
        'Format: YYYY-MM-DD\nExample: 2024-01-01',
        ui.ButtonSet.OK_CANCEL
      );
      
      if (fromResponse.getSelectedButton() != ui.Button.OK) {
        clearTargetSheetName();
        return;
      }
      
      var toResponse = ui.prompt(
        '📅 To Date',
        'Format: YYYY-MM-DD\nExample: 2024-12-31',
        ui.ButtonSet.OK_CANCEL
      );
      
      if (toResponse.getSelectedButton() != ui.Button.OK) {
        clearTargetSheetName();
        return;
      }
      
      var sDateStr = fromResponse.getResponseText().replace(/-/g, "/");
      var eDateStr = toResponse.getResponseText().replace(/-/g, "/");
      var fromDate = new Date(sDateStr);
      var toDate = new Date(eDateStr);
      
      if (isNaN(fromDate.getTime()) || isNaN(toDate.getTime())) {
        ui.alert('❌ Invalid date format');
        clearTargetSheetName();
        return;
      }
      
      if (fromDate > toDate) {
        ui.alert('❌ From date must be before To date');
        clearTargetSheetName();
        return;
      }
      
      saveEscrowDateRange(fromDate, toDate);
      
      var daysDiff = Math.ceil((toDate - fromDate) / (1000 * 60 * 60 * 24));
      
      // ✅ NEW: Warning for large date ranges
      var warningMessage = '';
      var estimatedOrders = 0;
      var estimatedTime = '';
      
      if (daysDiff > 365) {
        estimatedOrders = Math.ceil(daysDiff / 30) * 100; // Rough estimate: ~100 orders/month
        estimatedTime = Math.ceil(estimatedOrders / 150) * 2; // ~150 orders per resume cycle, 2 min/cycle
        
        warningMessage = '\n⚠️ LARGE DATE RANGE WARNING:\n' +
                        '• Estimated orders: ~' + estimatedOrders + '\n' +
                        '• Estimated time: ~' + estimatedTime + ' minutes\n' +
                        '• Will need multiple auto-resumes\n' +
                        '• You can close browser, script will auto-resume\n\n';
      } else if (daysDiff > 180) {
        estimatedOrders = Math.ceil(daysDiff / 30) * 100;
        estimatedTime = Math.ceil(estimatedOrders / 150) * 2;
        
        warningMessage = '\n💡 MEDIUM DATE RANGE:\n' +
                        '• Estimated orders: ~' + estimatedOrders + '\n' +
                        '• Estimated time: ~' + estimatedTime + ' minutes\n' +
                        '• May need several auto-resumes\n\n';
      }
      
      ui.alert(
        '✅ Date Range Saved',
        'Target Sheet: "' + targetSheetName + '"\n\n' +
        'From: ' + fromDate.toDateString() + '\n' +
        'To: ' + toDate.toDateString() + '\n' +
        'Duration: ' + daysDiff + ' days\n' +
        warningMessage +
        'Click OK to start fetching...',
        ui.ButtonSet.OK
      );
      
      fetchEscrowDetails();
      return;
      
    } else {
      ui.alert('❌ Invalid choice');
      clearTargetSheetName();
      return;
    }
    
  } else if (response == ui.Button.NO) {
    daysAgo = 15;
  }
  
  var toDate = new Date();
  var fromDate = new Date();
  fromDate.setDate(toDate.getDate() - daysAgo);
  
  saveEscrowDateRange(fromDate, toDate);
  
  ui.alert(
    '✅ Date Range Saved',
    'Target Sheet: "' + targetSheetName + '"\n\n' +
    'Last ' + daysAgo + ' days\n' +
    'From: ' + fromDate.toDateString() + '\n' +
    'To: ' + toDate.toDateString() + '\n\n' +
    'Click OK to start fetching...',
    ui.ButtonSet.OK
  );
  
  fetchEscrowDetails();
}

/************ UI: Date range selection popup ************/
function showEscrowDateRangeDialog() {
  var ui = SpreadsheetApp.getUi();
  
  var response = ui.alert(
    '📅 Escrow - Select Date Range',
    'Choose a preset or select Custom:',
    ui.ButtonSet.YES_NO_CANCEL
  );
  
  if (response == ui.Button.CANCEL) return;
  
  var daysAgo;
  
  if (response == ui.Button.YES) {
    var presetResponse = ui.prompt(
      '📅 Quick Presets',
      'Enter number:\n\n' +
      '1 = Last 15 days\n' +
      '2 = Last 30 days\n' +
      '3 = Last 90 days\n' +
      '4 = Custom dates',
      ui.ButtonSet.OK_CANCEL
    );
    
    if (presetResponse.getSelectedButton() != ui.Button.OK) return;
    
    var choice = parseInt(presetResponse.getResponseText());
    
    if (choice == 1) {
      daysAgo = 15;
    } else if (choice == 2) {
      daysAgo = 30;
    } else if (choice == 3) {
      daysAgo = 90;
    } else if (choice == 4) {
      var fromResponse = ui.prompt(
        '📅 From Date',
        'Format: YYYY-MM-DD\nExample: 2024-01-01',
        ui.ButtonSet.OK_CANCEL
      );
      
      if (fromResponse.getSelectedButton() != ui.Button.OK) return;
      
      var toResponse = ui.prompt(
        '📅 To Date',
        'Format: YYYY-MM-DD\nExample: 2024-12-31',
        ui.ButtonSet.OK_CANCEL
      );
      
      if (toResponse.getSelectedButton() != ui.Button.OK) return;
      
      var sDateStr = fromResponse.getResponseText().replace(/-/g, "/");
      var eDateStr = toResponse.getResponseText().replace(/-/g, "/");
      var fromDate = new Date(sDateStr);
      var toDate = new Date(eDateStr);
      
      if (isNaN(fromDate.getTime()) || isNaN(toDate.getTime())) {
        ui.alert('❌ Invalid date format');
        return;
      }
      
      if (fromDate > toDate) {
        ui.alert('❌ From date must be before To date');
        return;
      }
      
      saveEscrowDateRange(fromDate, toDate);
      
      var daysDiff = Math.ceil((toDate - fromDate) / (1000 * 60 * 60 * 24));
      
      // ✅ NEW: Warning for large date ranges
      var warningMessage = '';
      var estimatedOrders = 0;
      var estimatedTime = '';
      
      if (daysDiff > 365) {
        estimatedOrders = Math.ceil(daysDiff / 30) * 100; // Rough estimate: ~100 orders/month
        estimatedTime = Math.ceil(estimatedOrders / 150) * 2; // ~150 orders per resume cycle, 2 min/cycle
        
        warningMessage = '\n⚠️ LARGE DATE RANGE WARNING:\n' +
                        '• Estimated orders: ~' + estimatedOrders + '\n' +
                        '• Estimated time: ~' + estimatedTime + ' minutes\n' +
                        '• Will need multiple auto-resumes\n' +
                        '• You can close browser, script will auto-resume\n\n';
      } else if (daysDiff > 180) {
        estimatedOrders = Math.ceil(daysDiff / 30) * 100;
        estimatedTime = Math.ceil(estimatedOrders / 150) * 2;
        
        warningMessage = '\n💡 MEDIUM DATE RANGE:\n' +
                        '• Estimated orders: ~' + estimatedOrders + '\n' +
                        '• Estimated time: ~' + estimatedTime + ' minutes\n' +
                        '• May need several auto-resumes\n\n';
      }
      
      ui.alert(
        '✅ Date Range Saved',
        'From: ' + fromDate.toDateString() + '\n' +
        'To: ' + toDate.toDateString() + '\n' +
        'Duration: ' + daysDiff + ' days\n' +
        warningMessage +
        'Click OK to start fetching...',
        ui.ButtonSet.OK
      );
      
      fetchEscrowDetails();
      return;
      
    } else {
      ui.alert('❌ Invalid choice');
      return;
    }
    
  } else if (response == ui.Button.NO) {
    daysAgo = 15;
  }
  
  var toDate = new Date();
  var fromDate = new Date();
  fromDate.setDate(toDate.getDate() - daysAgo);
  
  saveEscrowDateRange(fromDate, toDate);
  
  ui.alert(
    '✅ Date Range Saved',
    'Last ' + daysAgo + ' days\n' +
    'From: ' + fromDate.toDateString() + '\n' +
    'To: ' + toDate.toDateString() + '\n\n' +
    'Click OK to start fetching...',
    ui.ButtonSet.OK
  );
  
  fetchEscrowDetails();
}

/************ 🆕 HELPER: Remove duplicate rows (safety check) ************/
function removeDuplicateEscrowRows() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var targetSheetName = getTargetSheetName(); // ✅ NEW: Get saved sheet name
  var sheet = ss.getSheetByName(targetSheetName);
  
  if (!sheet || sheet.getLastRow() <= 1) {
    Logger.log('ℹ️ No data to check');
    return 0;
  }
  
  Logger.log('🔍 Checking for duplicate order_sn + item combinations...');
  
  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  var headers = values[0];
  
  // Map: "order_sn|item_id" -> first row index
  var seen = {};
  var rowsToDelete = [];
  
  for (var i = 1; i < values.length; i++) {
    var orderSn = values[i][0];
    var itemId = values[i][1];
    var key = orderSn + '|' + itemId;
    
    if (seen[key] !== undefined) {
      // Duplicate found
      rowsToDelete.push(i + 1); // Row number (1-indexed)
    } else {
      seen[key] = i;
    }
  }
  
  if (rowsToDelete.length > 0) {
    Logger.log('🗑️ Found ' + rowsToDelete.length + ' duplicate rows. Removing...');
    
    // Delete from bottom to top
    for (var j = rowsToDelete.length - 1; j >= 0; j--) {
      sheet.deleteRow(rowsToDelete[j]);
    }
    
    Logger.log('✅ Removed ' + rowsToDelete.length + ' duplicate rows');
    return rowsToDelete.length;
  } else {
    Logger.log('✅ No duplicates found');
    return 0;
  }
}

/************ 🆕 VIEW: Display current target sheet ************/
function viewTargetSheet() {
  var ui = SpreadsheetApp.getUi();
  var targetSheetName = getTargetSheetName();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(targetSheetName);
  
  var message = 'Current target sheet: "' + targetSheetName + '"\n\n';
  
  if (sheet) {
    var lastRow = sheet.getLastRow();
    message += '✅ Sheet exists\n';
    message += 'Total rows: ' + lastRow + '\n';
    if (lastRow > 1) {
      message += 'Data rows: ' + (lastRow - 1) + ' (excluding header)\n';
    }
  } else {
    message += '⚠️ Sheet does not exist yet\n';
    message += '(Will be created on next fetch)\n';
  }
  
  message += '\n💡 To change: Run "🔥 Fetch Escrow Details" and select new sheet';
  
  ui.alert('📄 Target Sheet Info', message, ui.ButtonSet.OK);
}

/************ MENU - AUTO TRIGGER ON OPEN ************/
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  
  ui.createMenu('💰 Escrow API')
    .addItem('🔥 Fetch Escrow Details', 'showEscrowSidebar') // Update to open sidebar
    .addSeparator()
    .addItem('📂 Resume Incomplete Fetch', 'resumeEscrowFetch')
    .addItem('📄 View Target Sheet', 'viewTargetSheet') // ✅ NEW
    .addSeparator()
    .addItem('🔄 Sync Updated Orders', 'syncIncrementalEscrowOrders')
    .addSeparator()
    .addItem('⏰ Enable Auto Sync', 'setupEscrowAutoSync')
    .addItem('⏹️ Disable Auto Sync', 'removeEscrowAutoSync')
    .addItem('👁️ View Auto Sync', 'viewEscrowAutoSyncTriggers')
    .addSeparator()
    .addItem('🔑 View Access Token', 'viewEscrowAccessToken')
    .addSeparator()
    .addItem('🧹 Remove Duplicates', 'removeDuplicateEscrowRows') // ✅ NEW
    .addItem('🗑️ Clear All Data', 'clearEscrowAllData')
    .addToUi();
}

/************ SIDEBAR FUNCTIONS ************/

function showEscrowSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('escrow')
      .setTitle('Shopee Escrow Details')
      .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

function getEscrowMetrics() {
  return getEscrowHeaders();
}


/************ CONFIG SHEET HELPERS (MULTI-SHEET) ************/

// REMOVED DUPLICATE CONFIG FUNCTIONS - Standardized versions now at beginning of file

function clearSheetConfig(sheetName) {
  var sheet = getOrInitConfigSheet();
  var data = sheet.getDataRange().getValues();
  
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === sheetName) {
      sheet.deleteRow(i + 1);
      Logger.log('🗑️ Cleared config for sheet: ' + sheetName);
      return;
    }
  }
}

function clearAllConfigs() {
  // Clear Config sheet
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = ss.getSheetByName('Config');
  if (configSheet) {
    ss.deleteSheet(configSheet);
    Logger.log('🗑️ Deleted entire Config sheet');
  }
  
  // Clear all Script Properties
  PropertiesService.getScriptProperties().deleteAllProperties();
  Logger.log('🗑️ Cleared all Script Properties');
}

/************ UPDATED STORAGE FUNCTIONS (CONFIG SHEET ONLY) ************/

function saveTargetSheetName(sheetName) {
  // Just store in memory, will be saved with full config
  Logger.log('💾 Target sheet: ' + sheetName);
}

function getTargetSheetName() {
  // Get from the most recent active config
  var sheet = getOrInitConfigSheet();
  var data = sheet.getDataRange().getValues();
  
  // Return the last active sheet
  for (var i = data.length - 1; i > 0; i--) {
    if (data[i][4] === 'Active') { // Status column in 8-column format
      return data[i][0];
    }
  }
  
  return DEFAULT_SHEET_NAME;
}

function saveEscrowDateRange(fromDate, toDate) {
  // Dates will be saved as part of setSheetConfig
  Logger.log('✅ Date range: ' + fromDate.toISOString() + ' to ' + toDate.toISOString());
}

function getEscrowDateRange() {
  var sheetName = getTargetSheetName();
  var config = getSheetConfig(sheetName);
  
  if (config && config.startDate && config.endDate) {
    var sDateStr = String(config.startDate).replace(/-/g, "/");
    var eDateStr = String(config.endDate).replace(/-/g, "/");
    var fromDate = new Date(sDateStr);
    var toDate = new Date(eDateStr);
    return {
      from: Math.floor(fromDate.getTime() / 1000),
      to: Math.floor(toDate.getTime() / 1000)
    };
  }
  
  // Fallback to default (last 30 days)
  var toDate = new Date();
  var fromDate = new Date(toDate.getTime() - 30 * 24 * 60 * 60 * 1000);
  return {
    from: Math.floor(fromDate.getTime() / 1000),
    to: Math.floor(toDate.getTime() / 1000)
  };
}

function getSelectedEscrowMetrics() {
  var sheetName = getTargetSheetName();
  var config = getSheetConfig(sheetName);
  
  if (config && config.selectedMetrics) {
    return config.selectedMetrics;
  }
  
  return getEscrowHeaders(); // Default to all
}

function clearTargetSheetName() {
  var sheetName = getTargetSheetName();
  if (sheetName) {
    clearSheetConfig(sheetName);
  }
}

// NEW: Update processSidebarRequest with direct parameter passing
function processSidebarRequest(config) {
  // 1. Parse dates from sidebar (✅ FIX: replace - with / to force local time parsing)
  var startDate = new Date(config.startDate.replace(/-/g, "/"));
  var endDate = new Date(config.endDate.replace(/-/g, "/"));
  endDate.setHours(23, 59, 59, 999);
  
  // 2. Convert to Unix timestamps
  var timeFrom = Math.floor(startDate.getTime() / 1000);
  var timeTo = Math.floor(endDate.getTime() / 1000);
  
  Logger.log('📅 Sidebar requested: ' + startDate.toISOString() + ' to ' + endDate.toISOString());
  
  // 3. Save to Config Sheet (for resume/tracking)
  setSheetConfig(config.sheetName, {
    startDate: config.startDate,
    endDate: config.endDate,
    selectedMetrics: config.metrics
  });
  
  // 4. Handle Auto Refresh
  if (config.autoRefresh) {
     var parts = config.autoRefresh.split('_');
     var type = parts[1] === 'hours' ? 'hours' : (parts[0] === 'daily' ? 'days' : '');
     var value = parts[0] === 'daily' ? 1 : parseInt(parts[0]);
     
     if (type) {
         createEscrowAutoSyncTrigger(type, value);
     }
  }
  
  // 🆕 5. Pass dates DIRECTLY to fetchEscrowDetails (no ScriptProperties)
  fetchEscrowDetails(timeFrom, timeTo, config.sheetName); 
  
  return 'Fetch started with date range: ' + config.startDate + ' to ' + config.endDate;
}

function checkMyQuota() {
  var urlFetchRemaining = MailApp.getRemainingDailyQuota(); // Xem hạn mức gửi mail (tham khảo)
  // Google không có hàm trực tiếp getRemaining cho UrlFetch, 
  // nhưng bạn có thể xem các giới hạn chung tại link dưới.
  Logger.log("Hạn mức gửi Email còn lại: " + urlFetchRemaining);
}

/************ HELPER: Repair Metadata for Missing Orders (Phase 10) ************/
function repairMetadata(missingSNs, orderDetailsMap) {
  var batchSize = 20; // Safe batch size
  Logger.log('   🔧 REPAIR: Starting repair for ' + missingSNs.length + ' orders...');
  
  for (var i = 0; i < missingSNs.length; i += batchSize) {
    var batch = missingSNs.slice(i, i + batchSize);
    Logger.log('      ... Repairing batch ' + (Math.floor(i/batchSize) + 1) + ' (' + batch.length + ' orders): ' + batch.join(', '));
    
    try {
      var batchData = getBatchOrderDetails(batch); // This uses apiCallWithRetry (safe)
      if (batchData) {
        Object.keys(batchData).forEach(function(sn) {
          orderDetailsMap[sn] = batchData[sn];
        });
      }
    } catch (e) {
      Logger.log('      ⚠️ Repair batch failed: ' + e.toString());
      // Continue to next batch, don't stop repair loop.
      // Final check will catch if repair failed.
    }
    
    Utilities.sleep(500); // Be gentle
  }
}

/************ HELPER: Create Zero-Fill Rows for Missing Escrow (Phase 11) ************/
function createZeroFillRows(orderSn, selectedHeaders, orderDetailsMap) {
  var orderMeta = (orderDetailsMap && orderDetailsMap[orderSn]) ? orderDetailsMap[orderSn] : {};
  var createTimeStr = orderMeta.create_time ? unixToVNTimeEscrow(orderMeta.create_time) : '';
  var updateTimeStr = orderMeta.update_time ? unixToVNTimeEscrow(orderMeta.update_time) : '';
  var orderStatus = orderMeta.order_status || 'UNKNOWN';

  var row = [];
  selectedHeaders.forEach(function(header) {
    if (header === 'order_sn') row.push(orderSn);
    else if (header === 'create_time') row.push(createTimeStr);
    else if (header === 'update_time') row.push(updateTimeStr);
    else if (header === 'order_status') row.push(orderStatus);
    else if (header === 'escrow_amount') row.push(0); // Explicit 0 for amount
    else row.push(''); // Empty for others
  });
  
  return [row];
}
