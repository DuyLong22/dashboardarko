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
const AUTO_RESUME_DELAY_MINUTES = 2;       // ✅ NEW: Delay trước khi auto-resume (phút)
const AUTO_RESUME_TRIGGER_NAME = 'autoResumeEscrowFetch'; // ✅ NEW: Tên trigger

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


/************ HELPER: Save date range to Properties ************/
function saveEscrowDateRange(fromDate, toDate) {
  var fromTimestamp = Math.floor(fromDate.getTime() / 1000);
  var toTimestamp = Math.floor(toDate.getTime() / 1000);
  
  var props = PropertiesService.getScriptProperties();
  props.setProperty(PROPERTY_PREFIX + 'customFromTime', String(fromTimestamp));
  props.setProperty(PROPERTY_PREFIX + 'customToTime', String(toTimestamp));
  
  Logger.log('✅ Date range saved: ' + fromDate + ' to ' + toDate);
}


/************ HELPER: Split date range into 15-day chunks ************/
function splitEscrowDateRangeIntoChunks(fromTimestamp, toTimestamp) {
  var FIFTEEN_DAYS = 15 * 24 * 60 * 60;
  var chunks = [];
  var currentFrom = fromTimestamp;
  
  while (currentFrom < toTimestamp) {
    var currentTo = Math.min(currentFrom + FIFTEEN_DAYS, toTimestamp);
    chunks.push({ time_from: currentFrom, time_to: currentTo });
    currentFrom = currentTo;
  }
  
  return chunks;
}


/************ HELPER: Save/Get last sync time ************/
function saveEscrowLastSyncTime() {
  var props = PropertiesService.getScriptProperties();
  var timestamp = Math.floor(Date.now() / 1000);
  props.setProperty(PROPERTY_PREFIX + 'lastSyncTime', String(timestamp));
  Logger.log('💾 Saved Escrow last sync time: ' + new Date(timestamp * 1000));
}

function getEscrowLastSyncTime() {
  var props = PropertiesService.getScriptProperties();
  var lastSync = props.getProperty(PROPERTY_PREFIX + 'lastSyncTime');
  return lastSync ? parseInt(lastSync) : null;
}

/************ 🆕 HELPER: Save/Get target sheet name ************/
function saveTargetSheetName(sheetName) {
  var props = PropertiesService.getScriptProperties();
  props.setProperty(PROPERTY_PREFIX + 'targetSheetName', sheetName);
  Logger.log('💾 Saved target sheet name: ' + sheetName);
}

function getTargetSheetName() {
  var props = PropertiesService.getScriptProperties();
  var sheetName = props.getProperty(PROPERTY_PREFIX + 'targetSheetName');
  return sheetName || DEFAULT_SHEET_NAME; // Return default nếu chưa set
}

function clearTargetSheetName() {
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty(PROPERTY_PREFIX + 'targetSheetName');
  Logger.log('🗑️ Cleared target sheet name');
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
function saveProgress(processedOrderSns, failedOrders, totalOrders, allOrderSnList) {
  var props = PropertiesService.getScriptProperties();
  var progressData = {
    processed: processedOrderSns,
    failed: failedOrders,
    total: totalOrders,
    timestamp: Date.now()
  };
  
  // 🆕 Save order list to avoid re-fetching
  if (allOrderSnList && allOrderSnList.length > 0) {
    progressData.orderSnList = allOrderSnList;
  }
  
  props.setProperty(PROPERTY_PREFIX + 'progress', JSON.stringify(progressData));
  Logger.log('💾 Progress saved: ' + processedOrderSns.length + '/' + totalOrders + ' orders (with order list)');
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

/************ 🆕 HELPER: Create auto-resume trigger ************/
function createAutoResumeTrigger() {
  try {
    // Remove existing auto-resume triggers first
    removeAutoResumeTrigger();
    
    // Create new trigger to run after AUTO_RESUME_DELAY_MINUTES
    var trigger = ScriptApp.newTrigger(AUTO_RESUME_TRIGGER_NAME)
      .timeBased()
      .after(AUTO_RESUME_DELAY_MINUTES * 60 * 1000)
      .create();
    
    Logger.log('⏰ Auto-resume trigger created: Will resume in ' + AUTO_RESUME_DELAY_MINUTES + ' minute(s)');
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
    shouldStop: remaining < 30000 // Stop nếu còn < 30 giây
  };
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
      
      // Nếu là rate limit hoặc address unavailable
      if (errorMsg.indexOf('Address unavailable') > -1 || 
          errorMsg.indexOf('rate') > -1 || 
          errorMsg.indexOf('limit') > -1) {
        
        if (attempt < maxRetries) {
          var delay = initialDelay * Math.pow(2, attempt - 1); // Exponential backoff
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
function getEscrowOrderList(timeFrom, timeTo, cursor, allOrders) {
  const PATH = '/api/v2/order/get_order_list';
  
  if (!allOrders) {
    allOrders = [];
  }

  const timestamp = Math.floor(Date.now() / 1000);
  const accessToken = getLatestAccessTokenEscrow();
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
    time_range_field: 'create_time',
    time_from: timeFrom,
    time_to: timeTo,
    page_size: 100,
    response_optional_fields: 'order_status'
  };
  
  if (cursor) params.cursor = cursor;

  const query = Object.keys(params)
    .map(k => encodeURIComponent(k) + '=' + encodeURIComponent(params[k]))
    .join('&');

  const url = BASE_URL + PATH + '?' + query;
  
  // 🆕 Use retry logic
  const data = apiCallWithRetry(function() {
    const response = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
    const responseData = JSON.parse(response.getContentText());
    
    // Check for API errors
    if (responseData.error) {
      throw new Error('Shopee API Error: ' + responseData.error + ' - ' + responseData.message);
    }
    
    return responseData;
  }, 3, 3000); // 3 retries, starting with 3 second delay


  if (data.response && data.response.order_list) {
    allOrders = allOrders.concat(data.response.order_list);
    Logger.log('   📦 Collected ' + data.response.order_list.length + ' orders (total: ' + allOrders.length + ')');
  }

  if (data.response && data.response.more && data.response.next_cursor) {
    Utilities.sleep(500); // 🆕 Tăng delay để tránh rate limit
    return getEscrowOrderList(timeFrom, timeTo, data.response.next_cursor, allOrders);
  }

  return allOrders;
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

  var headers = [
    'order_sn',
    'item_id',
    'item_name',
    'item_sku',
    'model_id',
    'model_name',
    'model_sku',
    'original_price',
    'quantity_purchased',
    'seller_discount',
    'selling_price',
    'shopee_discount',
    'seller_voucher',
    'shopee_voucher',
    'discount_from_voucher_seller',
    'discount_from_voucher_shopee',
    'discounted_price'
  ];

  if (isIncrementalMode) {
    if (!sheet) {
      Logger.log('⚠️ Sheet not found. Cannot perform incremental sync.');
      throw new Error('Sheet "' + targetSheetName + '" does not exist. Please run full fetch first.');
    }
    
    var totalUpdated = 0;
    
    allEscrowDetails.forEach(function(escrow) {
      var rows = convertEscrowToRows(escrow);
      var updated = updateEscrowOrderInSheet(sheet, escrow.order_sn, rows);
      totalUpdated += updated;
    });
    
    Logger.log('✅ Incremental mode: Updated ' + totalUpdated + ' rows');
    
    SpreadsheetApp.flush();
    formatEscrowSheet(sheet);
    sortEscrowSheet(sheet, true);
    
    return totalUpdated;
  }

  if (!sheet) {
    sheet = ss.insertSheet(targetSheetName);
    Logger.log('✅ Created new sheet: ' + targetSheetName);
  } else {
    var numColumns = headers.length;
    var maxRow = sheet.getMaxRows();
    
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

  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#4285f4')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  
  sheet.setFrozenRows(1);

  for (var i = 1; i <= Math.min(20, headers.length); i++) {
    try { sheet.autoResizeColumn(i); } catch (e) {}
  }

  Logger.log('✅ Sheet formatting complete');
  
  formatEscrowSheet(sheet);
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
  
  var rows = [];
  
  allEscrowDetails.forEach(function(escrow) {
    var escrowRows = convertEscrowToRows(escrow);
    rows = rows.concat(escrowRows);
  });
  
  if (rows.length > 0) {
    var lastRow = sheet.getLastRow();
    var headers = sheet.getRange(1, 1, 1, 17).getValues()[0]; // Get existing headers
    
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
function convertEscrowToRows(escrow) {
  var rows = [];
  
  var orderSn = escrow.order_sn || '';
  var orderIncome = escrow.order_income || {};
  var items = orderIncome.items || [];
  
  // Extract order-level vouchers
  var sellerVoucherOrder = orderIncome.voucher_from_seller || '';
  var shopeeVoucherOrder = orderIncome.voucher_from_shopee || '';
  
  if (items.length === 0) {
    // No items - create one row with order_sn only
    var row = [
      orderSn,
      '', '', '', '', '', '',  // Empty item fields
      '', '', '', '', '',      // Empty price fields
      sellerVoucherOrder,
      shopeeVoucherOrder,
      '', '', ''               // Empty discount fields
    ];
    rows.push(row);
  } else {
    // Loop through each item
    items.forEach(function(item) {
      var itemId = item.item_id || '';
      var itemName = item.item_name || '';
      var itemSku = item.item_sku || '';
      var modelId = item.model_id || '';
      var modelName = item.model_name || '';
      var modelSku = item.model_sku || '';
      var originalPrice = item.original_price || '';
      var quantityPurchased = item.quantity_purchased || '';
      var sellerDiscount = item.seller_discount || '';
      var sellingPrice = item.selling_price || '';
      var shopeeDiscount = item.shopee_discount || '';
      var discountFromVoucherSeller = item.discount_from_voucher_seller || '';
      var discountFromVoucherShopee = item.discount_from_voucher_shopee || '';
      var discountedPrice = item.discounted_price || '';
      
      var row = [
        orderSn,
        itemId,
        itemName,
        itemSku,
        modelId,
        modelName,
        modelSku,
        originalPrice,
        quantityPurchased,
        sellerDiscount,
        sellingPrice,
        shopeeDiscount,
        sellerVoucherOrder,    // Order-level seller voucher
        shopeeVoucherOrder,    // Order-level shopee voucher
        discountFromVoucherSeller,
        discountFromVoucherShopee,
        discountedPrice
      ];
      
      rows.push(row);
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
  batchData.forEach(function(escrow) {
    var escrowRows = convertEscrowToRows(escrow);
    rows = rows.concat(escrowRows);
  });
  
  if (rows.length > 0) {
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow + 1, 1, rows.length, rows[0].length).setValues(rows);
    Logger.log('   ✅ Batch written: ' + rows.length + ' rows appended');
  }
  
  return rows.length;
}

/************ HELPER: Format sheet ************/
function formatEscrowSheet(sheet) {
  var lastRow = sheet.getLastRow();
  
  if (lastRow <= 1) {
    Logger.log('ℹ️  No data to format');
    return;
  }
  
  Logger.log('✅ Sheet formatted');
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
function fetchEscrowDetails() {
  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(10000)) {
      Logger.log('⚠️ Another instance is running');
      SpreadsheetApp.getUi().alert('⚠️ Already Running', 'Another fetch is in progress', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
  } catch (e) {
    Logger.log('❌ Lock error: ' + e);
    return;
  }

  try {
    Logger.log('╔═══════════════════════════════════════╗');
    Logger.log('🛒 SHOPEE - FETCH ESCROW DETAILS');
    Logger.log('╚═══════════════════════════════════════╝\n');

    var startTime = Date.now();
    var props = PropertiesService.getScriptProperties();
    var customFromTime = props.getProperty(PROPERTY_PREFIX + 'customFromTime');
    var customToTime = props.getProperty(PROPERTY_PREFIX + 'customToTime');

    var timeFrom, timeTo;

    if (customFromTime && customToTime) {
      timeFrom = parseInt(customFromTime);
      timeTo = parseInt(customToTime);
    } else {
      var now = Math.floor(Date.now() / 1000);
      timeFrom = now - (15 * 24 * 60 * 60);
      timeTo = now;
    }

    Logger.log('📅 Date range: ' + new Date(timeFrom * 1000) + ' to ' + new Date(timeTo * 1000));

    // STEP 1: GET ORDER LIST
    Logger.log('\n📋 STEP 1: Checking for order list...\n');

    var allOrdersCollected = [];
    
    // 🆕 Check if we have saved order list from previous run
    var previousProgress = getProgress();
    if (previousProgress && previousProgress.orderSnList && previousProgress.orderSnList.length > 0) {
      Logger.log('📂 Found saved order list from previous run: ' + previousProgress.orderSnList.length + ' orders');
      Logger.log('⚡ Skipping API fetch, using cached order list\n');
      
      allOrdersCollected = previousProgress.orderSnList.map(function(sn) {
        return { order_sn: sn };
      });
      
    } else {
      Logger.log('🔍 No saved order list found, fetching from API...\n');
      
      var chunks = splitEscrowDateRangeIntoChunks(timeFrom, timeTo);
      Logger.log('🔪 Split into ' + chunks.length + ' chunk(s) of max 15 days each\n');

      for (var i = 0; i < chunks.length; i++) {
      var chunk = chunks[i];
      var chunkFromDate = new Date(chunk.time_from * 1000);
      var chunkToDate = new Date(chunk.time_to * 1000);

      Logger.log('📦 Chunk ' + (i + 1) + '/' + chunks.length + ': ' + 
                 chunkFromDate.toDateString() + ' → ' + chunkToDate.toDateString());

      var ordersInChunk = getEscrowOrderList(chunk.time_from, chunk.time_to, null, null);
      allOrdersCollected = allOrdersCollected.concat(ordersInChunk);

      Logger.log('   ✅ Chunk ' + (i + 1) + ' done: ' + ordersInChunk.length + ' orders\n');

      if (i < chunks.length - 1) {
        // 🆕 Increased delay to avoid rate limiting
        Utilities.sleep(1000); // Tăng từ 500ms lên 1000ms
      }
    } // End of for loop
    
    // 🆕 Save order list for potential resume
    if (allOrdersCollected.length > 0) {
      var orderSnList = allOrdersCollected.map(function(order) { return order.order_sn; });
      saveProgress([], [], orderSnList.length, orderSnList);
    }
  } // End of else block

    Logger.log('🎉 Total orders collected: ' + allOrdersCollected.length + '\n');

    if (allOrdersCollected.length === 0) {
      Logger.log('⚠️ No orders found in date range');
      props.deleteProperty(PROPERTY_PREFIX + 'customFromTime');
      props.deleteProperty(PROPERTY_PREFIX + 'customToTime');
      SpreadsheetApp.getUi().alert('⚠️ No Orders', 'No orders found in the selected date range.', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }

    // STEP 2: GET ESCROW DETAILS (🆕 WITH TIMEOUT PROTECTION)
    Logger.log('\n📋 STEP 2: Fetching escrow details...\n');

    var orderSnList = allOrdersCollected.map(function(order) { return order.order_sn; });
    Logger.log('🔍 Total order_sn to fetch: ' + orderSnList.length + '\n');

    // 🆕 Check for previous progress
    var previousProgress = getProgress();
    var startIndex = 0;
    var allEscrowDetails = [];
    var failedOrders = [];
    var isResuming = false; // ✅ NEW: Track if this is a resume operation
    
    if (previousProgress && previousProgress.total === orderSnList.length) {
      isResuming = true; // ✅ Set resume flag
      startIndex = previousProgress.processed.length;
      Logger.log('📂 Resuming from previous run: ' + startIndex + '/' + orderSnList.length + ' orders already processed\n');
    } else {
      clearProgress();
    }

    // 🆕 Row limit check
    if (orderSnList.length > MAX_ROWS_PER_RUN) {
      Logger.log('⚠️ WARNING: Total orders (' + orderSnList.length + ') exceeds limit (' + MAX_ROWS_PER_RUN + ')');
      Logger.log('➡️ Will process in multiple runs if needed\n');
    }

    var processedCount = startIndex;
    var batchData = [];
    var fetchStartTime = Date.now();

    for (var j = startIndex; j < orderSnList.length; j++) {
      var orderSn = orderSnList[j];
      
      // 🆕 Timeout protection check
      var timeCheck = checkExecutionTime(fetchStartTime);
      if (timeCheck.shouldStop) {
        Logger.log('\n⏰ TIMEOUT PROTECTION: Approaching execution limit');
        Logger.log('⏱️ Elapsed: ' + (timeCheck.elapsed / 1000).toFixed(1) + 's');
        Logger.log('💾 Saving progress: ' + processedCount + '/' + orderSnList.length + ' orders processed');
        Logger.log('📌 Failed orders: ' + failedOrders.length);
        
        saveProgress(orderSnList.slice(0, processedCount), failedOrders, orderSnList.length, orderSnList);
        
        // ✅ NEW: Create auto-resume trigger
        var trigger = createAutoResumeTrigger();
        
        var alertMessage = 
          'Process stopped to avoid timeout.\n\n' +
          'Progress: ' + processedCount + '/' + orderSnList.length + ' orders\n' +
          'Failed: ' + failedOrders.length + ' orders\n\n';
        
        if (trigger) {
          alertMessage += '✅ Auto-resume enabled!\n' +
                          'Will continue automatically in ' + AUTO_RESUME_DELAY_MINUTES + ' minute(s).\n\n' +
                          'You can close this window.';
        } else {
          alertMessage += '⚠️ Auto-resume failed to enable.\n' +
                          'Please manually click "📂 Resume Incomplete Fetch" to continue.';
        }
        
        SpreadsheetApp.getUi().alert(
          '⏰ Timeout Protection',
          alertMessage,
          SpreadsheetApp.getUi().ButtonSet.OK
        );
        
              // Write what we have so far - APPEND mode when resuming
      if (allEscrowDetails.length > 0) {
        // ✅ FIXED: Use isResuming flag instead of startIndex
        if (isResuming) {
          Logger.log(' Resume mode detected - appending ' + allEscrowDetails.length + ' orders to existing sheet');
          appendEscrowDetailsToSheet(allEscrowDetails);
        } else {
          writeEscrowDetailsToSheet(allEscrowDetails, false);
        }
      }
      
      return;
      }
      
      // 🆕 Row limit protection
      if (allEscrowDetails.length >= MAX_ROWS_PER_RUN) {
        Logger.log('\n📊 ROW LIMIT REACHED: ' + allEscrowDetails.length + ' orders processed');
        Logger.log('💾 Saving current batch and stopping...\n');
        saveProgress(orderSnList.slice(0, processedCount), failedOrders, orderSnList.length, orderSnList);
        break;
      }
            // ✅ NEW: Show progress percentage
      var progressPercent = ((j / orderSnList.length) * 100).toFixed(1);
      if (j % 10 === 0) { // Log every 10 orders
        Logger.log('📊 Progress: ' + progressPercent + '% (' + j + '/' + orderSnList.length + ')');
      }
      
      // 🆕 Graceful retry (không throw error)
      var result = getEscrowDetailWithRetry(orderSn, j + 1, orderSnList.length, failedOrders);
      
      // 🆕 Graceful retry (không throw error)
      var result = getEscrowDetailWithRetry(orderSn, j + 1, orderSnList.length, failedOrders);
      
      if (result.success) {
        allEscrowDetails.push(result.data);
        batchData.push(result.data);
        processedCount++;
        
        // 🆕 Save progress periodically
        if (processedCount % SAVE_PROGRESS_EVERY === 0) {
          saveProgress(orderSnList.slice(0, processedCount), failedOrders, orderSnList.length, orderSnList);
          Logger.log('💾 Checkpoint: ' + processedCount + '/' + orderSnList.length + ' orders\n');
        }
        
        // 🆕 Write batch periodically
        if (batchData.length >= BATCH_SIZE) {

          Logger.log('📦 Writing batch of ' + batchData.length + ' orders...');

          // ✅ FIXED: Never clear data when resuming

          var isFirstBatch = (allEscrowDetails.length === batchData.length) && !isResuming;
          
          var targetSheetName = getTargetSheetName(); // ✅ NEW: Get saved sheet name
          writeBatchToSheet(batchData, targetSheetName, isFirstBatch);

          batchData = [];

          SpreadsheetApp.flush();

        }
        
      } else {
        // Order failed after all retries, but we continue
        processedCount++;
        Logger.log('⚠️ Order skipped due to errors: ' + orderSn + '\n');
      }

      if (j < orderSnList.length - 1) {
        Utilities.sleep(500);
      }
    }

    // 🆕 Summary with failed orders tracking
    Logger.log('\n📊 FETCH SUMMARY:');
    Logger.log('✅ Successfully fetched: ' + allEscrowDetails.length + ' orders');
    Logger.log('❌ Failed orders: ' + failedOrders.length);
    Logger.log('📈 Total processed: ' + processedCount + '/' + orderSnList.length + '\n');
    
    // 🆕 Log failed orders details
    if (failedOrders.length > 0) {
      Logger.log('❌ FAILED ORDERS LIST:');
      failedOrders.forEach(function(failed, index) {
        Logger.log((index + 1) + '. ' + failed.order_sn + ' - ' + failed.error);
      });
      Logger.log('');
    }

   // STEP 3: WRITE TO SHEET
    Logger.log(' STEP 3: Writing to sheet...\n');
    
    // ✅ FIXED: Use isResuming flag
    if (isResuming) {
      Logger.log(' Resume mode detected - appending to existing data');
      appendEscrowDetailsToSheet(allEscrowDetails);
    } else {
      Logger.log(' Full fetch mode - writing from scratch');
      writeEscrowDetailsToSheet(allEscrowDetails, false);
    }
    
    saveEscrowLastSyncTime();

    props.deleteProperty(PROPERTY_PREFIX + 'customFromTime');
    props.deleteProperty(PROPERTY_PREFIX + 'customToTime');

    var duration = ((Date.now() - startTime) / 1000).toFixed(2);

    Logger.log('\n╔═══════════════════════════════════════╗');
    Logger.log('✅ PROCESS COMPLETED');
    Logger.log('   Orders found: ' + allOrdersCollected.length);
    Logger.log('   Escrow details fetched: ' + allEscrowDetails.length);
    Logger.log('   Duration: ' + duration + 's');
    Logger.log('╚═══════════════════════════════════════╝');

    // 🆕 Enhanced completion alert
    var alertTitle = failedOrders.length > 0 ? '⚠️ Completed with Warnings' : '✅ Success!';
    var alertMessage = 
      'Orders found: ' + allOrdersCollected.length + '\n' +
      '✅ Successfully fetched: ' + allEscrowDetails.length + '\n' +
      (failedOrders.length > 0 ? '❌ Failed orders: ' + failedOrders.length + '\n' : '') +
      'Duration: ' + duration + 's\n\n' +
      'Sheet: ' + SHEET_NAME +
      (failedOrders.length > 0 ? '\n\nℹ️ Check Logs for failed order details' : '');
    
    SpreadsheetApp.getUi().alert(
      alertTitle,
      alertMessage,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    
    // 🆕 Clear progress on successful completion
    if (processedCount >= orderSnList.length) {
      clearProgress();
      
      // ✅ NEW: Remove auto-resume trigger khi đã hoàn thành
      removeAutoResumeTrigger();
      Logger.log('✅ All orders processed. Auto-resume trigger removed.');
    }

  } catch (error) {
    Logger.log('\n❌ FATAL ERROR: ' + error.toString());
    Logger.log('Stack: ' + error.stack);
    
    SpreadsheetApp.getUi().alert('❌ Error', error.toString(), SpreadsheetApp.getUi().ButtonSet.OK);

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
  
  var response = ui.alert(
    '📂 Resume Previous Fetch?',
    'Found incomplete fetch:\n\n' +
    'Progress: ' + progress.processed.length + '/' + progress.total + ' orders\n' +
    'Failed: ' + progress.failed.length + ' orders\n' +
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

/************ 🆕 INCREMENTAL SYNC: Only fetch updated orders ************/
function syncIncrementalEscrowOrders() {
  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(10000)) {
      Logger.log('⚠️ Another instance is running');
      SpreadsheetApp.getUi().alert('⚠️ Already Running', 'Another sync is in progress', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
  } catch (e) {
    Logger.log('❌ Lock error: ' + e);
    return;
  }

  try {
    Logger.log('╔═══════════════════════════════════════╗');
    Logger.log('🔄 SHOPEE ESCROW - INCREMENTAL SYNC');
    Logger.log('╚═══════════════════════════════════════╝\n');

    var startTime = Date.now();
    
    var lastSyncTime = getEscrowLastSyncTime();
    
    if (!lastSyncTime) {
      Logger.log('⚠️ No previous sync found. Please run full fetch first.');
      SpreadsheetApp.getUi().alert(
        '⚠️ No Previous Sync',
        'Please run "Fetch Escrow Details" first to create initial data.',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
      return;
    }
    
    var syncFromDate = new Date(lastSyncTime * 1000);
    Logger.log('📅 Last sync: ' + syncFromDate.toString());
    
    // ✅ FIXED: Buffer chỉ 2 ngày để tránh bỏ sót, nhưng chủ yếu fetch dữ liệu mới
    var BUFFER_DAYS = 2; // Giảm từ 60 xuống 2 ngày
    var bufferSeconds = BUFFER_DAYS * 24 * 60 * 60;
    var timeFrom = lastSyncTime - bufferSeconds; // Lấy từ lastSync - 2 days
    var timeTo = Math.floor(Date.now() / 1000);
    
    var fromDate = new Date(timeFrom * 1000);
    var toDate = new Date(timeTo * 1000);
    
    Logger.log('📅 Fetching orders from: ' + fromDate.toString() + ' (lastSync - 2 days for safety)');
    Logger.log('📅 To: ' + toDate.toString());
    Logger.log('ℹ️  (60-day buffer)\n');

    // STEP 1: GET ORDER LIST
    Logger.log('📋 STEP 1: Fetching order list...\n');

    var chunks = splitEscrowDateRangeIntoChunks(timeFrom, timeTo);
    Logger.log('🔪 Split into ' + chunks.length + ' chunk(s)\n');

    var allOrdersCollected = [];

    for (var i = 0; i < chunks.length; i++) {
      var chunk = chunks[i];
      var chunkFromDate = new Date(chunk.time_from * 1000);
      var chunkToDate = new Date(chunk.time_to * 1000);

      Logger.log('📦 Chunk ' + (i + 1) + '/' + chunks.length + ': ' + 
                 chunkFromDate.toDateString() + ' → ' + chunkToDate.toDateString());

      var ordersInChunk = getEscrowOrderList(chunk.time_from, chunk.time_to, null, null);
      allOrdersCollected = allOrdersCollected.concat(ordersInChunk);

      Logger.log('   ✅ Chunk ' + (i + 1) + ' done: ' + ordersInChunk.length + ' orders\n');

      if (i < chunks.length - 1) {
        Utilities.sleep(500);
      }
    }

    Logger.log('🎉 Total orders collected: ' + allOrdersCollected.length + '\n');

    if (allOrdersCollected.length === 0) {
      Logger.log('ℹ️  No orders found');
      
      saveEscrowLastSyncTime();
      
      SpreadsheetApp.getUi().alert(
        'ℹ️  No Updates',
        'No orders found in the sync window.',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
      return;
    }

    // STEP 2: GET ESCROW DETAILS
    Logger.log('\n📋 STEP 2: Fetching escrow details...\n');

    var orderSnList = allOrdersCollected.map(function(order) { return order.order_sn; });
    Logger.log('🔍 Total order_sn: ' + orderSnList.length + '\n');

    var allEscrowDetails = [];

    var failedOrders = [];
    var fetchStartTime = Date.now();
    
    for (var j = 0; j < orderSnList.length; j++) {
      var orderSn = orderSnList[j];
      
      // 🆕 Timeout check
      var timeCheck = checkExecutionTime(fetchStartTime);
      if (timeCheck.shouldStop) {
        Logger.log('\n⏰ Stopping due to timeout protection');
        Logger.log('⏱️ Processed: ' + j + '/' + orderSnList.length + ' orders');
        break;
      }
      
      // 🆕 Graceful failure
      var result = getEscrowDetailWithRetry(orderSn, j + 1, orderSnList.length, failedOrders);
      
      if (result.success) {
        allEscrowDetails.push(result.data);
      } else {
        Logger.log('⚠️ Order skipped: ' + orderSn);
      }

      if (j < orderSnList.length - 1) {
        Utilities.sleep(500);
      }
    }
    
    // 🆕 Log failed orders
    if (failedOrders.length > 0) {
      Logger.log('\n❌ Failed orders in sync: ' + failedOrders.length);
      failedOrders.forEach(function(failed) {
        Logger.log('   - ' + failed.order_sn);
      });
    }

    Logger.log('🎉 Total escrow details: ' + allEscrowDetails.length + '\n');

    // STEP 3: UPDATE SHEET
    Logger.log('\n📋 STEP 3: Updating sheet...\n');

    var totalRowsUpdated = writeEscrowDetailsToSheet(allEscrowDetails, true);

    // ✅ NEW: Sort sheet sau khi update để data được sắp xếp theo order_sn (old → new)
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var targetSheetName = getTargetSheetName(); // ✅ NEW: Get saved sheet name
    var sheet = ss.getSheetByName(targetSheetName);
    if (sheet && sheet.getLastRow() > 1) {
      Logger.log('🔄 Sorting sheet by order_sn (old → new)...');
      sortEscrowSheet(sheet, true);
    }

    saveEscrowLastSyncTime();

    var duration = ((Date.now() - startTime) / 1000).toFixed(2);

    Logger.log('\n╔═══════════════════════════════════════╗');
    Logger.log('✅ INCREMENTAL SYNC COMPLETED');
    Logger.log('   Orders checked: ' + allEscrowDetails.length);
    Logger.log('   Rows updated: ' + totalRowsUpdated);
    Logger.log('   Duration: ' + duration + 's');
    Logger.log('╚═══════════════════════════════════════╝');

    var alertTitle = failedOrders.length > 0 ? '⚠️ Sync Complete with Warnings' : '✅ Sync Complete!';
    var alertMessage = 
      'Orders checked: ' + orderSnList.length + '\n' +
      '✅ Successfully synced: ' + allEscrowDetails.length + '\n' +
      (failedOrders.length > 0 ? '❌ Failed orders: ' + failedOrders.length + '\n' : '') +
      'Rows updated: ' + totalRowsUpdated + '\n' +
      'Duration: ' + duration + 's' +
      (failedOrders.length > 0 ? '\n\nℹ️ Check Logs for failed orders' : '');
    
    SpreadsheetApp.getUi().alert(
      alertTitle,
      alertMessage,
      SpreadsheetApp.getUi().ButtonSet.OK
    );

  } catch (error) {
    Logger.log('\n❌ FATAL ERROR: ' + error.toString());
    
    SpreadsheetApp.getUi().alert('❌ Error', error.toString(), SpreadsheetApp.getUi().ButtonSet.OK);

  } finally {
    if (lock) {
      lock.releaseLock();
    }
  }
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
    if (trigger.getHandlerFunction() === 'syncIncrementalEscrowOrders') {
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
    trigger = ScriptApp.newTrigger('syncIncrementalEscrowOrders')
      .timeBased()
      .everyMinutes(value)
      .create();
    message = 'Escrow syncs every ' + value + ' minute(s)\nStarts from now.';
    
  } else if (type === 'hours') {
    trigger = ScriptApp.newTrigger('syncIncrementalEscrowOrders')
      .timeBased()
      .everyHours(value)
      .create();
    message = 'Escrow syncs every ' + value + ' hour(s)\nStarts from now.';
    
  } else if (type === 'days') {
    trigger = ScriptApp.newTrigger('syncIncrementalEscrowOrders')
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
    if (trigger.getHandlerFunction() === 'syncIncrementalEscrowOrders') {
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
      
      var timestamp = (timestampCell instanceof Date) ? timestampCell : new Date(timestampCell);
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
      if (trigger.getHandlerFunction() === 'syncIncrementalEscrowOrders') {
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
      
      var fromDate = new Date(fromResponse.getResponseText());
      var toDate = new Date(toResponse.getResponseText());
      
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
      
      var fromDate = new Date(fromResponse.getResponseText());
      var toDate = new Date(toResponse.getResponseText());
      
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
    .addItem('🔥 Fetch Escrow Details', 'showEscrowDateRangeDialog')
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
