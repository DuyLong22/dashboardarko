/********************************************************************
 * SHOPEE API - MERGED: GET ORDER LIST + ORDER DETAILS
 * 
 * Flow:
 * 1. User chọn date range (popup UI)
 * 2. Fetch order_list (chunking 15 days)
 * 3. Fetch order_details (chunking 50 orders/batch)
 * 4. Write detailed data to sheet "Order Details"
 ********************************************************************/

/************ CONSTANTS ************/
const PARTNER_ID   = 2014257;
const PARTNER_KEY  = 'shpk686d615367736e734e796251724969594763674d6c56735a6f4c6f69764f';
const SHOP_ID      = 862437930;
const BASE_URL     = 'https://partner.shopeemobile.com';
const PROPERTY_PREFIX = 'SHOPEE_';
const CACHE_SHEET_NAME = '_Shopee_Temp_Cache'; // Hidden sheet for storing Order SNs
const JOB_STATE_KEY = 'SHOPEE_JOB_STATE';
const MAX_EXECUTION_TIME_MS = 270000; // 4.5 minutes safety buffer


/************ HELPER: Parse order_sn → date (virtual) ************/
function parseOrderSnToDate(orderSn) {
  if (!orderSn || orderSn.length < 6) return '';
  
  var dateStr = orderSn.substring(0, 6);
  var year = '20' + dateStr.substring(0, 2);
  var month = dateStr.substring(2, 4);
  var day = dateStr.substring(4, 6);
  
  return month + '/' + day + '/' + year;
}

/************ HELPER: Check if running from time-driven trigger ************/
function isTriggeredByTimer() {
  try {
    var email = Session.getActiveUser().getEmail();
    return !email || email === '';
  } catch (e) {
    return true; // If can't get user, assume it's a trigger
  }
}

/************ HELPER: Convert Unix timestamp to VN datetime ************/
function unixToVNTime(unixTimestamp) {
  if (!unixTimestamp || unixTimestamp === '' || unixTimestamp === 0) {
    return '';
  }
  
  try {
    // ✅ Return Date object instead of string
    // Google Sheets will automatically recognize it as datetime
    return new Date(unixTimestamp * 1000);
  } catch (e) {
    return '';
  }
}


/************ HELPER: Save date range to Properties ************/
function saveShopeeeDateRange(fromDate, toDate) {
  var fromTimestamp = Math.floor(fromDate.getTime() / 1000);
  var toTimestamp = Math.floor(toDate.getTime() / 1000);
  
  var props = PropertiesService.getScriptProperties();
  props.setProperty('SHOPEE_customFromTime', String(fromTimestamp));
  props.setProperty('SHOPEE_customToTime', String(toTimestamp));
  
  Logger.log('✅ Date range saved: ' + fromDate + ' to ' + toDate);
}


/************ HELPER: Split date range into 15-day chunks ************/
function splitDateRangeIntoChunks(fromTimestamp, toTimestamp) {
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


/************ HELPER: Split order_sn list into 50-order chunks ************/
function splitOrderSnListInto50Chunks(orderSnList) {
  var chunks = [];
  var BATCH_SIZE = 50;
  
  for (var i = 0; i < orderSnList.length; i += BATCH_SIZE) {
    var chunk = orderSnList.slice(i, Math.min(i + BATCH_SIZE, orderSnList.length));
    chunks.push(chunk);
  }
  
  return chunks;
}

/************ HELPER: Save/Get last sync time ************/
function saveShopeeLastSyncTime() {
  var props = PropertiesService.getScriptProperties();
  var timestamp = Math.floor(Date.now() / 1000);
  props.setProperty(PROPERTY_PREFIX + 'lastSyncTime', String(timestamp));
  Logger.log('💾 Saved Shopee last sync time: ' + new Date(timestamp * 1000));
}

function getShopeeLastSyncTime() {
  var props = PropertiesService.getScriptProperties();
  var lastSync = props.getProperty(PROPERTY_PREFIX + 'lastSyncTime');
  return lastSync ? parseInt(lastSync) : null;
}

/************ HELPER: Get max create_time from sheet ************/
function getMaxCreateTimeFromSheet() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = 'Shopee Order Details';
    var sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      Logger.log('⚠️ Sheet not found');
      return null;
    }
    
    var lastRow = sheet.getLastRow();
    
    if (lastRow <= 1) {
      Logger.log('⚠️ Sheet has no data');
      return null;
    }
    
    // Column C (index 3) = create_time (Unix)
    var createTimeRange = sheet.getRange(2, 3, lastRow - 1, 1);
    var createTimeValues = createTimeRange.getValues();
    
    var maxCreateTime = 0;
    
    for (var i = 0; i < createTimeValues.length; i++) {
      var value = createTimeValues[i][0];
      if (value && !isNaN(value) && value > maxCreateTime) {
        maxCreateTime = parseInt(value);
      }
    }
    
    if (maxCreateTime === 0) {
      Logger.log('⚠️ No valid create_time found in sheet');
      return null;
    }
    
    Logger.log('✅ Max create_time from sheet: ' + maxCreateTime + ' (' + new Date(maxCreateTime * 1000) + ')');
    
    return maxCreateTime;
    
  } catch (error) {
    Logger.log('❌ Error reading max create_time from sheet: ' + error.toString());
    return null;
  }
}

/************ HELPER: Get latest access_token from RefreshAccessToken(Link) sheet ************/
// ⚡ Cache Token in memory to prevent "Service Spreadsheets timed out" loop
var GLOBAL_ACCESS_TOKEN = null;

function getLatestAccessToken() {
  // Return cached token if available
  if (GLOBAL_ACCESS_TOKEN) {
    return GLOBAL_ACCESS_TOKEN;
  }

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = 'RefreshAccessToken(Link)';
    var sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      throw new Error('SHEET_NOT_FOUND: Sheet "' + sheetName + '" not found in this spreadsheet. Please ensure IMPORTRANGE is working correctly.');
    }
    
    // Optimization: Just read the last 50 rows, as new tokens are appended at bottom
    // This is faster than reading the whole sheet if it's large
    var lastRow = sheet.getLastRow();
    var startRow = Math.max(2, lastRow - 50); // Read at least from row 2
    var numRows = lastRow - startRow + 1;
    
    var values;
    if (numRows > 0) {
      values = sheet.getRange(startRow, 1, numRows, 5).getValues(); // Read A to E
    } else {
       // Fallback or empty
       var dataRange = sheet.getDataRange();
       values = dataRange.getValues();
       values.shift(); // Remove header
    }
    
    if (values.length === 0) {
      throw new Error('NO_DATA: Sheet "' + sheetName + '" has no data.');
    }
    
    // Find row with latest timestamp_call (column A)
    var latestTimestamp = null;
    var latestTokenRaw = null;
    
    for (var i = 0; i < values.length; i++) {
      var timestampCell = values[i][0]; // Column A
      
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
        latestTokenRaw = values[i][4]; // Column E
      }
    }
    
    if (!latestTimestamp) {
      throw new Error('NO_VALID_DATA: No valid timestamp found in column A of sheet "' + sheetName + '".');
    }
    
    if (!latestTokenRaw || latestTokenRaw === '') {
      throw new Error('EMPTY_TOKEN: Access token is empty in the latest row (timestamp: ' + latestTimestamp + ').');
    }
    
    var accessToken = String(latestTokenRaw).trim();
    Logger.log('✅ Using access_token from: ' + latestTimestamp);
    
    // ⚡ Save to Cache
    GLOBAL_ACCESS_TOKEN = accessToken;
    
    return accessToken;
    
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

/************ 🚀 OPTIMIZED: Batch update orders in memory ************/
function batchUpdateOrdersInSheet(sheet, ordersToUpdate) {
  var startTime = Date.now();
  
  // STEP 1: Load all existing data into memory
  var dataRange = sheet.getDataRange();
  var allValues = dataRange.getValues();
  var headers = allValues[0];
  var existingRows = allValues.slice(1); // Exclude header
  
  Logger.log('📥 Loaded ' + existingRows.length + ' existing rows into memory');
  
  // STEP 2: Build lookup map: order_sn → array of row indices
  var orderSnMap = {};
  
  for (var i = 0; i < existingRows.length; i++) {
    var orderSn = existingRows[i][0]; // Column A
    if (!orderSnMap[orderSn]) {
      orderSnMap[orderSn] = [];
    }
    orderSnMap[orderSn].push(i);
  }
  
  // STEP 3: Process updates in memory
  var rowsToRemove = []; // Track rows to delete
  var rowsToAdd = []; // Track new rows to append
  var updatedCount = 0;
  var addedCount = 0;
  
  ordersToUpdate.forEach(function(order, idx) {
    var orderSn = order.order_sn;
    var newRows = convertOrderToRows(order);
    
    if (orderSnMap[orderSn]) {
      // Order exists → mark old rows for removal, add new rows
      var oldIndices = orderSnMap[orderSn];
      rowsToRemove = rowsToRemove.concat(oldIndices);
      rowsToAdd = rowsToAdd.concat(newRows);
      updatedCount++;
      
      if ((idx + 1) % 10 === 0) {
        Logger.log('   ⏳ Processed ' + (idx + 1) + '/' + ordersToUpdate.length + ' orders...');
      }
    } else {
      // New order → add to new rows
      rowsToAdd = rowsToAdd.concat(newRows);
      addedCount++;
    }
  });
  
  Logger.log('✅ Memory processing done: ' + updatedCount + ' updated, ' + addedCount + ' new');
  
  // STEP 4: Remove old rows from existingRows array
  // Sort indices descending to avoid index shift
  rowsToRemove.sort(function(a, b) { return b - a; });
  
  for (var i = 0; i < rowsToRemove.length; i++) {
    existingRows.splice(rowsToRemove[i], 1);
  }
  
  Logger.log('🗑️ Removed ' + rowsToRemove.length + ' old rows from memory');
  
  // STEP 5: Combine existing + new rows
  var finalRows = [headers].concat(existingRows).concat(rowsToAdd);
  
  Logger.log('📊 Final dataset: ' + (finalRows.length - 1) + ' rows (including ' + rowsToAdd.length + ' new)');
  
  // STEP 6: Sort in memory BEFORE writing to sheet
  var dataToSort = finalRows.slice(1); // Exclude header
  
  dataToSort.sort(function(a, b) {
    // Sort by create_time (VN) column 4, then total_amount column 26
    var dateA = a[3]; // Column D (index 3)
    var dateB = b[3];
    
    if (dateA instanceof Date && dateB instanceof Date) {
      if (dateA.getTime() !== dateB.getTime()) {
        return dateA.getTime() - dateB.getTime(); // Ascending
      }
    }
    
    // If dates equal, sort by total_amount descending
    var amountA = parseFloat(a[25]) || 0; // Column Z (index 25)
    var amountB = parseFloat(b[25]) || 0;
    return amountB - amountA; // Descending
  });
  
  finalRows = [headers].concat(dataToSort);
  
  Logger.log('✅ Sorted ' + dataToSort.length + ' rows in memory');
  
  // STEP 7: Clear sheet and write all data at once
  var numColumns = headers.length;
  var maxRow = sheet.getMaxRows();
  
  // Clear old data
  if (sheet.getLastRow() > 0) {
    sheet.getRange(1, 1, maxRow, numColumns).clearContent();
  }
  
  // Write all data in one operation
  sheet.getRange(1, 1, finalRows.length, numColumns).setValues(finalRows);
  
  var duration = ((Date.now() - startTime) / 1000).toFixed(2);
  
  Logger.log('✅ Sheet updated in ' + duration + 's');
  Logger.log('   📊 Total rows written: ' + (finalRows.length - 1));
  Logger.log('   ✏️ Orders updated: ' + updatedCount);
  Logger.log('   ➕ Orders added: ' + addedCount);
  
  return {
    totalRows: finalRows.length - 1,
    updated: updatedCount,
    added: addedCount,
    duration: duration
  };
}

/************ API: GET ORDER LIST (recursive for pagination) ************/
function getShopeeOrderList(timeFrom, timeTo, cursor, allOrders) {
  const PATH = '/api/v2/order/get_order_list';
  
  if (!allOrders) {
    allOrders = [];
  }

  const timestamp = Math.floor(Date.now() / 1000);
  const accessToken = getLatestAccessToken(); // ✅ Dynamic token
  const signBase = PARTNER_ID + PATH + timestamp + accessToken + SHOP_ID;
  const signatureBytes = Utilities.computeHmacSha256Signature(signBase, PARTNER_KEY);
  const sign = signatureBytes
    .map(b => ('0' + ((b < 0 ? b + 256 : b).toString(16))).slice(-2))
    .join('');
  const params = {
    partner_id: PARTNER_ID,
    timestamp: timestamp,
    access_token: accessToken, // ✅ Dynamic token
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
  const response = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
  const data = JSON.parse(response.getContentText());

  if (data.error) {
    Logger.log('❌ get_order_list Error: ' + data.error + ' - ' + data.message);
    throw new Error(data.message);
  }

  if (data.response && data.response.order_list) {
    allOrders = allOrders.concat(data.response.order_list);
    Logger.log('   📦 Collected ' + data.response.order_list.length + ' orders (total: ' + allOrders.length + ')');
  }

  if (data.response && data.response.more && data.response.next_cursor) {
    Utilities.sleep(300);
    return getShopeeOrderList(timeFrom, timeTo, data.response.next_cursor, allOrders);
  }

  return allOrders;
}

/************ 🆕 WRAPPER: GET ORDER LIST WITH RETRY LOGIC ************/
function getShopeeOrderListWithRetry(timeFrom, timeTo, chunkNumber, totalChunks) {
  var MAX_RETRIES = 3;
  var RETRY_DELAY = 2000; // 2 seconds
  
  for (var attempt = 1; attempt <= MAX_RETRIES; attempt++) {
    try {
      Logger.log('📦 Chunk ' + chunkNumber + '/' + totalChunks + ': Fetching orders... (Attempt ' + attempt + '/' + MAX_RETRIES + ')');
      
      var result = getShopeeOrderList(timeFrom, timeTo, null, null);
      
      Logger.log('   ✅ Chunk ' + chunkNumber + ' done: ' + result.length + ' orders\n');
      
      return result;
      
    } catch (error) {
      Logger.log('   ❌ Attempt ' + attempt + ' failed: ' + error.toString());
      
      if (attempt < MAX_RETRIES) {
        var delay = RETRY_DELAY * attempt; // Exponential backoff: 2s, 4s, 6s
        Logger.log('   🔄 Retrying in ' + (delay/1000) + ' seconds...\n');
        Utilities.sleep(delay);
      } else {
        Logger.log('   ❌ All ' + MAX_RETRIES + ' attempts failed for chunk ' + chunkNumber);
        throw new Error('Chunk ' + chunkNumber + ' failed after ' + MAX_RETRIES + ' retries: ' + error.toString());
      }
    }
  }
}

/************ API: GET ORDER DETAIL (batch ≤50 orders) ************/
function getShopeeOrderDetail(orderSnArray) {
  const PATH = '/api/v2/order/get_order_detail';

  if (!orderSnArray || orderSnArray.length === 0) {
    throw new Error('Order SN list is empty');
  }

  if (orderSnArray.length > 50) {
    throw new Error('Order SN list exceeds 50 limit: ' + orderSnArray.length);
  }

  const orderSnListStr = orderSnArray.join(',');
  const timestamp = Math.floor(Date.now() / 1000);
  const accessToken = getLatestAccessToken(); // ✅ Dynamic token
  const signBase = PARTNER_ID + PATH + timestamp + accessToken + SHOP_ID;
  const signatureBytes = Utilities.computeHmacSha256Signature(signBase, PARTNER_KEY);
  const sign = signatureBytes
    .map(b => {
      const v = (b < 0) ? b + 256 : b;
      return ('0' + v.toString(16)).slice(-2);
    })
    .join('');

  const optionalFields = [
    'buyer_user_id', 'buyer_username', 'estimated_shipping_fee', 'recipient_address',
    'actual_shipping_fee', 'goods_to_declare', 'note', 'note_update_time', 'item_list',
    'pay_time', 'dropshipper', 'dropshipper_phone', 'split_up', 'buyer_cancel_reason',
    'cancel_by', 'cancel_reason', 'actual_shipping_fee_confirmed', 'buyer_cpf_id',
    'fulfillment_flag', 'pickup_done_time', 'package_list', 'shipping_carrier',
    'payment_method', 'total_amount', 'invoice_data', 'order_chargeable_weight_gram',
    'return_request_due_date', 'edt', 'payment_info', 'promotion_list'
  ].join(',');

  const params = {
    partner_id: PARTNER_ID,
    timestamp: timestamp,
    access_token: accessToken, // ✅ Dynamic token
    shop_id: SHOP_ID,
    sign: sign,
    order_sn_list: orderSnListStr,
    request_order_status_pending: true,
    response_optional_fields: optionalFields
  };

  const query = Object.keys(params)
    .map(k => encodeURIComponent(k) + '=' + encodeURIComponent(params[k]))
    .join('&');

  const url = BASE_URL + PATH + '?' + query;
  const options = { method: 'get', muteHttpExceptions: true };
  const response = UrlFetchApp.fetch(url, options);
  const data = JSON.parse(response.getContentText());

  if (data.error) {
    Logger.log('❌ get_order_detail Error: ' + data.error + ' - ' + data.message);
    throw new Error('API Error: ' + data.message);
  }

  if (!data.response || !data.response.order_list) {
    Logger.log('⚠️ No order_list in response');
    return [];
  }

  return data.response.order_list;
}


/************ 🆕 WRAPPER: GET ORDER DETAIL WITH RETRY LOGIC ************/
function getShopeeOrderDetailWithRetry(orderSnArray, batchNumber, totalBatches) {
  var MAX_RETRIES = 3;
  var RETRY_DELAY = 2000; // 2 seconds
  
  for (var attempt = 1; attempt <= MAX_RETRIES; attempt++) {
    try {
      Logger.log('📦 Batch ' + batchNumber + '/' + totalBatches + ': Fetching ' + orderSnArray.length + ' orders... (Attempt ' + attempt + '/' + MAX_RETRIES + ')');
      
      var result = getShopeeOrderDetail(orderSnArray);
      
      Logger.log('   ✅ Batch ' + batchNumber + ' done: ' + result.length + ' order details fetched\n');
      
      return result;
      
    } catch (error) {
      Logger.log('   ❌ Attempt ' + attempt + ' failed: ' + error.toString());
      
      if (attempt < MAX_RETRIES) {
        var delay = RETRY_DELAY * attempt; // Exponential backoff: 2s, 4s, 6s
        Logger.log('   🔄 Retrying in ' + (delay/1000) + ' seconds...\n');
        Utilities.sleep(delay);
      } else {
        Logger.log('   ❌ All ' + MAX_RETRIES + ' attempts failed for batch ' + batchNumber);
        throw new Error('Batch ' + batchNumber + ' failed after ' + MAX_RETRIES + ' retries: ' + error.toString());
      }
    }
  }
}


/************ WRITE: Order details to sheet ************/
function writeOrderDetailsToSheet(allOrderDetails, isIncrementalMode) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = 'Shopee Order Details';
  var sheet = ss.getSheetByName(sheetName);

  var headers = [
    'order_sn', 'package_number',
    'create_time (Unix)', 'create_time (VN)',
    'order_status', 'cancel_reason',
    'shipping_carrier',
    'pickup_done_time (Unix)', 'pickup_done_time (VN)',
    'item_id', 'item_sku', 'item_name', 'model_id', 'weight',
    'order_chargeable_weight_gram', 'parcel_chargeable_weight_gram',
    'model_original_price', 'model_discounted_price',
    'model_quantity_purchased', 'model_quantity', 'model_discounted_price_x_qty',
    'total_amount', 'estimated_shipping_fee',
    'pay_time (Unix)', 'pay_time (VN)',
    'payment_method',
    'buyer_username', 'buyer_user_id',
    'update_time (Unix)', 'update_time (VN)',
    'cod', 'days_to_ship',
    'ship_by_date (Unix)', 'ship_by_date (VN)',
    'actual_shipping_fee',
    'add_on_deal', 'main_item', 'add_on_deal_id',
    'promotion_type', 'promotion_id', 'order_item_id', 'promotion_group_id',
    'image_url',
    'buyer_cancel_reason', 'cancel_by', 'actual_shipping_fee_confirmed',
    'fulfillment_flag', 'logistics_status'
  ];

// ✅ Incremental mode: Batch update in memory
  if (isIncrementalMode) {
    if (!sheet) {
      Logger.log('⚠️ Sheet not found. Cannot perform incremental sync.');
      throw new Error('Sheet "' + sheetName + '" does not exist. Please run full fetch first.');
    }
    
    Logger.log('🚀 Using optimized batch update...\n');
    
    var result = batchUpdateOrdersInSheet(sheet, allOrderDetails);
    
    SpreadsheetApp.flush();
    
    // ✅ Format datetime columns after update
    formatDateTimeColumns(sheet);
    
    // ✅ No need to sort - already sorted during batch update
    Logger.log('ℹ️  Data already sorted during batch update, skipping sort step');
    
    return result.totalRows;
  }

  // ✅ Full fetch mode: Clear và write toàn bộ
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    Logger.log('✅ Created new sheet: ' + sheetName);
  } else {
  // ⚡ Smart clear: Only clear fetch columns, preserve other columns
  var numColumns = headers.length; 
  var maxRow = sheet.getMaxRows();
  
  if (sheet.getLastRow() > 1) {
    // Clear only data in fetch columns, preserve headers
    sheet.getRange(2, 1, maxRow - 1, numColumns).clearContent();
    Logger.log('🗑️ Cleared data in fetch columns (1-' + numColumns + ') in: ' + sheetName);
  }
  // ✅ No else: Preserve formulas in other columns even when sheet is empty
  }

  var rows = [headers];

  allOrderDetails.forEach(function(order) {
    var orderRows = convertOrderToRows(order);
    rows = rows.concat(orderRows);
  });

  if (rows.length > 1) {
    sheet.getRange(1, 1, rows.length, headers.length).setValues(rows);
    Logger.log('✅ Wrote ' + (rows.length - 1) + ' detail rows to sheet');
  } else {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    Logger.log('⚠️ No order details to write');
  }

  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#4285f4')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  
  sheet.setFrozenRows(1);

  sheet.setFrozenRows(1);
  
  // ⚡ OPTIMIZATION: Removed autoResize, formatDateTime, and sort here.
  // These are heavy operations and should only be done ONCE at the end of the job (Phase 3).
  // Doing them per-batch causes timeouts.
  
  return rows.length - 1;
  
  return rows.length - 1;
}


/************ HELPER: Convert single order to rows ************/
function convertOrderToRows(order) {
  var rows = [];
  
  var orderChargeableWeight = order.order_chargeable_weight_gram || '';
  var packageList = order.package_list || [];
  var packageNumberDefault = packageList.length > 0 ? (packageList[0].package_number || '') : '';
  var logisticsStatusDefault = packageList.length > 0 ? (packageList[0].logistics_status || '') : '';
  var parcelWeightDefault = packageList.length > 0 ? (packageList[0].parcel_chargeable_weight_gram || '') : '';
  var itemList = order.item_list || [];
  
  itemList.forEach(function(item) {
    var imageUrl = (item.image_info && item.image_info.image_url) ? item.image_info.image_url : '';
    var modelDiscountedPrice = item.model_discounted_price || 0;
    var modelQtyPurchased = item.model_quantity_purchased || 0;
    var lineAmount = modelDiscountedPrice * modelQtyPurchased;

    var packageNumber = packageNumberDefault;
    var parcelWeight = parcelWeightDefault;
    var logisticsStatus = logisticsStatusDefault;

    packageList.forEach(function(pkg) {
      var pkgItemList = pkg.item_list || [];
      var match = pkgItemList.find(function(pi) { return pi.order_item_id === item.order_item_id; });
      if (match) {
        packageNumber = pkg.package_number || packageNumber;
        parcelWeight = pkg.parcel_chargeable_weight_gram || parcelWeight;
        logisticsStatus = pkg.logistics_status || logisticsStatus;
      }
    });

    var modelQuantityFromPkg = '';
    packageList.forEach(function(pkg) {
      var pkgItemList = pkg.item_list || [];
      pkgItemList.forEach(function(pi) {
        if (pi.order_item_id === item.order_item_id && pi.model_quantity != null) {
          modelQuantityFromPkg = pi.model_quantity;
        }
      });
    });

    var row = [
      order.order_sn || '',
      packageNumber,
      order.create_time || '',
      unixToVNTime(order.create_time),
      order.order_status || '',
      order.cancel_reason || '',
      order.shipping_carrier || '',
      order.pickup_done_time || '',
      unixToVNTime(order.pickup_done_time),
      item.item_id || '',
      item.item_sku || '',
      item.item_name || '',
      item.model_id || '',
      item.weight || '',
      orderChargeableWeight,
      parcelWeight,
      item.model_original_price || '',
      item.model_discounted_price || '',
      item.model_quantity_purchased || '',
      modelQuantityFromPkg,
      lineAmount,
      order.total_amount || '',
      order.estimated_shipping_fee || '',
      order.pay_time || '',
      unixToVNTime(order.pay_time),
      order.payment_method || '',
      order.buyer_username || '',
      order.buyer_user_id || '',
      order.update_time || '',
      unixToVNTime(order.update_time),
      order.cod || '',
      order.days_to_ship || '',
      order.ship_by_date || '',
      unixToVNTime(order.ship_by_date),
      order.actual_shipping_fee || '',
      item.add_on_deal || '',
      item.main_item || '',
      item.add_on_deal_id || '',
      item.promotion_type || '',
      item.promotion_id || '',
      item.order_item_id || '',
      item.promotion_group_id || '',
      imageUrl,
      order.buyer_cancel_reason || '',
      order.cancel_by || '',
      order.actual_shipping_fee_confirmed || '',
      order.fulfillment_flag || '',
      logisticsStatus
    ];

    rows.push(row);
  });
  
  return rows;
}

/************ HELPER: Sort sheet by create_time (VN) ASC, then total_amount DESC ************/
/************ HELPER: Sort sheet by create_time (Unix) ASC ************/
function sortShopeeSheet(sheet) {
  var lastRow = sheet.getLastRow();
  
  if (lastRow <= 1) {
    Logger.log('ℹ️  Sheet has no data to sort (only header)');
    return;
  }
  
  var rowCount = lastRow - 1;
  
  try {
    SpreadsheetApp.flush();
    
    Logger.log('ℹ️  Sorting ' + rowCount + ' rows by Unix Time (ASC)...');
    
    var dataRange = sheet.getRange(2, 1, rowCount, sheet.getLastColumn());
    
    // Sort by:
    // Column 3 (create_time Unix) - Ascending (Oldest to Newest)
    dataRange.sort({column: 3, ascending: true});
    
    SpreadsheetApp.flush();
    
    Logger.log('✅ Sheet sorted: create_time (Unix) ASC');
    
  } catch (e) {
    Logger.log('⚠️ Sort failed (timeout or service error): ' + e.toString());
    Logger.log('ℹ️  Data was saved successfully. You can manually sort if needed.');
  }
}

/************ HELPER: Format datetime columns in sheet ************/
function formatDateTimeColumns(sheet) {
  var lastRow = sheet.getLastRow();
  
  if (lastRow <= 1) {
    Logger.log('ℹ️  No data to format');
    return;
  }
  
  // ✅ Columns with VN datetime: 4, 11, 29, 37, 41
  // Column D (4): create_time (VN)
  // Column K (11): pickup_done_time (VN)
  // Column AC (29): pay_time (VN)
  // Column AK (37): update_time (VN)
  // Column AO (41): ship_by_date (VN)
  
  var dateTimeColumns = [4, 11, 29, 37, 41];
  var dateFormat = 'dd/mm/yyyy hh:mm:ss';
  
  dateTimeColumns.forEach(function(col) {
    try {
      var range = sheet.getRange(2, col, lastRow - 1, 1);
      range.setNumberFormat(dateFormat);
    } catch (e) {
      Logger.log('⚠️ Could not format column ' + col + ': ' + e.toString());
    }
  });
  
  Logger.log('✅ Datetime columns formatted');
}

/************ MAIN: Fetch order list → order details ************/
/************ JOB MANAGER: RESUMABLE FETCH PROCESS ************/

function loadJob() {
  var props = PropertiesService.getScriptProperties();
  var json = props.getProperty(JOB_STATE_KEY);
  return json ? JSON.parse(json) : null;
}

function saveJob(job) {
  PropertiesService.getScriptProperties().setProperty(JOB_STATE_KEY, JSON.stringify(job));
}

function clearJob() {
  PropertiesService.getScriptProperties().deleteProperty(JOB_STATE_KEY);
  // ⚡ OPTIMIZATION: Do not delete cache sheet here. 
  // Localizing sheet management to startManualFetchJob to prevent structural churn.
  Logger.log('🧹 Job state cleared. (Temp sheets preserved for reuse)');
}

const INC_TEMP_SHEET = '_Shopee_Inc_Temp';

function startManualFetchJob(fromDate, toDate, jobType) {
  // jobType: 'FULL' (default) or 'INCREMENTAL'
  jobType = jobType || 'FULL';
  
  clearJob();
  
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Shopee Order Details');
  
  // Prepare destination / cleanup based on type
  if (jobType === 'FULL') {
    if (sheet) {
      // Keep header, clear data
      var lastCol = sheet.getLastColumn();
      if (sheet.getMaxRows() > 1 && lastCol > 0) {
        sheet.getRange(2, 1, sheet.getMaxRows() - 1, lastCol).clearContent();
      }
      // Safety: ensure headers
      if (sheet.getLastRow() === 0) writeOrderDetailsToSheet([], false);
    } else {
       writeOrderDetailsToSheet([], false); // Create new
    }
  } else if (jobType === 'INCREMENTAL') {
    // INCREMENTAL: Do NOT clear main sheet.
    // Create/Clear temp sheet for buffering
    // ⚡ OPTIMIZATION: Reuse sheet instead of delete/recreate to prevent Spreadsheet Service Timeout
    var incSheet = ss.getSheetByName(INC_TEMP_SHEET);
    if (incSheet) {
      incSheet.clear(); // Clears all content and formatting
      Logger.log('🧹 Cleared existing temp sheet');
    } else {
      ss.insertSheet(INC_TEMP_SHEET).hideSheet();
      Logger.log('✅ Created fresh temp sheet');
    }
    
    // Ensure main sheet exists
    if (!sheet) writeOrderDetailsToSheet([], false);
  }
  
  // Create/Clear cache sheet for SNs
  // ⚡ OPTIMIZATION: Reuse sheet instead of delete/recreate
  var cacheSheet = ss.getSheetByName(CACHE_SHEET_NAME);
  if (cacheSheet) {
    cacheSheet.clear(); 
    Logger.log('🧹 Cleared existing cache sheet');
  } else {
    cacheSheet = ss.insertSheet(CACHE_SHEET_NAME);
    cacheSheet.hideSheet();
    Logger.log('✅ Created fresh cache sheet');
  }
  
  var fromTimestamp = Math.floor(fromDate.getTime() / 1000);
  var toTimestamp = Math.floor(toDate.getTime() / 1000);
  
  // ✅ SET BUSY STATUS
  setSyncStatus('BUSY');

  var job = {
    state: 'FETCH_LIST',
    type: jobType,
    timeFrom: fromTimestamp,
    timeTo: toTimestamp,
    listCursor: 0,
    detailCursor: 0,
    totalOrders: 0,
    startTime: Date.now()
  };
  
  saveJob(job);
  
  Logger.log('🚀 Job Started: ' + jobType + ' | ' + fromDate + ' to ' + toDate);
  SpreadsheetApp.getActiveSpreadsheet().toast('Starting ' + jobType + ' Fetch...', 'Shopee API');
  
  processShopeeJob();
}

function processShopeeJob() {
  var startTime = Date.now();
  var job = loadJob();
  
  if (!job) {
    Logger.log('❌ No active job found.');
    return;
  }
  
  Logger.log('⚙️ Resuming Job. State: ' + job.state);
  
  try {
    var isDone = false;
    
    // STATE MACHINE LOOP
    while (!isDone) {
      
      // Check timeout
      if (Date.now() - startTime > MAX_EXECUTION_TIME_MS) {
        Logger.log('⏳ Time limit reached. Pausing & Rescheduling...');
        scheduleNextRun();
        return;
      }
      
      switch (job.state) {
        case 'FETCH_LIST':
          job = executePhaseFetchList(job, startTime);
          break;
          
        case 'FETCH_DETAILS':
          job = executePhaseFetchDetails(job, startTime);
          break;
          
        case 'SORT_AND_CLEAN':
          executePhaseSortAndClean(job);
          isDone = true;
          break;
          
        default:
          Logger.log('❌ Unknown state: ' + job.state);
          clearJob();
          return;
      }
      
      saveJob(job);
      if (isDone) {
        Logger.log('✅ JOB COMPLETED SUCCESSFULLY');
        // Final UI Notification? (Only if user is active, but this is async)
      }
    }
  } catch (e) {
    Logger.log('❌ JOB FAILED: ' + e.toString());
    // Don't clear job here so we can debug. Or maybe clear it to prevent infinite loops?
    // For now, keep it dirty.
  }
}

function scheduleNextRun() {
  ScriptApp.newTrigger('processShopeeJob')
    .timeBased()
    .after(1000) // 1 second
    .create();
}

/************ PHASE 1: FETCH ORDER LIST ************/
function executePhaseFetchList(job, startTime) {
  var chunks = splitDateRangeIntoChunks(job.timeFrom, job.timeTo);
  var buffer = [];
  
  // Resume from last cursor
  for (var i = job.listCursor; i < chunks.length; i++) {
    
    // Check timeout
    if (Date.now() - startTime > MAX_EXECUTION_TIME_MS) {
      // Flush buffer before pausing
      if (buffer.length > 0) flushListBufferToSheet(buffer);
      
      job.listCursor = i; // Save progress
      return job;
    }
    
    var chunk = chunks[i];
    Logger.log('📋 Fetching List Chunk ' + (i + 1) + '/' + chunks.length);
    
    // Fetch result
    var orders = getShopeeOrderListWithRetry(chunk.time_from, chunk.time_to, i + 1, chunks.length);
    
    if (orders && orders.length > 0) {
       var orderSns = orders.map(function(o) { return [o.order_sn]; });
       buffer = buffer.concat(orderSns);
       job.totalOrders += orders.length;
    }
    
    // Write every 5 chunks to keep memory safe but fast
    if (buffer.length > 0 && (i % 5 === 0 || i === chunks.length - 1)) {
       flushListBufferToSheet(buffer);
       buffer = []; // Clear buffer
    }
  }
  
  // Final flush just in case
  if (buffer.length > 0) flushListBufferToSheet(buffer);
  
  // If loop finishes, we are done with this phase
  job.state = 'FETCH_DETAILS';
  job.listCursor = 0; // Reset for next use (not needed but clean)
  Logger.log('✅ Phase 1 Complete. Collected ' + job.totalOrders + ' orders.');
  return job;
}

function flushListBufferToSheet(buffer) {
  if (!buffer || buffer.length === 0) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cacheSheet = ss.getSheetByName(CACHE_SHEET_NAME);
  if (cacheSheet) {
    cacheSheet.getRange(cacheSheet.getLastRow() + 1, 1, buffer.length, 1).setValues(buffer);
  }
}

/************ PHASE 2: FETCH ORDER DETAILS (PARALLEL) ************/
function executePhaseFetchDetails(job, startTime) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cacheSheet = ss.getSheetByName(CACHE_SHEET_NAME);
  
  if (!cacheSheet) {
    job.state = 'SORT_AND_CLEAN'; 
    return job;
  }
  
  var totalRows = cacheSheet.getLastRow();
  if (totalRows < 1) {
    Logger.log('⚠️ No orders found in cache. Skipping details.');
    job.state = 'SORT_AND_CLEAN';
    return job;
  }
  
  // Read all SNs
  var allSns = cacheSheet.getRange(1, 1, totalRows, 1).getValues().flat(); // 1D array
  
  // CONFIGURATION
  // Batch size for API = 50 (Shopee limit)
  // Concurrency = 10 (fetch 10 batches at once = 500 orders)
  var API_BATCH_SIZE = 50;
  var CONCURRENT_BATCHES = 4; // Reduced from 10 to 4 to prevent timeout (200 orders/block) 
  var PROCESSING_BLOCK_SIZE = API_BATCH_SIZE * CONCURRENT_BATCHES; // 500
  
  // Resume loop
  while (job.detailCursor < allSns.length) {
    
    // Check timeout with buffer
    if (Date.now() - startTime > MAX_EXECUTION_TIME_MS) {
      return job;
    }
    
    // 1. Prepare requests for parallel fetch
    var requests = [];
    var currentBlockEnd = Math.min(job.detailCursor + PROCESSING_BLOCK_SIZE, allSns.length);
    var blockSize = currentBlockEnd - job.detailCursor;
    
    Logger.log('🚀 Parallel Fetch: Orders ' + job.detailCursor + ' to ' + currentBlockEnd + ' (' + blockSize + ' orders)');
    
    // Split block into API batches of 50
    for (var i = job.detailCursor; i < currentBlockEnd; i += API_BATCH_SIZE) {
      var batchEnd = Math.min(i + API_BATCH_SIZE, currentBlockEnd);
      var chunkSns = allSns.slice(i, batchEnd);
      
      // Build request object (don't fetch yet)
      var req = buildShopeeOrderDetailRequest(chunkSns);
      requests.push(req);
    }
    
    // 2. Fetch All in Parallel
    var allDetails = [];
    try {
      if (requests.length > 0) {
        // fetchAll returns array of HTTPResponse
        var responses = UrlFetchApp.fetchAll(requests);
        
        responses.forEach(function(response, idx) {
          if (response.getResponseCode() === 200) {
            var data = JSON.parse(response.getContentText());
             if (data.response && data.response.order_list) {
               allDetails = allDetails.concat(data.response.order_list);
             }
          } else {
            Logger.log('❌ Request ' + idx + ' failed: ' + response.getResponseCode());
          }
        });
      }
    } catch (e) {
      Logger.log('❌ Parallel fetch failed: ' + e.toString());
      // Fallback: If parallel fails (e.g. rate limit), try sequential for this block? 
      // For now, we swallow and move on to keep reliable, or could throw to retry.
      // Let's retry gently in next run? No, just log distinct errors.
    }
    
    // 3. Write to Sheet
    if (allDetails.length > 0) {
        if (job.type === 'INCREMENTAL') {
           appendDetailsToTempSheet(allDetails);
        } else {
           appendDetailsToSheet(allDetails);
        }
        Logger.log('   ✅ Wrote ' + allDetails.length + ' details to ' + (job.type||'Main') + ' sheet');
    }
    
    job.detailCursor = currentBlockEnd; // Advance cursor
  }
  
  // Check if we processed everything
  if (job.detailCursor >= allSns.length) {
    job.state = 'SORT_AND_CLEAN';
    Logger.log('✅ Phase 2 Complete.');
  }
  
  return job;
}

/************ HELPER: Build Request Object for fetchAll ************/
function buildShopeeOrderDetailRequest(orderSnArray) {
  const PATH = '/api/v2/order/get_order_detail';
  const orderSnListStr = orderSnArray.join(',');
  const timestamp = Math.floor(Date.now() / 1000);
  const accessToken = getLatestAccessToken(); 
  
  const signBase = PARTNER_ID + PATH + timestamp + accessToken + SHOP_ID;
  const signatureBytes = Utilities.computeHmacSha256Signature(signBase, PARTNER_KEY);
  const sign = signatureBytes
    .map(b => ('0' + ((b < 0 ? b + 256 : b).toString(16))).slice(-2))
    .join('');

  const optionalFields = [
    'buyer_user_id', 'buyer_username', 'estimated_shipping_fee', 'recipient_address',
    'actual_shipping_fee', 'goods_to_declare', 'note', 'note_update_time', 'item_list',
    'pay_time', 'dropshipper', 'dropshipper_phone', 'split_up', 'buyer_cancel_reason',
    'cancel_by', 'cancel_reason', 'actual_shipping_fee_confirmed', 'buyer_cpf_id',
    'fulfillment_flag', 'pickup_done_time', 'package_list', 'shipping_carrier',
    'payment_method', 'total_amount', 'invoice_data', 'order_chargeable_weight_gram',
    'return_request_due_date', 'edt', 'payment_info', 'promotion_list'
  ].join(',');

  const params = {
    partner_id: PARTNER_ID,
    timestamp: timestamp,
    access_token: accessToken,
    shop_id: SHOP_ID,
    sign: sign,
    order_sn_list: orderSnListStr,
    request_order_status_pending: true,
    response_optional_fields: optionalFields
  };

  const query = Object.keys(params)
    .map(k => encodeURIComponent(k) + '=' + encodeURIComponent(params[k]))
    .join('&');

  const url = BASE_URL + PATH + '?' + query;
  
  // Return request object for fetchAll
  return {
    url: url,
    method: 'get',
    muteHttpExceptions: true
  };
}

/************ PHASE 3: SORT & CLEAN (MERGE IF INCREMENTAL) ************/
function executePhaseSortAndClean(job) {
  Logger.log('🧹 Phase 3: sort and clean...');
  
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Shopee Order Details');
  
  if (job.type === 'INCREMENTAL') {
    Logger.log('🔄 INCREMENTAL MODE: Merging temp data into main sheet...');
    mergeIncrementalData(ss, sheet, job);
  } else {
    // FULL MODE: Just sort
    sortShopeeSheet(sheet);
  }
  
  formatDateTimeColumns(sheet);
  saveShopeeLastSyncTime(); // Update sync time on completion
  
  // ✅ SET READY STATUS
  setSyncStatus('READY');

  // Cleanup
  clearJob();
  
  // Remove trigger
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'processShopeeJob') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  SpreadsheetApp.getActiveSpreadsheet().toast('Fetch Complete!', 'Shopee API');
}

/************ HELPER: Append to Temp Sheet (Incremental) ************/
function appendDetailsToTempSheet(details) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(INC_TEMP_SHEET);
  if (!sheet) return;
  
  var rows = [];
  details.forEach(function(order) {
    rows = rows.concat(convertOrderToRows(order));
  });
  
  if (rows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  }
}

/************ HELPER: Merge Temp Data into Main Sheet (TAIL MERGE OPTIMIZATION) ************/
function mergeIncrementalData(ss, mainSheet, job) {
  var tempSheet = ss.getSheetByName(INC_TEMP_SHEET);
  if (!tempSheet || tempSheet.getLastRow() === 0) {
    Logger.log('ℹ️ No incremental data to merge');
    return;
  }
  
  // 1. Read all new rows
  var newRows = tempSheet.getDataRange().getValues();
  Logger.log('📥 Reading ' + newRows.length + ' new rows from temp sheet');
  
  // ✅ DEDUPLICATION: Remove duplicate rows from temp sheet
  // ⚠️ CRITICAL: Each ORDER can have MULTIPLE ITEMS (each item = 1 row)
  // We must deduplicate by ORDER_SN + ITEM_ID, NOT just ORDER_SN!
  var seenRows = {};
  var deduplicatedRows = [];
  
  // Process in reverse to keep last occurrence (most recent)
  for (var i = newRows.length - 1; i >= 0; i--) {
    var orderSn = newRows[i][0];   // Column A (index 0): order_sn
    var itemId = newRows[i][9];    // Column J (index 9): item_id (was 11)
    var modelId = newRows[i][12];  // Column M (index 12): model_id (was 14)
    
    // Create composite key: order_sn + item_id + model_id
    var rowKey = orderSn + '|' + itemId + '|' + modelId;
    
    if (!seenRows[rowKey]) {
      seenRows[rowKey] = true;
      deduplicatedRows.unshift(newRows[i]); // Add to front to maintain order
    } else {
      Logger.log('⚠️ Duplicate row found: ' + orderSn + ' (Item: ' + itemId + ')');
    }
  }
  
  if (deduplicatedRows.length < newRows.length) {
    Logger.log('🔄 Deduplicated: ' + newRows.length + ' → ' + deduplicatedRows.length + ' rows');
  }
  
  newRows = deduplicatedRows; // Use deduplicated data
  
  var lastRow = mainSheet.getLastRow();
  var headers = mainSheet.getRange(1, 1, 1, mainSheet.getLastColumn()).getValues()[0];
  var targetWidth = headers.length; // Now 48 columns (was 63)
  
  // ✅ FIX: Normalize newRows width (handle trailing empty columns truncated by getDataRange)
  newRows = newRows.map(function(row) {
    while (row.length < targetWidth) {
      row.push(''); // Pad missing columns
    }
    return row;
  });
  
  // 2. Identify Start Row for Merge (Optimization)
  // We only need to load orders created AFTER job.timeFrom (Sync Start Date)
  // Because older orders won't be in the update list anyway.
  
  var startRow = 2; // Default to top
  var cutoffTime = job.timeFrom; // Unix timestamp
  
  if (lastRow > 1 && cutoffTime) {
    // Read only Column C (create_time Unix) to find cut-off
    // This is much faster than reading all columns
    var timeColumn = mainSheet.getRange(2, 3, lastRow - 1, 1).getValues(); // Column 3
    
    // Find first row where create_time >= cutoffTime
    // Assuming sheet is roughly sorted, but we verify linearly to be safe
    // Optimization: If sorted, we could binary search, but linear scan of 1 column is fast enough for <50k rows
    
    for (var i = 0; i < timeColumn.length; i++) {
      var t = timeColumn[i][0];
      if (t >= cutoffTime) {
        startRow = i + 2; // +2 because index is 0-based and data starts at row 2
        break;
      }
    }
    
    // Safety buffer: Go back 50 rows just in case of slight disorder
    startRow = Math.max(2, startRow - 50);
  }
  
  Logger.log('🎯 Tail Merge Optimization: Reading from Row ' + startRow + ' to ' + lastRow);
  
  // 3. Read ONLY the relevant tail section
  var rowsToProcess = [];
  if (lastRow >= startRow) {
    rowsToProcess = mainSheet.getRange(startRow, 1, lastRow - startRow + 1, mainSheet.getLastColumn()).getValues();
  }
  
  Logger.log('📥 Loaded ' + rowsToProcess.length + ' existing rows for merging');
  
  // 4. Map existing by OrderSN
  var snMap = {};
  rowsToProcess.forEach(function(row, index) {
    var sn = row[0];
    if (!snMap[sn]) snMap[sn] = [];
    snMap[sn].push(index);
  });
  
  // 5. Upsert Logic
  var rowsToAdd = [];
  var indicesToRemove = []; // Indices relative to rowsToProcess
  
  newRows.forEach(function(newRow) {
    var sn = newRow[0];
    if (snMap[sn]) {
       // Update: Mark old rows for removal
       snMap[sn].forEach(function(idx) { indicesToRemove.push(idx); });
       // Add new row
       rowsToAdd.push(newRow);
    } else {
       // Insert: Add new row
       rowsToAdd.push(newRow);
    }
  });
  
  // 6. Reconstruct Tail Array
  var keptRows = rowsToProcess.filter(function(r, i) {
    return indicesToRemove.indexOf(i) === -1;
  });
  
  var finalTailRows = keptRows.concat(rowsToAdd);
  
  // 7. Sort Tail (In-Memory)
  // 7. Sort Tail (In-Memory) based on create_time (Unix) - Column C (index 2)
  finalTailRows.sort(function(a, b) {
     var timeA = a[2]; // Index 2 = create_time (Unix)
     var timeB = b[2];
     return timeA - timeB;
  });
  
  // 8. Write Back Tail
  // Clear the exact range we read from + any extra space we might need or leftover space
  // Actually, we should clear from startRow to the END of the sheet to avoid debris
  if (lastRow >= startRow) {
    mainSheet.getRange(startRow, 1, lastRow - startRow + 1, mainSheet.getLastColumn()).clearContent();
  }
  
  if (finalTailRows.length > 0) {
    mainSheet.getRange(startRow, 1, finalTailRows.length, finalTailRows[0].length).setValues(finalTailRows);
  }
  
  Logger.log('✅ Merged ' + newRows.length + ' updates. Tail starting at row ' + startRow + ' updated.');
  
  // Cleanup temp sheet
  ss.deleteSheet(tempSheet);
}

/************ HELPER: Append Details to Sheet ************/
function appendDetailsToSheet(details) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Shopee Order Details');
  
  if (!sheet) return;
  
  var rows = [];
  details.forEach(function(order) {
    rows = rows.concat(convertOrderToRows(order));
  });
  
  if (rows.length > 0) {
    var lastRow = sheet.getLastRow();
    // If lastRow is 0, it means no headers. Write headers first!
    if (lastRow === 0) {
      writeOrderDetailsToSheet([], false); // Initialize headers
      lastRow = 1;
    }
    sheet.getRange(lastRow + 1, 1, rows.length, rows[0].length).setValues(rows);
  }
}

/************ DEPRECATED: OLD FETCH ************/
// fetchShopeeOrdersWithChunking has been replaced by processShopeeJob
// Keeping this function name empty or redirecting is unsafe if args differ.
// Removing original block completely.

/************ 🆕 INCREMENTAL SYNC: Only fetch updated orders ************/
function syncIncrementalShopeeOrders() {
  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(10000)) {
      Logger.log('⚠️ Another instance is running');
      if (!isTriggeredByTimer()) {
         SpreadsheetApp.getUi().alert('⚠️ Already Running', 'Another sync is in progress', SpreadsheetApp.getUi().ButtonSet.OK);
      }
      return;
    }
  } catch (e) {
    Logger.log('❌ Lock error: ' + e);
    return;
  }

  try {
    // 1. Get Max Date from Sheet
    var maxCreateTimeInSheet = getMaxCreateTimeFromSheet();
    
    if (!maxCreateTimeInSheet) {
      Logger.log('⚠️ Cannot read max create_time from sheet. Please run full fetch first.');
      if (!isTriggeredByTimer()) {
        SpreadsheetApp.getUi().alert(
          '⚠️ No Data in Sheet',
          'Please run "Fetch Order Details" first to create initial data.',
          SpreadsheetApp.getUi().ButtonSet.OK
        );
      }
      return;
    }
    
    // 2. Calculate Window: (max_date - 60 days) to NOW
    var BUFFER_DAYS = 60;
    var bufferSeconds = BUFFER_DAYS * 24 * 60 * 60;
    var timeFrom = maxCreateTimeInSheet - bufferSeconds;
    var timeTo = Math.floor(Date.now() / 1000);
    
    var fromDate = new Date(timeFrom * 1000);
    var toDate = new Date(timeTo * 1000);
    
    Logger.log('🚀 Starting Incremental Sync');
    Logger.log('📅 Window: ' + fromDate + ' to ' + toDate);
    
    // 3. Start Job in INCREMENTAL mode
    // This delegates all complexities (resume, timeouts, parallel fetch) to the Job Manager
    startManualFetchJob(fromDate, toDate, 'INCREMENTAL');
    
  } catch (error) {
    Logger.log('❌ Sync Start Failed: ' + error.toString());
  } finally {
    lock.releaseLock();
  }
}

/************ 🆕 AUTO SYNC: Setup dialog ************/
function setupShopeeAutoSync() {
  var ui = SpreadsheetApp.getUi();
  
  var typeResponse = ui.prompt(
    '⏰ Shopee - Setup Auto Sync',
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
    '⏰ Shopee - Setup Auto Sync',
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
    var message = createShopeeAutoSyncTrigger(type, value);
    ui.alert('✅ Success!', message, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('❌ Error', 'Failed to create trigger: ' + error.toString(), ui.ButtonSet.OK);
  }
}


/************ 🆕 AUTO SYNC: Create trigger ************/
function createShopeeAutoSyncTrigger(type, value) {
  var triggers = ScriptApp.getProjectTriggers();
  var removedCount = 0;
  
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'syncIncrementalShopeeOrders') {
      ScriptApp.deleteTrigger(trigger);
      removedCount++;
    }
  });
  
  if (removedCount > 0) {
    Logger.log('🗑️ Removed ' + removedCount + ' old Shopee sync trigger(s)');
  }
  
  var trigger;
  var message;
  
  if (type === 'minutes') {
    trigger = ScriptApp.newTrigger('syncIncrementalShopeeOrders')
      .timeBased()
      .everyMinutes(value)
      .create();
    message = 'Shopee syncs every ' + value + ' minute(s)\nStarts from now.';
    
  } else if (type === 'hours') {
    trigger = ScriptApp.newTrigger('syncIncrementalShopeeOrders')
      .timeBased()
      .everyHours(value)
      .create();
    message = 'Shopee syncs every ' + value + ' hour(s)\nStarts from now.';
    
  } else if (type === 'days') {
    trigger = ScriptApp.newTrigger('syncIncrementalShopeeOrders')
      .timeBased()
      .everyDays(value)
      .atHour(2)
      .create();
    message = 'Shopee syncs every ' + value + ' day(s)\nRuns at 2:00 AM.';
  } else {
    throw new Error('Invalid trigger type: ' + type);
  }
  
  Logger.log('✅ Shopee auto sync trigger created: ' + type + ' = ' + value);
  
  return message;
}


/************ 🆕 AUTO SYNC: Remove trigger ************/
function removeShopeeAutoSync() {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'syncIncrementalShopeeOrders') {
      ScriptApp.deleteTrigger(trigger);
      removed++;
    }
  });
  
  Logger.log('🗑️ Removed ' + removed + ' Shopee auto sync triggers');
  
  SpreadsheetApp.getUi().alert(
    '✅ Auto Sync Disabled',
    'Removed ' + removed + ' Shopee auto sync trigger(s)',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}


/************ 🆕 CLEAR: Clear all Shopee data ************/
function clearShopeeAllData() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.alert(
    '⚠️ Confirm - Shopee',
    'This will clear:\n- Last sync time\n- All auto sync triggers\n\nContinue?',
    ui.ButtonSet.YES_NO
  );
  
  if (response === ui.Button.YES) {
    var props = PropertiesService.getScriptProperties();
    props.deleteProperty(PROPERTY_PREFIX + 'lastSyncTime');
    props.deleteProperty(PROPERTY_PREFIX + 'customFromTime');
    props.deleteProperty(PROPERTY_PREFIX + 'customToTime');
    
    removeShopeeAutoSync();
    
    ui.alert('✅ Cleared', 'All Shopee sync data and triggers have been cleared.', ui.ButtonSet.OK);
  }
}

/************ 🆕 VIEW: Display current access_token ************/
function viewCurrentAccessToken() {
  var ui = SpreadsheetApp.getUi();
  
  try {
    var accessToken = getLatestAccessToken();
    
    // Get timestamp info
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
    
    var expireIn = values[latestRow][5] || 'N/A'; // Column F
    var expireInVN = values[latestRow][6] || 'N/A'; // Column G
    
    var maskedToken = accessToken.substring(0, 8) + '...' + accessToken.substring(accessToken.length - 8);
    
    ui.alert(
      '🔑 Current Access Token',
      'Token (masked): ' + maskedToken + '\n\n' +
      'Full token: ' + accessToken + '\n\n' +
      'Fetched from: ' + latestTimestamp + '\n' +
      'Expires in: ' + expireIn + ' seconds\n' +
      'Expires at: ' + expireInVN + '\n\n' +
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
      if (trigger.getHandlerFunction() === 'syncIncrementalShopeeOrders') {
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
        'ℹ️  No Auto Sync Triggers',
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

/************ UI: Date range selection popup ************/
function showShopeeDateRangeDialog() {
  var ui = SpreadsheetApp.getUi();
  
  var response = ui.alert(
    '📅 Shopee - Select Date Range',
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
      
      saveShopeeeDateRange(fromDate, toDate);
      
      // ✅ Use new robust manual job starter
      startManualFetchJob(fromDate, toDate);
      return; // Exit
      
    } else {
      ui.alert('❌ Invalid choice');
      return;
    }
    
  } else if (response == ui.Button.NO) {
    daysAgo = 15;
  } else {
    // Cancel or Close
    return;
  }
  
  var toDate = new Date();
  var fromDate = new Date();
  fromDate.setDate(toDate.getDate() - daysAgo);
  
  saveShopeeeDateRange(fromDate, toDate);
  
  // ✅ Use new robust manual job starter
  startManualFetchJob(fromDate, toDate);
}


/************ MENU ************/
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  
  ui.createMenu('🛒 Shopee API')
    .addItem('📥 Fetch Order Details', 'showShopeeDateRangeDialog')
    .addSeparator()
    .addItem('🔄 Sync Updated Orders', 'syncIncrementalShopeeOrders')
    .addSeparator()
    .addItem('⏰ Enable Auto Sync', 'setupShopeeAutoSync')
    .addItem('⏹️ Disable Auto Sync', 'removeShopeeAutoSync')
    .addItem('👁️ View Auto Sync', 'viewAutoSyncTriggers')
    .addSeparator()
    .addItem('🔑 View Access Token', 'viewCurrentAccessToken')
    .addSeparator()
    .addItem('⚙️ View Logs', 'showLogs')
    .addItem('🗑️ Clear All Data', 'clearShopeeAllData')
    .addToUi();
}

function showLogs() {
  var ui = SpreadsheetApp.getUi();
  ui.alert(
    '📋 View Logs',
    'Go to: Extensions → Apps Script → Execution log',
    ui.ButtonSet.OK
  );
}

function setSyncStatus(status) {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sheetName = "Sync Processing Status";
        var sheet = ss.getSheetByName(sheetName);
        if (!sheet) {
            sheet = ss.insertSheet(sheetName);
            sheet.getRange("A1").setValue("Status");
            sheet.hideSheet();
        }
        sheet.getRange("A2").setValue(status);
        SpreadsheetApp.flush();
    } catch (e) {}
}
