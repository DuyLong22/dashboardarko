/************ CẤU HÌNH ************/
var APP_KEY = '6icoqpi3murfg';
var APP_SECRET = '98aa9b06cfe35b217ab124f72166dd98c853dbf4';
var BASE_URL = 'https://open-api.tiktokglobalshop.com';

/************ CONSTANTS FOR ROBUSTNESS ************/
var MAX_EXECUTION_TIME = 300000; // 5 minutes (safety buffer for 6 min limit)
var PROPERTY_PREFIX = 'TIKTOK_TX_';
var AUTO_RESUME_TRIGGER_NAME = 'autoResumeTransactions';


/**
 * Tự động tạo Menu khi mở Sheet
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('🎵 TikTok Transactions')
    .addItem('🚀 Mở Sidebar kéo giao dịch', 'showTransactionsSidebar')
    .addSeparator()
    .addItem('⏰ Cài đặt Auto-Sync (Tùy chọn thời gian)', 'setupAutoSync')
    .addItem('🛑 Tắt Auto-Sync', 'removeAutoSync')
    .addSeparator()
    .addItem('⚡ Chạy Auto-Sync ngay lập tức', 'manualTriggerAutoSync')
    .addSeparator()
    .addItem('🔑 Cấp quyền Script (Chạy 1 lần)', 'authorizeScriptPermissions')
    .addToUi();
}

/**
 * Trigger thủ công cho Auto-Sync (chạy ngay lập tức)
 */
function manualTriggerAutoSync() {
  var ui = SpreadsheetApp.getUi();
  var result = ui.alert(
    'Xác nhận chạy Auto-Sync',
    'Bạn có muốn kích hoạt quy trình Auto-Sync ngay lập tức cho tất cả các sheet đang Active không?',
    ui.ButtonSet.YES_NO
  );

  if (result == ui.Button.YES) {
    try {
      SpreadsheetApp.getActiveSpreadsheet().toast('⏳ Đang chạy Auto-Sync... Vui lòng đợi.', 'System');
      var resultMsg = autoSyncTransactions(); // Logic trigger
      
      // Nếu hàm trả về chuỗi thông báo (ví dụ 'Sync Completed' hoặc thông tin resume)
      var msg = resultMsg || '✅ Auto-Sync đã hoàn tất quy trình kiểm tra và đồng bộ.';
      ui.alert(msg);
    } catch (e) {
      ui.alert('❌ Lỗi: ' + e.toString());
    }
  }
}

/**
 * Mở Sidebar UI
 */
function showTransactionsSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('sidebar')
    .setTitle('TikTok Transactions Fetcher')
    .setWidth(350);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Hàm chính xử lý request từ Sidebar (hoặc Trigger Auto-Resume)
 * Sử dụng kiến trúc Chunk-Based (30 ngày/chunk) để tránh tràn bộ nhớ.
 * @param {Object} config - Config từ sidebar
 * @param {boolean} isResume - True nếu được gọi từ Trigger
 */
function processSidebarRequest(config, isResume) {
  var startTime = Date.now();
  var lock = LockService.getScriptLock();
  
  if (!lock.tryLock(10000)) {
    return '⚠️ Script is already running. Please wait.'; 
  }

  try {
    // 1. RECOVER STATE (cho Auto-Resume)
    var startDate, endDate, sheetName;
    var startChunkIndex = 0;
    var startOffsetInChunk = 0;
    var savedChunks = null;
    var isResuming = false;
    var totalProcessedCount = 0;
    var settledCount = 0;
    var pendingCount = 0;
    var progress = null;

    if (isResume) {
      progress = getProgress();
      if (progress && progress.startDate) {
        startDate = progress.startDate;
        endDate = progress.endDate;
        sheetName = progress.sheetName;
        startChunkIndex = progress.currentChunkIndex || 0;
        startOffsetInChunk = progress.currentIndex || 0;
        savedChunks = progress.chunks || null;
        totalProcessedCount = progress.grandTotalProcessed || 0;
        settledCount = progress.settledCount || 0;
        pendingCount = progress.pendingCount || 0;
        isResuming = true;
        Logger.log('� STATE RECOVERED: Resuming at Chunk ' + (startChunkIndex + 1) + ', Offset ' + startOffsetInChunk);
      } else {
        Logger.log('⚠️ Resume requested but no progress found. Stopping.');
        return '⚠️ Resume failed: No progress found.';
      }
    } else {
      // Fresh start
      startDate = config.startDate;
      endDate = config.endDate;
      sheetName = config.sheetName || 'TikTok Transactions';
      clearProgress();
    }

    // 2. Chuyển đổi ngày sang Unix Timestamp
    var fromTime = Math.floor(new Date(startDate + 'T00:00:00').getTime() / 1000);
    var toTime = Math.floor(new Date(endDate + 'T23:59:59').getTime() / 1000);

    if (!isResuming) Logger.log('🚀 Bắt đầu kéo dữ liệu từ ' + startDate + ' đến ' + endDate);

    // 3. Lấy Shop Cipher
    var shopCipher = getFirstShopCipher();

    // 4. CHUNK ORCHESTRATION: Chia date range thành chunks 30 ngày
    var chunks = savedChunks || splitDateRangeIntoChunks(fromTime, toTime);
    Logger.log('📅 Total chunks (30-day batches): ' + chunks.length);

    var hasHeaders = isResuming; // If resuming, headers already exist

    // MAIN CHUNK LOOP
    for (var c = startChunkIndex; c < chunks.length; c++) {
      var chunk = chunks[c];
      var chunkStartIndex = (c === startChunkIndex) ? startOffsetInChunk : 0;

      Logger.log('\n📦 PROCESSING CHUNK ' + (c + 1) + '/' + chunks.length 
        + ' (' + new Date(chunk.from * 1000).toLocaleDateString('vi-VN') 
        + ' - ' + new Date(chunk.to * 1000).toLocaleDateString('vi-VN') + ')');

      // STEP A: Fetch orders CHỈ CHO CHUNK NÀY (nhẹ, nhanh)
      var ordersList = getAllOrderIdsInRange(shopCipher, chunk.from, chunk.to);
      Logger.log('   � Tìm thấy ' + ordersList.length + ' đơn trong chunk này.');

      if (ordersList.length === 0) {
        Logger.log('   ⏭️ Chunk trống, bỏ qua.');
        continue;
      }

      // Sort by create_time ASC
      ordersList.sort(function(a, b) { return a.create_time - b.create_time; });

      // STEP B: Process orders in this chunk — PARALLEL BATCH MODE
      var batchRows = [];
      var FETCH_BATCH_SIZE = 10; // Số đơn gửi song song mỗi lần (fetchAll)
      var WRITE_BATCH_SIZE = 100; // Ghi sheet sau mỗi N đơn đã xử lý

      for (var i = chunkStartIndex; i < ordersList.length; i += FETCH_BATCH_SIZE) {
        // Time Guard — kiểm tra trước mỗi batch
        if (checkExecutionTime(startTime).shouldStop) {
          // Flush trước khi timeout
          if (batchRows.length > 0) {
            if (!hasHeaders) {
              writeTransactionsToSheet(sheetName, batchRows);
              hasHeaders = true;
            } else {
              appendTransactionsToSheet(sheetName, batchRows);
            }
            batchRows = [];
          }

          Logger.log('⏳ Time Limit at Chunk ' + (c + 1) + ', Index ' + i + '. Saving...');
          saveProgress(sheetName, startDate, endDate, i, settledCount, pendingCount, chunks, c, totalProcessedCount);
          createAutoResumeTrigger();
          return '⏳ Đang xử lý (' + totalProcessedCount + '+ đơn). Tự động resume sau 5s...';
        }

        // Lấy batch hiện tại (tối đa FETCH_BATCH_SIZE đơn)
        var batchEnd = Math.min(i + FETCH_BATCH_SIZE, ordersList.length);
        var currentBatch = ordersList.slice(i, batchEnd);

        Logger.log('� Batch [' + (i + 1) + '-' + batchEnd + '/' + ordersList.length + '] Chunk ' + (c + 1) + ' — fetchAll(' + currentBatch.length + ' orders)');

        try {
          var fetchedRows = fetchTransactionsBatch(shopCipher, currentBatch);
          if (fetchedRows.length > 0) {
            settledCount += currentBatch.length;
            batchRows = batchRows.concat(fetchedRows);
          }
        } catch (err) {
          Logger.log('❌ Batch error (Chunk ' + (c + 1) + ', i=' + i + '): ' + err.toString());
        }

        // Sleep giữa các batch (không phải từng đơn)
        Utilities.sleep(300);

        // Ghi sheet sau mỗi WRITE_BATCH_SIZE đơn đã xử lý
        if (batchRows.length >= WRITE_BATCH_SIZE) {
          Logger.log('💾 Writing ' + batchRows.length + ' rows...');
          if (!hasHeaders) {
            writeTransactionsToSheet(sheetName, batchRows);
            hasHeaders = true;
          } else {
            appendTransactionsToSheet(sheetName, batchRows);
          }
          batchRows = [];
          SpreadsheetApp.flush();
        }
      }

      // Write remaining rows của chunk này
      if (batchRows.length > 0) {
        if (!hasHeaders) {
          writeTransactionsToSheet(sheetName, batchRows);
          hasHeaders = true;
        } else {
          appendTransactionsToSheet(sheetName, batchRows);
        }
        batchRows = [];
      }

      totalProcessedCount += ordersList.length;
      Logger.log('   ✅ Chunk ' + (c + 1) + ' hoàn tất. Tổng cộng: ' + totalProcessedCount + ' đơn.');
    } // END CHUNK LOOP


    // Finalizing
    sortTransactionSheet(sheetName);
    
    var configObj = {
      startDate: startDate,
      endDate: endDate,
      lastSync: toTime,
      lastMessage: '✅ Manual: ' + totalProcessedCount + ' orders (Completed)'
    };
    setSheetConfig(sheetName, configObj);
    
    clearProgress();
    removeAutoResumeTrigger();
    Logger.log('\n🏁 HOÀN TẤT: Tổng ' + totalProcessedCount + ' đơn hàng cho sheet: ' + sheetName);
    return '✅ Đã kéo thành công ' + totalProcessedCount + ' đơn hàng cho sheet: ' + sheetName;

  } catch (e) {
    Logger.log('❌ Lỗi: ' + e.toString());
    updateHealthCheck(sheetName || 'TikTok Transactions', 'Error: ' + e.toString());
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Helper to append rows (for Resume mode)
 */
function appendTransactionsToSheet(sheetName, transactions) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return;

  // Reuse writing logic but get headers from sheet or standard
  // To stay consistent with writeTransactionsToSheet, we construct rows based on headers present in sheet
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  var rows = transactions.map(function(tx) {
    return headers.map(function(h) {
      return tx[h] === undefined ? '' : tx[h];
    });
  });
  
  if (rows.length > 0) {
    var startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rows.length, headers.length).setValues(rows);
    
    // Apply date format cho các cột VN time
    applyDateFormatToVNColumns(sheet, headers, startRow, rows.length);
  }
}

/**
 * Lấy tất cả Order ID trong khoảng thời gian (sử dụng API Search Orders)
 */
/**
 * Lấy tất cả Order ID trong khoảng thời gian (sử dụng API Search Orders)
 * @param {string} timeField - 'create_time' (default) hoặc 'update_time'
 */
function getAllOrderIdsInRange(shopCipher, fromTime, toTime, timeField) {
  timeField = timeField || 'create_time';
  var ordersList = [];
  var nextPageToken = '';
  var hasMore = true;

  while (hasMore) {
    var timestamp = Math.floor(Date.now() / 1000);
    var queryParams = {
      app_key: APP_KEY,
      timestamp: timestamp,
      page_size: 100,
      shop_cipher: shopCipher
    };
    if (nextPageToken) queryParams.page_token = nextPageToken;

    var path = '/order/202309/orders/search';
    var bodyObj = {};
    
    // Support auto-sync by using update_time if specified
    if (timeField === 'update_time') {
      bodyObj.update_time_ge = fromTime;
      bodyObj.update_time_lt = toTime;
    } else {
      // Default: create_time (Manual fetch)
      bodyObj.create_time_ge = fromTime;
      bodyObj.create_time_lt = toTime;
    }

    var sign = generateSign(APP_SECRET, BASE_URL, path, queryParams, bodyObj, 'application/json');
    queryParams.sign = sign;

    var queryStr = Object.keys(queryParams).map(function(k) {
      return encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]);
    }).join('&');
    
    var url = BASE_URL + path + '?' + queryStr;
    var options = {
      method: 'post',
      headers: {
        'content-type': 'application/json',
        'x-tts-access-token': getCachedAccessToken()
      },
      payload: JSON.stringify(bodyObj),
      muteHttpExceptions: true
    };

    var json = apiCallWithRetry(function() {
      var res = UrlFetchApp.fetch(url, options);
      return JSON.parse(res.getContentText());
    });

    if (json.code !== 0) throw new Error('Search Orders failed: ' + json.message);

    var orders = json.data.orders || [];
    orders.forEach(function(o) {
      if (o.id) {
        ordersList.push({
          id: o.id,
          status: o.status,
          create_time: o.create_time,
          update_time: o.update_time
        });
      }
    });

    nextPageToken = json.data.next_page_token || '';
    hasMore = !!nextPageToken;
    if (hasMore) {
      // Sleep between pages to avoid rate limits
      Utilities.sleep(200);
    }
  }

  return ordersList;
}

/**
 * Gọi API Get Transactions by Order
 * Endpoint: /finance/202501/orders/{order_id}/statement_transactions
 */
function fetchTransactionsByOrder(shopCipher, orderObj) {
  var orderId = orderObj.id;
  var timestamp = Math.floor(Date.now() / 1000);
  var path = '/finance/202501/orders/' + orderId + '/statement_transactions';
  
  var queryParams = {
    app_key: APP_KEY,
    timestamp: timestamp,
    shop_cipher: shopCipher
  };

  var sign = generateSign(APP_SECRET, BASE_URL, path, queryParams, null, 'application/json');
  queryParams.sign = sign;

  var queryStr = Object.keys(queryParams).map(function(k) {
    return encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]);
  }).join('&');

  var url = BASE_URL + path + '?' + queryStr;
  var options = {
    method: 'get',
    headers: {
      'content-type': 'application/json',
      'x-tts-access-token': getCachedAccessToken()
    },
    muteHttpExceptions: true
  };

  var json = apiCallWithRetry(function() {
    var res = UrlFetchApp.fetch(url, options);
    return JSON.parse(res.getContentText());
  });

  if (json.code !== 0) {
    Logger.log('⚠️ Warning: Could not fetch transactions for Order ' + orderId + ': ' + json.message);
    return null;
  }

  var data = json.data || {};
  var skuTransactions = data.sku_transactions || [];

  var rawCreateTime = data.order_create_time || orderObj.create_time;
  var rawUpdateTime = orderObj.update_time;

  var rootInfo = {
    order_id: data.order_id || orderId,
    status: orderObj.status,
    order_create_time: rawCreateTime,
    'order_create_time (VN)': unixToVN(rawCreateTime),
    update_time: rawUpdateTime,
    'update_time (VN)': unixToVN(rawUpdateTime),
    currency: data.currency,
    root_revenue: data.revenue_amount,
    root_fee_tax: data.fee_and_tax_amount,
    root_shipping: data.shipping_cost_amount,
    root_settlement: data.settlement_amount
  };
  
  if (skuTransactions.length === 0) {
    // Đơn chưa có sku_transactions (chưa settled) → bỏ qua, không ghi vào sheet
    Logger.log('   ⏭️ Order ' + orderId + ' chưa có transactions (Status: ' + orderObj.status + ') → Skip.');
    return null;
  }

  // Đơn đã settled: Làm phẳng từng SKU transaction và trộn với rootInfo
  return skuTransactions.map(function(skuTx) {
    var flattenedSku = flattenObject(skuTx, '');
    // Merge với rootInfo
    for (var key in rootInfo) {
      flattenedSku[key] = rootInfo[key];
    }
    return flattenedSku; // ✅ FIX: return result to .map()
  });
}

/**
 * Build request object for a single order's transactions (NO fetch yet)
 * Used by fetchTransactionsBatch for parallel execution
 */
function buildTransactionRequest(shopCipher, orderObj) {
  var orderId = orderObj.id;
  var timestamp = Math.floor(Date.now() / 1000);
  var path = '/finance/202501/orders/' + orderId + '/statement_transactions';

  var queryParams = {
    app_key: APP_KEY,
    timestamp: timestamp,
    shop_cipher: shopCipher
  };

  var sign = generateSign(APP_SECRET, BASE_URL, path, queryParams, null, 'application/json');
  queryParams.sign = sign;

  var queryStr = Object.keys(queryParams).map(function(k) {
    return encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]);
  }).join('&');

  return {
    url: BASE_URL + path + '?' + queryStr,
    method: 'get',
    headers: {
      'content-type': 'application/json',
      'x-tts-access-token': getCachedAccessToken()
    },
    muteHttpExceptions: true
  };
}

/**
 * 🚀 PARALLEL BATCH: Gửi N requests cùng lúc bằng UrlFetchApp.fetchAll()
 * Nhanh hơn ~8-10x so với gọi tuần tự từng đơn.
 * @param {string} shopCipher
 * @param {Array}  ordersList - mảng order objects (mỗi batch 10 đơn)
 * @returns {Array} mảng transaction rows đã parse sẵn
 */
function fetchTransactionsBatch(shopCipher, ordersList) {
  if (!ordersList || ordersList.length === 0) return [];

  // Build tất cả requests
  var requests = ordersList.map(function(orderObj) {
    return buildTransactionRequest(shopCipher, orderObj);
  });

  var batchRows = [];

  try {
    // Gửi tất cả song song
    var responses = UrlFetchApp.fetchAll(requests);

    responses.forEach(function(response, idx) {
      try {
        var json = JSON.parse(response.getContentText());
        var orderObj = ordersList[idx];

        if (json.code !== 0) {
          Logger.log('   ⚠️ Order ' + orderObj.id + ' API error: ' + json.message);
          return;
        }

        var data = json.data || {};
        var skuTransactions = data.sku_transactions || [];

        if (skuTransactions.length === 0) {
          Logger.log('   ⏭️ Order ' + orderObj.id + ' chưa có transactions → Skip.');
          return;
        }

        var rawCreateTime = data.order_create_time || orderObj.create_time;
        var rawUpdateTime = orderObj.update_time;

        var rootInfo = {
          order_id: data.order_id || orderObj.id,
          status: orderObj.status,
          order_create_time: rawCreateTime,
          'order_create_time (VN)': unixToVN(rawCreateTime),
          update_time: rawUpdateTime,
          'update_time (VN)': unixToVN(rawUpdateTime),
          currency: data.currency,
          root_revenue: data.revenue_amount,
          root_fee_tax: data.fee_and_tax_amount,
          root_shipping: data.shipping_cost_amount,
          root_settlement: data.settlement_amount
        };

        var rows = skuTransactions.map(function(skuTx) {
          var flattenedSku = flattenObject(skuTx, '');
          for (var key in rootInfo) {
            flattenedSku[key] = rootInfo[key];
          }
          return flattenedSku;
        });

        batchRows = batchRows.concat(rows);

      } catch (parseErr) {
        Logger.log('   ❌ Parse error for order index ' + idx + ': ' + parseErr.toString());
      }
    });

  } catch (fetchErr) {
    Logger.log('❌ fetchAll error: ' + fetchErr.toString());
    // Fallback: nếu fetchAll thất bại, gọi tuần tự từng đơn
    Logger.log('   ↩️ Falling back to sequential fetch for this batch...');
    ordersList.forEach(function(orderObj) {
      try {
        var txs = fetchTransactionsByOrder(shopCipher, orderObj);
        if (txs && txs.length > 0) batchRows = batchRows.concat(txs);
      } catch (e) {
        Logger.log('   ❌ Sequential fallback error: ' + e.toString());
      }
    });
  }

  return batchRows;
}

/**
 * Hàm trợ giúp làm phẳng Object lồng nhau (e.g. revenue_breakdown.subtotal -> revenue_breakdown_subtotal)
 */
function flattenObject(obj, prefix) {
  var result = {};
  for (var key in obj) {
    var newKey = prefix ? prefix + '_' + key : key;
    if (obj[key] !== null && typeof obj[key] === 'object' && !Array.isArray(obj[key])) {
      var flat = flattenObject(obj[key], newKey);
      for (var fKey in flat) {
        result[fKey] = flat[fKey];
      }
    } else {
      result[newKey] = Array.isArray(obj[key]) ? JSON.stringify(obj[key]) : obj[key];
    }
  }
  return result;
}

/**
 * Chuyển Unix timestamp (giây) sang Date object.
 * Google Sheets sẽ tự hiển thị theo timezone của spreadsheet (VN = UTC+7).
 * Format dd/mm/yyyy hh:mm:ss được apply riêng qua setNumberFormat().
 */
function unixToVN(unixTimestamp) {
  if (!unixTimestamp || unixTimestamp === 0) return '';
  return new Date(Number(unixTimestamp) * 1000);
}

/**
 * Apply date format dd/mm/yyyy hh:mm:ss cho các cột VN time
 */
function applyDateFormatToVNColumns(sheet, headers, startRow, numRows) {
  var vnCols = ['order_create_time (VN)', 'update_time (VN)'];
  var dateFormat = 'dd/mm/yyyy hh:mm:ss';
  
  vnCols.forEach(function(colName) {
    var colIdx = headers.indexOf(colName);
    if (colIdx >= 0) {
      sheet.getRange(startRow, colIdx + 1, numRows, 1).setNumberFormat(dateFormat);
    }
  });
}

/**
 * Ghi dữ liệu vào Sheet
 */
function writeTransactionsToSheet(sheetName, transactions) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clearContents();
  }

  if (transactions.length === 0) return;

  // Thu thập tất cả key để làm header
  var allKeys = {};
  transactions.forEach(function(tx) {
    Object.keys(tx).forEach(function(k) { allKeys[k] = true; });
  });

  // Sắp xếp các cột quan trọng theo thứ tự yêu cầu
  var priorityHeaders = ['order_id', 'status', 'order_create_time', 'order_create_time (VN)', 'update_time', 'update_time (VN)', 'sku_id', 'product_name', 'sku_name', 'root_settlement', 'settlement_amount'];
  var headers = priorityHeaders.concat(Object.keys(allKeys).filter(function(h) {
    return priorityHeaders.indexOf(h) === -1;
  }).sort());

  // Chuẩn bị rows
  var rows = transactions.map(function(tx) {
    return headers.map(function(h) {
      return tx[h] === undefined ? '' : tx[h];
    });
  });

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  
  // Apply date format cho các cột VN time
  applyDateFormatToVNColumns(sheet, headers, 2, rows.length);
}


/************ AUTO-SYNC & UPSERT LOGIC ************/

/**
 * Trigger Handler: Chạy tự động theo lịch (incremental sync + pending re-check)
 */
function autoSyncTransactions() {
  var startTime = Date.now();
  var lock = LockService.getScriptLock();
  
  if (!lock.tryLock(30000)) {
    Logger.log('⚠️ Script is already running. Skip this execution.');
    return;
  }

  // Clean up old resume triggers (prevent accumulation)
  removeAutoSyncResumeTriggers();

  var configSheet = getOrInitConfigSheet();
  var configData = configSheet.getDataRange().getValues();
  
  for (var k = 1; k < configData.length; k++) {
    var sheetName = configData[k][0];
    var status = configData[k][3];
    
    if (status !== 'Active') continue;
    
    // Resume/Start Sync for this specific sheet
    // NOTE: To keep it simple and robust, if multiple sheets exist, 
    // the Time Guard will naturally handle saving progress for whichever sheet we are on.
    // We should include sheetName in SYNC_PROGRESS key to be safe.
    
    // progress should be the "Master" state for THIS sheet.
    var progress = getSyncProgress(sheetName);

    Logger.log('⏰ Auto-Sync WORKING on: ' + sheetName);

    try {
      var config = getSheetConfig(sheetName);
      var shopCipher = getFirstShopCipher();
      var phase = progress ? progress.phase : 'PHASE_1_INCREMENTAL';
      var startIndex = progress ? progress.currentIndex : 0;
      var ordersToProcess = progress ? progress.ordersToProcess : null;
      var currentSyncTo = progress ? progress.syncTo : null;

       // phase logic
      var BATCH_FLUSH_SIZE = 20; // Flush every N orders to balance speed vs memory
      var pendingUpdates = [];

      if (phase === 'PHASE_1_INCREMENTAL') {
         if (!ordersToProcess) {
            // Fresh start for Phase 1
            var syncFrom = (config.lastSync || Math.floor(Date.now() / 1000) - 86400) - 300; 
            currentSyncTo = Math.floor(Date.now() / 1000);
            
            Logger.log('📅 [' + sheetName + '] Phase 1: Incremental Range: ' + unixToVN(syncFrom) + ' -> ' + unixToVN(currentSyncTo));
            ordersToProcess = getAllOrderIdsInRange(shopCipher, syncFrom, currentSyncTo, 'update_time');
            
            // Initial save to establish state
            if (ordersToProcess.length > 50) {
               saveSyncProgress(sheetName, 'PHASE_1_INCREMENTAL', 0, ordersToProcess, currentSyncTo);
            }
         }

         Logger.log('📦 [' + sheetName + '] Phase 1: ' + ordersToProcess.length + ' updated orders.');

         for (var i = startIndex; i < ordersToProcess.length; i++) {
            if (checkExecutionTime(startTime).shouldStop) {
               // FLUSH before timeout
               if (pendingUpdates.length > 0) {
                 batchUpsertOrders(sheetName, pendingUpdates);
                 pendingUpdates = [];
               }
               saveSyncProgress(sheetName, 'PHASE_1_INCREMENTAL', i, ordersToProcess, currentSyncTo);
               createAutoSyncResumeTrigger();
               Logger.log('⏳ [' + sheetName + '] Phase 1 timeout at ' + i);
               return '⏳ Đang xử lý nhiều đơn. Hệ thống sẽ tự động chạy tiếp (Auto-Resume).';
            }

            try {
              var result = fetchSingleOrderData(shopCipher, ordersToProcess[i]);
              if (result) pendingUpdates.push(result);
            } catch (err) {
              Logger.log('❌ Error fetching Order: ' + err.toString());
            }

            // Periodic flush
            if (pendingUpdates.length >= BATCH_FLUSH_SIZE) {
               batchUpsertOrders(sheetName, pendingUpdates);
               pendingUpdates = [];
            }
         }
         
         // Flush remaining before phase transition
         if (pendingUpdates.length > 0) {
           batchUpsertOrders(sheetName, pendingUpdates);
           pendingUpdates = [];
         }

         // Transition to Phase 2
         phase = 'PHASE_2_PENDING_RECHECK';
         startIndex = 0;
         ordersToProcess = null;
         saveSyncProgress(sheetName, 'PHASE_2_PENDING_RECHECK', 0, [], currentSyncTo); 
      }

      if (phase === 'PHASE_2_PENDING_RECHECK') {
         if (!ordersToProcess || ordersToProcess.length === 0) {
            Logger.log('🔍 [' + sheetName + '] Phase 2: Scanning pending...');
            ordersToProcess = getPendingOrdersFromSheet(sheetName);
            if (ordersToProcess.length > 50) {
               saveSyncProgress(sheetName, 'PHASE_2_PENDING_RECHECK', 0, ordersToProcess, currentSyncTo);
            }
         }

         Logger.log('📦 [' + sheetName + '] Phase 2: ' + ordersToProcess.length + ' pending orders.');

         for (var j = startIndex; j < ordersToProcess.length; j++) {
            if (checkExecutionTime(startTime).shouldStop) {
               // FLUSH before timeout
               if (pendingUpdates.length > 0) {
                 batchUpsertOrders(sheetName, pendingUpdates);
                 pendingUpdates = [];
               }
               saveSyncProgress(sheetName, 'PHASE_2_PENDING_RECHECK', j, ordersToProcess, currentSyncTo);
               createAutoSyncResumeTrigger();
               Logger.log('⏳ [' + sheetName + '] Phase 2 timeout at ' + j);
               return '⏳ Đang xử lý nhiều đơn. Hệ thống sẽ tự động chạy tiếp (Auto-Resume).';
            }

            try {
              var result2 = fetchSingleOrderData(shopCipher, ordersToProcess[j]);
              if (result2) pendingUpdates.push(result2);
            } catch (err) {
              Logger.log('❌ Error fetching Order: ' + err.toString());
            }

            // Periodic flush
            if (pendingUpdates.length >= BATCH_FLUSH_SIZE) {
               batchUpsertOrders(sheetName, pendingUpdates);
               pendingUpdates = [];
            }
         }

         // Final flush for Phase 2
         if (pendingUpdates.length > 0) {
           batchUpsertOrders(sheetName, pendingUpdates);
           pendingUpdates = [];
         }
      }

      sortTransactionSheet(sheetName);
      
      // Use the syncTo we established at start of Phase 1
      var finalSyncTo = currentSyncTo || Math.floor(Date.now() / 1000);
      saveEscrowLastSyncTime(sheetName, finalSyncTo);
      updateHealthCheck(sheetName, '✅ Auto: Finished OK');
      clearSyncProgress(sheetName);

    } catch (e) {
      Logger.log('❌ Error for ' + sheetName + ': ' + e.toString());
      updateHealthCheck(sheetName, '❌ Error: ' + e.toString());
    }
  }

  // Final cleanup: remove any leftover resume triggers
  removeAutoSyncResumeTriggers();

  Logger.log('🏁 Auto-Sync FINISHED for all active sheets.');
  return '✅ Auto-Sync đã hoàn tất kiểm tra và đồng bộ.';
}

/**
 * Fetch-only helper: Gets transaction data for a single order (NO sheet write)
 * Returns { orderId, transactions } or null
 */
function fetchSingleOrderData(shopCipher, orderObj) {
  Utilities.sleep(300);
  
  // Normalize: extract ID from string or object
  var orderId = (typeof orderObj === 'string') ? orderObj : (orderObj.id || orderObj.order_id);
  
  // Trust data already returned by Search API (status + update_time).
  // fetchOrderDetail was removed: it used a wrong endpoint and always failed.
  // Just normalize missing fields with safe defaults.
  if (!orderObj.id) orderObj.id = orderId;
  if (!orderObj.status) orderObj.status = '';
  if (!orderObj.create_time) orderObj.create_time = 0;
  if (!orderObj.update_time) orderObj.update_time = 0;

  var transactions = fetchTransactionsByOrder(shopCipher, orderObj);
  // ✅ FIX: Filter out any undefined/null entries (defensive guard)
  if (transactions) transactions = transactions.filter(function(t) { return t != null; });
  if (transactions && transactions.length > 0) {
    return { orderId: orderObj.id || orderObj.order_id, transactions: transactions };
  }
  return null;
}

/**
 * Batch upsert: Read sheet ONCE, apply all updates in memory, write back ONCE
 * Much faster than individual upsertOrderInSheet calls
 */
function batchUpsertOrders(sheetName, orderUpdates) {
  if (!orderUpdates || orderUpdates.length === 0) return;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return;

  var data = sheet.getDataRange().getValues();
  if (data.length === 0) return;

  var headers = data[0];
  var orderIdIdx = headers.indexOf('order_id');
  if (orderIdIdx === -1) {
    Logger.log('⚠️ Column order_id not found for batch upsert');
    return;
  }

  // Build set of order IDs to upsert
  var upsertIds = {};
  orderUpdates.forEach(function(u) { upsertIds[String(u.orderId)] = true; });

  // Filter out old rows for these order IDs (keep everything else)
  var filteredData = [headers];
  for (var i = 1; i < data.length; i++) {
    if (!upsertIds[String(data[i][orderIdIdx])]) {
      filteredData.push(data[i]);
    }
  }

  // Build new rows from transactions and append
  orderUpdates.forEach(function(u) {
    u.transactions.forEach(function(tx) {
      var row = headers.map(function(h) {
        return tx[h] === undefined ? '' : tx[h];
      });
      filteredData.push(row);
    });
  });

  // Safe write: overwrite in-place, then clear excess rows (no clearContents risk)
  if (filteredData.length > 0) {
    sheet.getRange(1, 1, filteredData.length, headers.length).setValues(filteredData);
  }
  // Clear leftover rows (if old data had more rows than new)
  var lastRow = sheet.getLastRow();
  if (lastRow > filteredData.length) {
    sheet.getRange(filteredData.length + 1, 1, lastRow - filteredData.length, headers.length).clearContent();
  }

  Logger.log('✅ Batch flush: ' + orderUpdates.length + ' orders upserted (' + filteredData.length + ' total rows)');
}



/**
 * Helper: Fetch single order detail primarily for status/update_time (Phase 2 fix)
 */
function fetchOrderDetail(shopCipher, orderId) {
  var timestamp = Math.floor(Date.now() / 1000);
  var queryParams = {
    app_key: APP_KEY, // Ensure APP_KEY is global
    timestamp: timestamp,
    shop_cipher: shopCipher,
    ids: orderId // TikTok Shop API uses 'ids' for batch get
  };

  var path = '/order/202309/orders'; // Standard GET list endpoint

  var sign = generateSign(APP_SECRET, BASE_URL, path, queryParams, {}, 'application/json'); // Empty body for GET? No, queries.
  // Wait, generateSign handles queries? Yes.
  // But for GET, query params are in URL.
  // generateSign usually signs sorted params.
  
  // Re-checking generateSign usage in getAllOrderIdsInRange (Line 307):
  // It passes bodyObj. GET has empty body.
  queryParams.sign = sign;

  var queryStr = Object.keys(queryParams).map(function(k) {
    return encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]);
  }).join('&');
  
  var url = BASE_URL + path + '?' + queryStr;
  var options = {
    method: 'get',
    headers: {
      'content-type': 'application/json',
      'x-tts-access-token': getCachedAccessToken()
    },
    muteHttpExceptions: true
  };

  var json = apiCallWithRetry(function() {
    var res = UrlFetchApp.fetch(url, options);
    return JSON.parse(res.getContentText());
  });

  if (json.code === 0 && json.data && json.data.order_list && json.data.order_list.length > 0) {
    var o = json.data.order_list[0];
    return {
      id: o.order_id,
      status: o.order_status,
      create_time: o.create_time,
      update_time: o.update_time
    };
  }
  return null;
}

/**
 * Lấy danh sách Order ID từ Sheet mà cột sku_id trống (trong vòng 60 ngày)
 */
function getPendingOrdersFromSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];

  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  var headers = data[0];
  var skuIdIdx = headers.indexOf('sku_id');
  var orderIdIdx = headers.indexOf('order_id');
  var createTimeIdx = headers.indexOf('order_create_time');

  if (skuIdIdx === -1 || orderIdIdx === -1 || createTimeIdx === -1) return [];

  var pendingOrders = [];
  var sixtyDaysAgo = Math.floor(Date.now() / 1000) - (60 * 24 * 3600);

  // Dùng Map để tránh trùng order_id (một đơn có thể có nhiều dòng trống nếu fetch lỗi?)
  var seenIds = {};

  for (var i = 1; i < data.length; i++) {
    var skuId = data[i][skuIdIdx];
    var orderId = data[i][orderIdIdx];
    var createTime = data[i][createTimeIdx];

    if (!skuId && orderId && createTime > sixtyDaysAgo && !seenIds[orderId]) {
      pendingOrders.push({
        id: String(orderId),
        create_time: createTime
      });
      seenIds[orderId] = true;
    }
  }

  return pendingOrders;
}

/**
 * Sync Progress Helpers
 */
/**
 * Sync Progress Helpers
 */
function saveSyncProgress(sheetName, phase, currentIndex, ordersToProcess, syncTo) {
  var props = PropertiesService.getScriptProperties();
  
  // Slim down: store only order IDs (not full objects) to stay under 9KB limit
  var slimOrders = [];
  if (ordersToProcess && ordersToProcess.length > 0) {
    slimOrders = ordersToProcess.map(function(o) {
      if (typeof o === 'string') return o;
      return o.id || o.order_id || String(o);
    });
  }
  
  var data = {
    sheetName: sheetName,
    phase: phase,
    currentIndex: currentIndex,
    ordersToProcess: slimOrders,
    syncTo: syncTo,
    timestamp: Date.now()
  };
  props.setProperty(PROPERTY_PREFIX + 'SYNC_PROGRESS_' + sheetName, JSON.stringify(data));
}

function getSyncProgress(sheetName) {
  var props = PropertiesService.getScriptProperties();
  var json = props.getProperty(PROPERTY_PREFIX + 'SYNC_PROGRESS_' + sheetName);
  return json ? JSON.parse(json) : null;
}

function clearSyncProgress(sheetName) {
  var props = PropertiesService.getScriptProperties();
  if (sheetName) {
    props.deleteProperty(PROPERTY_PREFIX + 'SYNC_PROGRESS_' + sheetName);
  } else {
    // Legacy support or clear all? 
    // For now safe to just do nothing if no sheetName
  }
}

function createAutoSyncResumeTrigger() {
  try {
    // Remove existing resume triggers first (prevent accumulation)
    removeAutoSyncResumeTriggers();
    
    // Use dedicated 'autoSyncResume' handler (NOT 'autoSyncTransactions')
    // This prevents removeAutoSyncResumeTriggers from deleting user's scheduled trigger
    var trigger = ScriptApp.newTrigger('autoSyncResume')
      .timeBased()
      .after(20 * 1000) // 20 seconds
      .create();
    Logger.log('⏰ Resume trigger created. ID: ' + trigger.getUniqueId());
  } catch (e) {
    Logger.log('⚠️ Failed trigger: ' + e.toString());
  }
}

/**
 * Dedicated resume handler (called by one-shot resume triggers)
 * Pattern: Same as Shopee's autoResumeEscrowFetch()
 */
function autoSyncResume() {
  Logger.log('\n🔄 AUTO-SYNC RESUME TRIGGERED');
  // Remove this trigger after execution
  removeAutoSyncResumeTriggers();
  // Resume the sync
  autoSyncTransactions();
}

/**
 * Helper: Remove all one-shot resume triggers (targets 'autoSyncResume' only)
 * Safe: Will NOT touch user's scheduled 'autoSyncTransactions' trigger.
 */
function removeAutoSyncResumeTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  var removedCount = 0;
  
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'autoSyncResume') {
      try {
        ScriptApp.deleteTrigger(trigger);
        removedCount++;
      } catch (e) {
        Logger.log('⚠️ Could not delete trigger: ' + e.toString());
      }
    }
  });
  
  if (removedCount > 0) {
    Logger.log('🗑️ Removed ' + removedCount + ' old resume trigger(s)');
  }
}


/**
 * Sort Sheet theo order_create_time ASC
 */
function sortTransactionSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return;

  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var createTimeColIdx = headers.indexOf('order_create_time') + 1; // 1-based column index

  if (createTimeColIdx > 0) {
    // Sort toàn bộ data trừ header
    sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn())
         .sort({column: createTimeColIdx, ascending: true});
    Logger.log('Dataset sorted by order_create_time ASC.');
  }
}

/************ CONFIG SHEET HELPERS ************/

function getOrInitConfigSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Config');
  var expectedHeaders = ['Sheet Name', 'Start Date', 'End Date', 'Status', 'Last Updated', 'Last Sync', 'Last Message'];

  if (!sheet) {
    sheet = ss.insertSheet('Config');
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, expectedHeaders.length).setFontWeight('bold');
  } else {
    // Ensure sufficient columns
    if (sheet.getMaxColumns() < expectedHeaders.length) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), expectedHeaders.length - sheet.getMaxColumns());
    }
    // Update headers if missing or changed
    var currentHeaders = sheet.getRange(1, 1, 1, expectedHeaders.length).getValues()[0];
    if (currentHeaders.join(',') !== expectedHeaders.join(',')) { 
        sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    }
  }
  return sheet;
}

function getSheetConfig(sheetName) {
  var sheet = getOrInitConfigSheet();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === sheetName) {
      return {
        sheetName: data[i][0],
        startDate: data[i][1],
        endDate: data[i][2],
        status: data[i][3],
        lastUpdated: data[i][4],
        lastSync: data[i][5],
        lastMessage: data[i][6]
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
    configObj.status || 'Active',
    new Date(),
    configObj.lastSync || '',
    configObj.lastMessage || ''
  ];

  if (rowIndex > 0) {
    // Update existing
    // Giữ nguyên values cũ nếu configObj không có (partial update)
    var current = data[rowIndex-1]; 
    rowData[1] = configObj.startDate || current[1];
    rowData[2] = configObj.endDate || current[2];
    rowData[5] = configObj.lastSync || current[5];
    
    sheet.getRange(rowIndex, 1, 1, 7).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
  }
}

function saveEscrowLastSyncTime(sheetName, timestamp) {
  var sheet = getOrInitConfigSheet();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === sheetName) {
      // Ghi Col 5 (Last Updated) và Col 6 (Last Sync) trong 1 lần setValues duy nhất
      sheet.getRange(i + 1, 5, 1, 2).setValues([[new Date(timestamp * 1000), timestamp]]);
      Logger.log('   ✅ Updated Last Sync for ' + sheetName + ': ' + timestamp);
      break;
    }
  }
}

function updateHealthCheck(sheetName, message) {
  var sheet = getOrInitConfigSheet();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === sheetName) {
      sheet.getRange(i + 1, 7).setValue(message); // Col 7: Last Message
      break;
    }
  }
}

/************ AUTO-SYNC SETUP UI ************/

function setupAutoSync() {
  var ui = SpreadsheetApp.getUi();
  
  var typeResponse = ui.prompt(
    '⏰ Auto-Sync Setup',
    'Chọn tần suất đồng bộ:\n\n' +
    '1 = Mỗi X Phút (bắt đầu ngay)\n' +
    '2 = Mỗi X Giờ (bắt đầu ngay)\n' +
    '3 = Mỗi X Ngày (chạy lúc 2:00 sáng)\n\n' +
    'Nhập số (1-3):',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (typeResponse.getSelectedButton() != ui.Button.OK) return;
  
  var typeChoice = parseInt(typeResponse.getResponseText());
  if (isNaN(typeChoice) || typeChoice < 1 || typeChoice > 3) {
    ui.alert('❌ Lựa chọn không hợp lệ.');
    return;
  }
  
  var promptText, min, max, type;
  if (typeChoice == 1) {
    promptText = 'Nhập số PHÚT (1-1440):'; min = 1; max = 1440; type = 'minutes';
  } else if (typeChoice == 2) {
    promptText = 'Nhập số GIỜ (1-24):'; min = 1; max = 24; type = 'hours';
  } else {
    promptText = 'Nhập số NGÀY (1-365):'; min = 1; max = 365; type = 'days';
  }
  
  var valResponse = ui.prompt('⏰ Auto-Sync Setup', promptText, ui.ButtonSet.OK_CANCEL);
  if (valResponse.getSelectedButton() != ui.Button.OK) return;
  
  var value = parseInt(valResponse.getResponseText());
  if (isNaN(value) || value < min || value > max) {
    ui.alert('❌ Giá trị không hợp lệ.');
    return;
  }

  // Remove old triggers
  removeAutoSync();

  // Create new trigger
  var triggerBuilder = ScriptApp.newTrigger('autoSyncTransactions').timeBased();
  
  if (type === 'minutes') triggerBuilder.everyMinutes(value);
  else if (type === 'hours') triggerBuilder.everyHours(value);
  else if (type === 'days') triggerBuilder.everyDays(value).atHour(2);
  
  triggerBuilder.create();
  
  ui.alert('✅ Đã cài đặt Auto-Sync thành công!');
}

/**
 * Xóa tất cả trigger auto-sync
 */
function removeAutoSync() {
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'autoSyncTransactions') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  Logger.log('🛑 Đã xóa tất cả Auto-Sync trigger.');
}



/************ REUSED HELPERS FROM Code.gs ************/

/************ TOKEN CACHE: Đọc 1 lần, chỉ refresh khi lỗi Auth ************/
var _cachedAccessToken = null;

function getCachedAccessToken() {
  if (!_cachedAccessToken) {
    _cachedAccessToken = getLatestAccessToken();
  }
  return _cachedAccessToken;
}

function invalidateTokenCache() {
  Logger.log('🔄 Token cache invalidated. Sẽ đọc lại từ sheet ở lần gọi tiếp theo.');
  _cachedAccessToken = null;
}

function getLatestAccessToken() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sheetName = 'RefreshAccessToken(Link)';
        var sheet = ss.getSheetByName(sheetName);

        if (!sheet) throw new Error('Sheet "' + sheetName + '" not found.');

        var values = sheet.getDataRange().getValues();
        if (values.length < 2) throw new Error('Sheet "' + sheetName + '" has no data.');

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

        if (latestRow === null) throw new Error('No valid expire time found.');
        return String(values[latestRow][3]).trim(); // Column D

    } catch (error) {
        throw new Error('TOKEN_FETCH_ERROR: ' + error.toString());
    }
}

function generateSign(appSecret, baseUrl, path, queryParams, bodyObj, contentType) {
    var keys = Object.keys(queryParams)
        .filter(function (k) { return k !== 'sign' && k !== 'access_token'; })
        .sort();

    var paramString = '';
    keys.forEach(function (k) {
        paramString += k + String(queryParams[k]);
    });

    var signString = path + paramString;

    if (contentType !== 'multipart/form-data' && bodyObj && Object.keys(bodyObj).length > 0) {
        var bodyStr = JSON.stringify(bodyObj);
        signString += bodyStr;
    }

    var wrapped = appSecret + signString + appSecret;
    var signatureBytes = Utilities.computeHmacSha256Signature(wrapped, appSecret);
    var sign = signatureBytes.map(function (b) {
        var v = (b < 0 ? b + 256 : b);
        return ('0' + v.toString(16)).slice(-2);
    }).join('');

    return sign;
}

function getFirstShopCipher() {
    var timestamp = Math.floor(Date.now() / 1000);
    var queryParams = { app_key: APP_KEY, timestamp: timestamp };
    var path = '/authorization/202309/shops';
    
    var sign = generateSign(APP_SECRET, BASE_URL, path, queryParams, {}, 'application/json');
    queryParams.sign = sign;

    var queryStr = Object.keys(queryParams).map(function (k) {
        return encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]);
    }).join('&');
    
    var url = BASE_URL + path + '?' + queryStr;
    var options = {
        method: 'get',
        headers: { 'content-type': 'application/json', 'x-tts-access-token': getCachedAccessToken() },
        muteHttpExceptions: true
    };

    var res = UrlFetchApp.fetch(url, options);
    var data = JSON.parse(res.getContentText());
    if (!data.data || !data.data.shops || data.data.shops.length === 0) {
        throw new Error('No shops returned from GetAuthorizedShops');
    }
    return data.data.shops[0].cipher;
}

/************ ROBUST ERROR HANDLING & RETRY LOGIC ************/

function isQuotaError(error) {
  var msg = error.toString().toLowerCase();
  return (
    msg.indexOf('invoked too many times') > -1 ||
    msg.indexOf('limit exceeded') > -1 ||
    msg.indexOf('quota') > -1 ||
    msg.indexOf('urlfetch') > -1 ||
    msg.indexOf('rate limit') > -1 ||
    msg.indexOf('bandwidth') > -1
  );
}

function isAuthError(errorMsg) {
  var msg = (typeof errorMsg === 'string' ? errorMsg : errorMsg.toString()).toLowerCase();
  return (
    msg.indexOf('error_auth') > -1 ||
    msg.indexOf('invalid token') > -1 ||
    msg.indexOf('token expired') > -1 ||
    msg.indexOf('unauthorized') > -1 ||
    msg.indexOf('permission') > -1 ||
    msg.indexOf('access_token') > -1 
  );
}

/**
 * Retry API calls with exponential backoff
 */
function apiCallWithRetry(apiFunction, maxRetries, initialDelay) {
  maxRetries = maxRetries || 3;
  initialDelay = initialDelay || 2000;
  
  for (var attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      return apiFunction();
    } catch (error) {
      var errorMsg = error.toString();
      
      // FATAL: Quota errors - Stop immediately
      if (isQuotaError(error)) {
        Logger.log('🚫 QUOTA EXCEEDED detected. Stopping immediately.');
        throw error;
      }
      
      // Auth error: Xóa cache token và retry với token mới
      if (isAuthError(errorMsg)) {
        Logger.log('🔑 Auth error detected. Invalidating token cache and retrying...');
        invalidateTokenCache();
        if (attempt < maxRetries) {
          Utilities.sleep(1000);
          continue; // Retry với token mới
        } else {
          Logger.log('❌ Auth error persists after token refresh.');
          throw error;
        }
      }
      
      if (attempt < maxRetries) {
        var delay = initialDelay * Math.pow(2, attempt - 1);
        Logger.log('⚠️ API request failed (attempt ' + attempt + '/' + maxRetries + '). Waiting ' + (delay/1000) + 's... Error: ' + errorMsg);
        Utilities.sleep(delay);
      } else {
        Logger.log('❌ Max retries reached.');
        throw error;
      }
    }
  }
}

/************ AUTO-RESUME & TIMEOUT HANDLING HELPERS ************/

function checkExecutionTime(startTime) {
  var elapsed = Date.now() - startTime;
  var remaining = MAX_EXECUTION_TIME - elapsed;
  return {
    elapsed: elapsed,
    remaining: remaining,
    shouldStop: remaining < 30000 // Stop if < 30 seconds left
  };
}

function saveProgress(sheetName, startDate, endDate, currentIndex, settledCount, pendingCount, chunks, currentChunkIndex, grandTotalProcessed) {
  var props = PropertiesService.getScriptProperties();
  
  var progressData = {
    sheetName: sheetName,
    startDate: startDate,
    endDate: endDate,
    currentIndex: currentIndex,
    settledCount: settledCount || 0,
    pendingCount: pendingCount || 0,
    chunks: chunks,
    currentChunkIndex: currentChunkIndex || 0,
    grandTotalProcessed: grandTotalProcessed || 0,
    timestamp: Date.now()
  };
  
  props.setProperty(PROPERTY_PREFIX + 'PROGRESS', JSON.stringify(progressData));
  Logger.log('💾 Progress saved: Chunk ' + ((currentChunkIndex || 0) + 1) + ', Index ' + currentIndex + ' for sheet: ' + sheetName);
}

/**
 * Chia date range thành các chunks 30 ngày (theo mô hình Shopee)
 */
function splitDateRangeIntoChunks(fromTimestamp, toTimestamp) {
  var CHUNK_SIZE = 30 * 24 * 60 * 60; // 30 ngày
  var chunks = [];
  var currentFrom = fromTimestamp;
  
  while (currentFrom < toTimestamp) {
    var currentTo = Math.min(currentFrom + CHUNK_SIZE, toTimestamp);
    chunks.push({ from: currentFrom, to: currentTo });
    currentFrom = currentTo;
  }
  
  return chunks;
}

function getProgress() {
  var props = PropertiesService.getScriptProperties();
  var json = props.getProperty(PROPERTY_PREFIX + 'PROGRESS');
  return json ? JSON.parse(json) : null;
}

function clearProgress() {
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty(PROPERTY_PREFIX + 'PROGRESS');
  Logger.log('🧹 Progress cleared.');
}

function createAutoResumeTrigger() {
  try {
    removeAutoResumeTrigger();
    ScriptApp.newTrigger(AUTO_RESUME_TRIGGER_NAME)
      .timeBased()
      .after(5 * 1000) // 5 seconds
      .create();
    Logger.log('⏰ Auto-resume trigger created: Will resume in 5 seconds.');
  } catch (e) {
    Logger.log('⚠️ Failed to create auto-resume trigger: ' + e.toString());
  }
}

function removeAutoResumeTrigger() {
  try {
    var triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(function(trigger) {
      if (trigger.getHandlerFunction() === AUTO_RESUME_TRIGGER_NAME) {
        ScriptApp.deleteTrigger(trigger);
      }
    });
  } catch (e) {
    Logger.log('⚠️ Warning: Could not remove triggers: ' + e.toString());
  }
}

/**
 * Hàm giúp kích hoạt bảng xin quyền của Google (chạy 1 lần)
 * PHẢI CHẠY TỪ EDITOR ĐỂ THẤY BẢNG XÁC NHẬN.
 */
function authorizeScriptPermissions() {
  // Không dùng try-catch ở đây để Google có thể bắt lỗi và hiện bảng xác nhận quyền
  ScriptApp.getProjectTriggers();
  SpreadsheetApp.getUi().alert('✅ Thành công: Quyền Script đã được cấp!');
}

/**
 * Trigger Handler for Auto-Resume
 */
function autoResumeTransactions() {
  Logger.log(' ');
  Logger.log('╔═══════════════════════════════════════════════╗');
  Logger.log('🔄 AUTO-RESUME TRIGGERED');
  Logger.log('╚═══════════════════════════════════════════════╝');
  Logger.log(' ');
  
  // Remove this trigger after execution to prevent stacking
  removeAutoResumeTrigger();
  
  // Resume the fetch by calling processSidebarRequest with isResume=true
  processSidebarRequest(null, true);
}

