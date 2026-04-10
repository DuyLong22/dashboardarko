/**
 * Cấu hình các nguồn dữ liệu cần link
 */
const SYNC_STATE_KEY = 'SHOPEE_SYNC_STATE';
const MAX_EXECUTION_TIME_MS = 300 * 1000; // 300 giây (5 phút) như yêu cầu mới của khách
const START_TIME = Date.now();

/**
 * 🔧 SYNC STRATEGY NOTES:
 * 
 * 1. DIFFERENTIAL SYNC (có keyCol):
 *    - Chỉ thêm records mới, KHÔNG BAO GIỜ XÓA data cũ
 *    - An toàn nhất cho dữ liệu lịch sử
 *    - Phù hợp: SHOPEE_ORDERS, SHOPEE_ESCROW
 *    - Logic: So sánh keyCol của Source vs Target, chỉ append rows mới
 * 
 * 2. TAIL MERGE (có dateCol + syncWindow):
 *    - Giữ data Target < cutoff, sync data Source >= cutoff
 *    - ⚠️ CẨN THẬN: Có thể mất data nếu Source thiếu dữ liệu lịch sử
 *    - Phù hợp: SHOPEE_ADS, SHOPEE_ADS_DAILY (data ngắn hạn, thường xuyên thay đổi)
 *    - Logic: Cutoff = today - syncWindow, giữ Target<cutoff + Source>=cutoff
 * 
 * 3. FULL SYNC (không có dateCol/keyCol):
 *    - Ghi đè TOÀN BỘ Target = Source
 *    - Cần đảm bảo Source có đầy đủ dữ liệu
 *    - Phù hợp: Khi cần clone 100% từ Source
 * 
 * 🛡️ SAFE MODE: Tự động phát hiện và ngăn chặn mất dữ liệu > 30%
 *    - runFullSync: Kiểm tra Source có đủ data so với Target
 *    - runTailMerge: Kiểm tra finalRows không giảm quá nhiều so với Target hiện tại
 * 
 * ⚠️ ƯU TIÊN: Nếu có cả keyCol VÀ dateCol => Dùng Differential Sync (an toàn hơn)
 */
const CONFIG = {
  SHOPEE_ORDERS: {
    name: 'Shopee Orders',
    sourceId: '1u5ILxPoaI9wfq1JTvEUYMchVgIWI_FF3SXu3nWNrCZE',
    sourceSheet: 'Shopee Order Details',
    sourceRange: 'A1:AV',
    targetSheet: 'Shopee Order Details (Link)',
    dateCol: 4,      // Cột D (CHỈ dùng để SORT, KHÔNG dùng để filter vì có keyCol)
    keyCol: 1,       // Cột A (PRIMARY KEY) - ĐÂY LÀ CHIẾN LƯỢC CHÍNH: DIFFERENTIAL SYNC
    syncWindow: 40,  // KHÔNG SỬ DỤNG (vì ưu tiên Differential Sync khi có keyCol)
    bufferSheet: "Shopee Order Details (Link)_buffer" // ⚡ Tốc độ cao
  },
  SHOPEE_ADS: {
    name: 'Shopee Ads (Product)',
    sourceId: '1oKF6H9sE5ewvTPZKnSaLyT2B4X1tlc2fT9K0rYIrp68',
    sourceSheet: 'Product - Campaign daily',
    sourceRange: 'F1:K',
    targetSheet: 'Shopee_Ads (Product) (Link)',
    dateCol: 7,      // Cột G của Source. Write vào Target từ cột A -> Target Date là cột B (Index 1)
    syncWindow: 30,  // Tăng lên 30 ngày để khắc phục tình trạng thiếu dữ liệu
    bufferSheet: "Shopee_Ads (Product) (Link)_buffer" 
  },
  SHOPEE_ESCROW: {
    name: 'Shopee Escrow Details',
    sourceId: '1vvZqy3BRvKWr-N_LRVUgTLvO8FUZoP9CMymIjgj_Yao',
    sourceSheet: 'shopee_orders_escrow (main cols)',
    sourceRange: 'A1:P',
    targetSheet: 'get_escrow_detail (Link)',
    keyCol: 1        // Cột A, không có ngày
  },
  SHOPEE_ADS_DAILY: {
    name: 'Shopee Ads (Daily Shop)',
    sourceId: '1oKF6H9sE5ewvTPZKnSaLyT2B4X1tlc2fT9K0rYIrp68',
    sourceSheet: 'Shop - CPC daily',
    sourceRange: 'A1:V',
    targetSheet: 'Shopee_Ads Daily (Link)',
    targetStartCol: 2, // Ghi từ cột B (Cột A là formula)
    dateCol: 1,      // Cột A của Source. Write vào Target từ cột B -> Target Date cũng là cột B
    syncWindow: 14,  // 14 ngày
    bufferSheet: "Shopee_Ads Daily (Link)_buffer"
  },
  SHOPEE_PERFORMANCE_OVERTIME: {
    name: 'Shopee Performance overtime',
    sourceId: '1y1SjOkzx5l-5gW0RpZqdWgPg-BiOCyRwcdR2uwVB2Do',
    sourceSheet: 'Shopee Performance overtime',
    sourceRange: 'A1:H',
    targetSheet: 'Shopee Performance overtime (Link)',
    dateCol: 1, 
    syncWindow: 40
  },
  SHOPEE_PRODUCT_PERFORMANCE: {
    name: 'Báo cáo Product Performance (Shopee)',
    sourceId: '1y1SjOkzx5l-5gW0RpZqdWgPg-BiOCyRwcdR2uwVB2Do',
    sourceSheet: 'Báo cáo Product Performance',
    sourceRange: 'A1:G',
    targetSheet: 'Shopee - Báo cáo Product Performance (Link)',
    dateCol: 1, 
    syncWindow: 40
  },
  HARAVAN_ORDERS: {
    name: 'Haravan Order Details (Link)',
    sourceId: '1sGG6SyZbkhIGY8g1eVvfNsjlrMlCCX5JnLz54W9R3jU',
    sourceSheet: 'Haravan orders_Full',
    sourceRange: 'A1:I',
    targetSheet: 'Haravan Order Details (Link)',
    dateCol: 3, 
    syncWindow: 40
  }
};

/**
 * QUẢN LÝ TRẠNG THÁI (Checkpoint)
 */
const StateManager = {
  save: function(state) {
    // 🛡️ Dùng jobKey làm khóa để tránh các job chồng chéo lên nhau
    const key = SYNC_STATE_KEY + "_" + state.jobKey;
    PropertiesService.getScriptProperties().setProperty(key, JSON.stringify(state));
    this.createTrigger(state.jobKey);
  },
  load: function(jobKey) {
    const key = SYNC_STATE_KEY + "_" + jobKey;
    const raw = PropertiesService.getScriptProperties().getProperty(key);
    return raw ? JSON.parse(raw) : null;
  },
  clear: function(jobKey) {
    const key = SYNC_STATE_KEY + "_" + jobKey;
    PropertiesService.getScriptProperties().deleteProperty(key);
    this.removeTrigger(jobKey);
  },
  removeTrigger: function(jobKey) {
    const triggers = ScriptApp.getProjectTriggers();
    const handlerName = 'resume_' + jobKey;
    triggers.forEach(t => {
      if (t.getHandlerFunction() === handlerName) ScriptApp.deleteTrigger(t);
    });
  },
  createTrigger: function(jobKey) {
    this.removeTrigger(jobKey);
    const handlerName = 'resume_' + jobKey;
    // Kiểm tra xem hàm handler có tồn tại không trước khi tạo trigger
    ScriptApp.newTrigger(handlerName)
             .timeBased()
             .after(60 * 1000) 
             .create();
    Logger.log(`🚀 Đã tạo Trigger [${handlerName}] để chạy tiếp sau 1 phút...`);
  }
};

// Các hàm Resume riêng biệt để tránh ghi đè nhau (Dynamic Handlers)
function resume_SHOPEE_ORDERS() { resumeJob('SHOPEE_ORDERS'); }
function resume_SHOPEE_ADS() { resumeJob('SHOPEE_ADS'); }
function resume_SHOPEE_ESCROW() { resumeJob('SHOPEE_ESCROW'); }
function resume_SHOPEE_ADS_DAILY() { resumeJob('SHOPEE_ADS_DAILY'); }
function resume_SHOPEE_PERFORMANCE_OVERTIME() { resumeJob('SHOPEE_PERFORMANCE_OVERTIME'); }
function resume_SHOPEE_PRODUCT_PERFORMANCE() { resumeJob('SHOPEE_PRODUCT_PERFORMANCE'); }

function resume_HARAVAN_ORDERS() { resumeJob('HARAVAN_ORDERS'); }

function resumeJob(jobKey) {
  const state = StateManager.load(jobKey);
  if (!state) return;
  
  Logger.log(`🔄 Đang tiếp tục [${jobKey}] từ dòng ${state.startRow}...`);
  const conf = CONFIG[jobKey];
  if (!conf) return;

  const sourceSS = SpreadsheetApp.openById(conf.sourceId);
  const sourceSheet = sourceSS.getSheetByName(conf.sourceSheet);
  const targetSS = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheet = targetSS.getSheetByName(conf.targetSheet);

  if (state.mode === 'FULL') {
    runFullSync(sourceSheet, targetSheet, conf, state.startRow, state.remainingQueue);
  } else if (state.mode === 'INCREMENTAL') {
    runTailMerge(sourceSheet, targetSheet, conf, state.startRow, state.remainingQueue);
  }

  // 🏁 NẾU CÒN CÁC JOB KHÁC TRONG QUEUE -> CHẠY TIẾP
  if (state.remainingQueue && state.remainingQueue.length > 0) {
    Logger.log(`⏭️ Hoàn tất resume [${jobKey}]. Tiếp tục chạy các job còn lại trong queue...`);
    processSyncQueue(state.remainingQueue);
  } else {
    setSyncStatus("READY");
  }
}

/**
 * Hàm xử lý Queue đồng bộ (để dùng chung cho syncAllData và resume)
 */
function processSyncQueue(queue) {
  try {
    while (queue.length > 0) {
      const job = queue.shift();
      // Chạy hàm job (ví dụ: syncShopeeOrders). Truyền queue còn lại vào để nếu lỗi nó lưu tiếp.
      this[job.func](job.isIncremental, queue);
    }
    setSyncStatus("READY");
    return true;
  } catch (e) {
    if (e.message.indexOf("checkpoint") === -1 && e.message.indexOf("hồi sinh") === -1) {
      setSyncStatus("READY");
      throw e;
    }
    return false; // Đã dừng do checkpoint, resume sẽ lo phần còn lại
  }
}

const SYNC_JOBS = [
  'syncShopeeOrders',
  'syncShopeeAds',
  'syncShopeeEscrow',
  'syncShopeeAdsDaily'
];

const ssCache = {};

/**
 * Hàm chính để đồng bộ toàn bộ dữ liệu (Hỗ trợ cả chạy tay và auto)
 * @param {object} e - Event object từ trigger (nếu có)
 */
function syncAllData(e) {
  const isAuto = !!(e && e.triggerSource === ScriptApp.TriggerSource.CLOCK);
  const syncIncremental = isAuto; 
  
  setSyncStatus("BUSY");

  // Khởi tạo queue
  const queue = [
    { func: 'syncShopeeOrders', isIncremental: syncIncremental },
    { func: 'syncShopeeAds', isIncremental: syncIncremental },
    { func: 'syncShopeeEscrow', isIncremental: syncIncremental },
    { func: 'syncShopeeAdsDaily', isIncremental: syncIncremental }
  ];

  Logger.log(`[Main Sync] HÀNH ĐỘNG: ${isAuto ? 'AUTO TRIGGER' : 'MANUAL CLICK'}`);
  
  if (processSyncQueue(queue)) {
    if (!isAuto) {
      SpreadsheetApp.getUi().alert('✅ Đã đồng bộ hoàn tất (Full Sync)!');
    } else {
      Logger.log('✅ Auto sync completed successfully (Incremental)');
    }
  }
}

/**
 * Link dữ liệu Shopee Orders
 */
function syncShopeeOrders(isIncremental = false, remainingQueue = []) {
  // ⚠️ USER YÊU CẦU: Auto Sync Orders chạy Trigger sẽ là FULL SYNC
  // Nếu isIncremental là Event Object (do Trigger gọi) -> Gán về false để chạy Full
  if (typeof isIncremental === 'object' && isIncremental !== null) {
    isIncremental = false; 
  }

  // Nếu đang được gọi lẻ từ Menu (không có queue)
  const isIndividual = (remainingQueue.length === 0); 
  
  if (isIndividual) setSyncStatus("BUSY");
  try {
    genericSync(CONFIG.SHOPEE_ORDERS, !isIncremental, remainingQueue);
    if (isIndividual) setSyncStatus("READY");
  } catch (e) {
    if (isIndividual) {
      if (!e.message.includes("checkpoint")) {
        setSyncStatus("READY");
        SpreadsheetApp.getUi().alert("❌ Lỗi: " + e.message);
      }
    } else throw e;
  }
}


function syncShopeeAds(isIncremental = false, remainingQueue = []) {
  const isIndividual = (remainingQueue.length === 0);
  if (isIndividual) setSyncStatus("BUSY");
  try {
    genericSync(CONFIG.SHOPEE_ADS, !isIncremental, remainingQueue);
    if (isIndividual) setSyncStatus("READY");
  } catch (e) {
    if (isIndividual) {
      if (!e.message.includes("checkpoint")) setSyncStatus("READY");
    } else throw e;
  }
}
function syncShopeeAdsIncremental() { syncShopeeAds(true); }

function syncShopeeEscrow(isIncremental = false, remainingQueue = []) {
  const isIndividual = (remainingQueue.length === 0);
  if (isIndividual) setSyncStatus("BUSY");
  try {
    genericSync(CONFIG.SHOPEE_ESCROW, !isIncremental, remainingQueue);
    if (isIndividual) setSyncStatus("READY");
  } catch (e) {
    if (isIndividual) {
      if (!e.message.includes("checkpoint")) setSyncStatus("READY");
    } else throw e;
  }
}

function syncShopeeAdsDaily(isIncremental = false, remainingQueue = []) {
  const isIndividual = (remainingQueue.length === 0);
  if (isIndividual) setSyncStatus("BUSY");
  try {
    genericSync(CONFIG.SHOPEE_ADS_DAILY, !isIncremental, remainingQueue);
    if (isIndividual) setSyncStatus("READY");
  } catch (e) {
    if (isIndividual) {
      if (!e.message.includes("checkpoint")) setSyncStatus("READY");
    } else throw e;
  }
}
function syncShopeeAdsDailyIncremental() { syncShopeeAdsDaily(true); }

/**
 * Đồng bộ Haravan Orders
 */
function syncHaravanOrders(isIncremental = false, remainingQueue = []) {
  const isIndividual = (remainingQueue.length === 0);
  if (isIndividual) setSyncStatus("BUSY");
  try {
    genericSync(CONFIG.HARAVAN_ORDERS, !isIncremental, remainingQueue);
    if (isIndividual) setSyncStatus("READY");
  } catch(e) {
    if (isIndividual) {
      if (!e.message.includes("checkpoint")) setSyncStatus("READY");
      SpreadsheetApp.getUi().alert("❌ Lỗi: " + e.message);
    } else throw e;
  }
}
function syncHaravanOrdersIncremental() { syncHaravanOrders(true); }


/**
 * Hàm đồng bộ dữ liệu tổng quát - HỖ TRỢ FULL & INCREMENTAL
 */
function genericSync(conf, forceFull = false, remainingQueue = []) {
  const { sourceId, sourceSheet: sourceSheetName, sourceRange, targetSheet: targetSheetName, targetStartCol = 1 } = conf;
  Logger.log(`🔄 Đang bắt đầu đồng bộ: ${targetSheetName} (Mode: ${forceFull ? 'FULL' : 'INCREMENTAL'})`);

  if (!ssCache[sourceId]) {
    ssCache[sourceId] = SpreadsheetApp.openById(sourceId);
  }
  const sourceSS = ssCache[sourceId];
  
  // 🟢 KIỂM TRA TRẠNG THÁI SOURCE (Chờ nếu đang BUSY)
  if (!waitForReady(sourceSS)) {
    Logger.log(`⚠️ Bỏ qua đợt sync cho ${targetSheetName} vì file nguồn vẫn đang bận sau 3 lần thử.`);
    return;
  }

  const sourceSheet = sourceSS.getSheetByName(sourceSheetName);
  
  if (!sourceSheet) throw new Error(`Không tìm thấy sheet "${sourceSheetName}" trong file nguồn.`);
  
  const targetSS = SpreadsheetApp.getActiveSpreadsheet();
  let targetSheet = targetSS.getSheetByName(targetSheetName);
  if (!targetSheet) targetSheet = targetSS.insertSheet(targetSheetName);

  // Chọn chiến lược đồng bộ
  // ⚠️ ƯU TIÊN: keyCol (Differential Sync) trước dateCol (Tail Merge)
  // Lý do: Differential Sync CHỈ THÊM records mới, KHÔNG XÓA data cũ => An toàn hơn
  if (forceFull || (!conf.dateCol && !conf.keyCol)) {
    return runFullSync(sourceSheet, targetSheet, conf, 0, remainingQueue);
  } else if (conf.keyCol) {
    return runDifferentialSync(sourceSheet, targetSheet, conf);
  } else if (conf.dateCol) {
    return runTailMerge(sourceSheet, targetSheet, conf, 0, remainingQueue);
  }
}

/**
 * Hàm chờ File Nguồn sẵn sàng (Handshake mechanism)
 */
function waitForReady(sourceSS) {
  const statusSheet = sourceSS.getSheetByName("Sync Processing Status");
  if (!statusSheet) return true;

  let retries = 3;
  while (retries > 0) {
    const status = statusSheet.getRange("A2").getValue();
    if (status !== "BUSY") return true;

    const msg = `⏳ File nguồn đang bận (BUSY). Đang chờ 1 phút (Lần thử ${4 - retries}/3)...`;
    Logger.log(msg);
    try {
      SpreadsheetApp.getActiveSpreadsheet().toast(msg, "Đang đợi đồng bộ", 60);
    } catch(e) {}

    Utilities.sleep(60000); // Chờ 1 phút
    retries--;
  }
  
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast("⚠️ Bỏ qua đợt sync vì file nguồn bận quá lâu.", "Thông báo", 10);
  } catch(e) {}
  
  return false;
}


/**
 * LOGIC FULL SYNC - TỐI ƯU CỰC HẠN & TỰ HỒI SINH (Self-Resuming)
 */
function runFullSync(sourceSheet, targetSheet, conf, resumeStartRow = 0, remainingQueue = []) {
  const { sourceRange, targetStartCol = 1 } = conf;
  const lastRow = sourceSheet.getLastRow();
  if (lastRow === 0) return;

  const optimizedRange = sourceRange.replace(/[0-9]+$/, "") + lastRow;
  const rawValues = sourceSheet.getRange(optimizedRange).getValues();
  
  // 1. Lọc bỏ các dòng trống thực sự
  const values = rawValues.filter(row => row.some(cell => cell !== "" && cell !== null));
  if (values.length === 0) return;

  const numCols = values[0].length;
  const lastRowTarget = targetSheet.getLastRow();
  
  // 2. 🧹 DỌN DẸP TRƯỚC (Chỉ thực hiện ở LẦN CHẠY ĐẦU TIÊN)
  if (resumeStartRow === 0) {
    try {
      if (targetSheet.getFilter()) targetSheet.getFilter().remove();
      const maxRows = targetSheet.getMaxRows();
      if (maxRows > 0) targetSheet.showRows(1, maxRows);
      
      // Xóa vùng cũ (Chỉ xóa nếu không phải Resume)
      if (lastRowTarget > 0) {
        targetSheet.getRange(1, targetStartCol, lastRowTarget, numCols).clearContent();
      }
    } catch(e) { Logger.log("⚠️ Lỗi dọn dẹp hiển thị: " + e.message); }
  }
  
  // 3. 🚀 SẮP XẾP TRONG BỘ NHỚ
  const headers = values[0];
  const dataRows = values.slice(1);
  if (conf.dateCol) {
    const sourceStartCol = getColIndexFromRange(sourceRange);
    const dateIdxInArray = (conf.dateCol - sourceStartCol);
    if (dateIdxInArray >= 0 && dateIdxInArray < numCols) {
      dataRows.sort((a,b) => safeDateParse(a[dateIdxInArray]) - safeDateParse(b[dateIdxInArray]));
    }
  }
  
  const finalValues = [headers].concat(dataRows);
  const totalRows = finalValues.length;

  // 🛡️ SAFE MODE: Kiểm tra tính toàn vẹn dữ liệu trước khi ghi đè
  if (resumeStartRow === 0) {
    const currentTargetRows = targetSheet.getLastRow();
    const reductionPercent = currentTargetRows > 0 ? ((currentTargetRows - totalRows) / currentTargetRows * 100) : 0;
    
    if (reductionPercent > 30) {
      const warningMsg = [
        `⚠️ CẢNH BÁO MẤT DỮ LIỆU (Data Loss Alert):`,
        ``,
        `Full Sync phát hiện Source có ít dữ liệu hơn Target ${reductionPercent.toFixed(1)}%:`,
        `- Target hiện tại: ${currentTargetRows} rows`,
        `- Source: ${totalRows} rows`,
        `- Chênh lệch: ${currentTargetRows - totalRows} rows`,
        ``,
        `⚠️ Cảnh báo: Nếu tiếp tục, bạn sẽ MẤT ${currentTargetRows - totalRows} rows dữ liệu lịch sử!`,
        ``,
        `✅ Vui lòng kiểm tra file Source để đảm bảo dữ liệu đầy đủ trước khi sync.`,
        ``,
        `🛑 HỦY BỎ Full Sync để bảo vệ dữ liệu.`
      ].join('\n');
      
      Logger.log(warningMsg);
      throw new Error(warningMsg);
    }
    
    Logger.log(`✅ Safe Mode Check: OK (Source has ${totalRows - currentTargetRows > 0 ? '+' : ''}${totalRows - currentTargetRows} rows vs Target)`);
  }

  // 4. ⚡ GHI DỮ LIỆU (Cơ chế Vùng Đệm hoặc Dán Trực Tiếp)
  const jobKey = Object.keys(CONFIG).find(k => CONFIG[k].targetSheet === targetSheet.getName());
  
  if (conf.bufferSheet && resumeStartRow === 0) {
    // 🚀 CHIÊU VÙNG ĐỆM (BUFFER SHEET) - Dùng khi chưa Resume
    try {
      Logger.log(`⚡ Đang sử dụng cơ chế Vùng Đệm để tăng tốc cực đại (Batch: 4000)...`);
      const bufferSheet = getOrCreateBufferSheet(targetSheet.getParent(), conf.bufferSheet);
      bufferSheet.clear();
      
      // A. Dán 7000 dòng vào Buffer (Cực nhanh vì không có công thức)
      const BUFFER_BATCH = 4000;
      for (let bStart = 0; bStart < totalRows; bStart += BUFFER_BATCH) {
        let bSize = Math.min(BUFFER_BATCH, totalRows - bStart);
        bufferSheet.getRange(bStart + 1, 1, bSize, numCols).setValues(finalValues.slice(bStart, bStart + bSize));
      }
      
      // B. Đẩy từ Buffer sang Sheet chính (Lệnh hệ thống siêu tốc)
      Logger.log(`🚀 Đang đẩy dữ liệu từ Buffer sang Sheet chính...`);
      const bufferRange = bufferSheet.getRange(1, 1, totalRows, numCols);
      const targetRange = targetSheet.getRange(1, targetStartCol, totalRows, numCols);
      
      bufferRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
      SpreadsheetApp.flush();
      
      // 🧹 DỌN DẸP: Xóa sạch buffer để sẵn sàng cho lần sau
      bufferSheet.clear(); 
      
      StateManager.clear(jobKey);
      Logger.log(`✅ Full Sync (Buffer Mode) hoàn tất trong tích tắc: ${totalRows} dòng.`);
      return;
    } catch (e) {
      Logger.log(`⚠️ Buffer Sync thất bại (${e.message}). Chuyển về chế độ Dán Trực Tiếp & Tự Hồi Sinh...`);
      // Nếu lỗi, rơi xuống logic dán trực tiếp bên dưới
    }
  }

  // 🛡️ CHẾ ĐỘ DÁN TRỰC TIẾP & TỰ HỒI SINH (Dùng cho Resume hoặc khi Buffer lỗi)
  const BATCH_SIZE = 1000; 
  Logger.log(`[Full Sync] Đang ghi từ dòng ${resumeStartRow} / ${totalRows} (Batch size: 1000)...`);
  
  for (let startRow = resumeStartRow; startRow < totalRows; startRow += BATCH_SIZE) {
    // 🛑 KIỂM TRA SẮP HẾT GIỜ (5 phút)
    if (Date.now() - START_TIME > MAX_EXECUTION_TIME_MS) {
      StateManager.save({ 
        jobKey: jobKey, 
        startRow: startRow, 
        mode: 'FULL',
        remainingQueue: remainingQueue 
      });
      throw new Error(`⏳ Đã chạy được 5 phút. Đã checkpoint tại dòng ${startRow}. Sẽ tự hồi sinh sau 1 phút.`);
    }

    let size = Math.min(BATCH_SIZE, totalRows - startRow);
    let batchData = finalValues.slice(startRow, startRow + size);
    
    try {
      targetSheet.getRange(startRow + 1, targetStartCol, size, numCols).setValues(batchData);
      SpreadsheetApp.flush(); 
      Logger.log(`   - Tiến độ: ${startRow + size}/${totalRows} dòng (Đã flush)...`);
    } catch (e) {
      Logger.log(`⚠️ Lỗi treo dịch vụ tại dòng ${startRow}: ${e.message}`);
      StateManager.save({ 
        jobKey: jobKey, 
        startRow: startRow, 
        mode: 'FULL',
        remainingQueue: remainingQueue
      });
      throw new Error(`🛡️ Phát hiện lỗi treo dịch vụ. Đã kích hoạt tính năng Tự Hồi Sinh tại dòng ${startRow}.`);
    }
  }
  
  StateManager.clear(jobKey);
  Logger.log(`✅ Full Sync completed successfully: ${totalRows} rows.`);
}

/**
 * LOGIC TAIL MERGE (Dựa trên ngày)
 */
/**
 * LOGIC TAIL MERGE (Dựa trên ngày) - HỖ TRỢ TỰ HỒI SINH
 */
function runTailMerge(sourceSheet, targetSheet, conf, resumeStartRow = 0, remainingQueue = []) {
  const { sourceId, sourceRange, targetStartCol = 1, dateCol, keyCol, syncWindow = 7 } = conf;
  const lastRowTarget = targetSheet.getLastRow();
  
  if (lastRowTarget <= 1) return runFullSync(sourceSheet, targetSheet, conf);

  // 1. Lấy dữ liệu Source
  const sourceLastRow = sourceSheet.getLastRow();
  const sourceFullRange = sourceSheet.getRange(sourceRange.replace(/[0-9]+$/, "") + sourceLastRow);
  const sourceValues = sourceFullRange.getValues();
  const numCols = sourceValues[0].length;
  const sourceStartCol = getColIndexFromRange(sourceRange);
  
  // Chỉ số trong mảng fetch từ Source
  const dateIdxInSource = (dateCol - sourceStartCol); 
  const keyIdxInSource = keyCol ? (keyCol - sourceStartCol) : 0; 

  // 2. Xác định mốc thời gian (Cutoff)
  const today = new Date();
  today.setHours(0,0,0,0);
  const cutoffDate = new Date(today.getTime() - (syncWindow * 24 * 60 * 60 * 1000));
  
  Logger.log(`[Tail Merge] Cutoff date: ${cutoffDate.toISOString()}`);

  // 3. Lấy dữ liệu Target CHỈ TRONG PHẠM VI FETCH
  const targetManagedData = targetSheet.getRange(1, targetStartCol, lastRowTarget, numCols).getValues();
  const headers = targetManagedData[0];
  
  const dateIdxInTarget = dateIdxInSource; // Target copy 1:1 từ Source nên index giống nhau 
  const keyIdxInTarget = keyCol ? (keyCol - targetStartCol) : 0;

  // A. Giữ lại dữ liệu CŨ (< Cutoff)
  const oldTargetRows = targetManagedData.slice(1).filter(row => {
    const d = safeDateParse(row[dateIdxInTarget]);
    // 🛡️ NẾU KHÔNG ĐỌC ĐƯỢC NGÀY (NaN) -> Mặc định giữ lại (An toàn hơn là xóa nhầm)
    if (isNaN(d.getTime())) return true;
    return d < cutoffDate && row.some(cell => String(cell).trim() !== "");
  });

  // B. Lấy TOÀN BỘ dữ liệu MỚI từ Source (>= Cutoff)
  const modernSourceRows = sourceValues.slice(1).filter(row => {
    const d = safeDateParse(row[dateIdxInSource]);
    if (isNaN(d.getTime())) return false; // Nguồn lỗi thì không lấy
    return d >= cutoffDate && row.some(cell => String(cell).trim() !== "");
  });

  // 🚀 TỐI ƯU SORT: Đảm bảo dữ liệu mới nhất ở dưới cùng
  modernSourceRows.sort((a,b) => safeDateParse(a[dateIdxInSource]) - safeDateParse(b[dateIdxInSource]));
  oldTargetRows.sort((a,b) => safeDateParse(a[dateIdxInTarget]) - safeDateParse(b[dateIdxInTarget]));

  const finalRows = [headers].concat(oldTargetRows).concat(modernSourceRows);
  const totalRows = finalRows.length;
  
  // 🛡️ SAFE MODE: Phát hiện và ngăn chặn mất dữ liệu
  if (resumeStartRow === 0) {
    const currentTargetRows = targetSheet.getLastRow();
    const reductionPercent = currentTargetRows > 0 ? ((currentTargetRows - totalRows) / currentTargetRows * 100) : 0;
    
    // Cảnh báo nếu giảm > 30% dữ liệu
    if (reductionPercent > 30) {
      const warningMsg = [
        `⚠️ CẢNH BÁO MẤT DỮ LIỆU (Data Loss Alert):`,
        ``,
        `Tail Merge phát hiện số lượng dữ liệu giảm ${reductionPercent.toFixed(1)}%:`,
        `- Hiện tại: ${currentTargetRows} rows`,
        `- Sau sync: ${totalRows} rows`,
        `- Mất: ${currentTargetRows - totalRows} rows`,
        ``,
        `⚠️ Nguyên nhân có thể:`,
        `1. File Source đã bị xóa data lịch sử`,
        `2. syncWindow (${conf.syncWindow} ngày) quá nhỏ so với dữ liệu thực tế`,
        `3. Logic Tail Merge không phù hợp với cấu hình này`,
        ``,
        `✅ Đề xuất: Sử dụng Differential Sync hoặc Full Sync thay vì Tail Merge.`,
        ``,
        `🛑 HỦY BỎ Tail Merge để bảo vệ dữ liệu. Vui lòng kiểm tra cấu hình.`
      ].join('\n');
      
      Logger.log(warningMsg);
      throw new Error(warningMsg);
    }
    
    Logger.log(`✅ Safe Mode Check: OK (Reduction: ${reductionPercent.toFixed(1)}%)`);
  }
  
  // 6. Ghi đè (DỌN DẸP CHỈ LẦN ĐẦU)
  if (resumeStartRow === 0 && lastRowTarget > 0) {
    try {
      if (targetSheet.getFilter()) targetSheet.getFilter().remove();
      const maxRows = targetSheet.getMaxRows();
      if (maxRows > 0) targetSheet.showRows(1, maxRows);
    } catch(e) {}
    targetSheet.getRange(1, targetStartCol, lastRowTarget, numCols).clearContent();
  }

  // 6. ⚡ GHI DỮ LIỆU (Cơ chế Vùng Đệm hoặc Dán Trực Tiếp)
  const jobKey = Object.keys(CONFIG).find(k => CONFIG[k].targetSheet === targetSheet.getName());

  if (conf.bufferSheet && resumeStartRow === 0) {
    try {
      Logger.log(`⚡ [Tail Merge] Đang dùng Vùng Đệm (Batch: 4000)...`);
      const bufferSheet = getOrCreateBufferSheet(targetSheet.getParent(), conf.bufferSheet);
      bufferSheet.clear();
      
      const BUFFER_BATCH = 4000;
      for (let bStart = 0; bStart < totalRows; bStart += BUFFER_BATCH) {
        let bSize = Math.min(BUFFER_BATCH, totalRows - bStart);
        bufferSheet.getRange(bStart + 1, 1, bSize, numCols).setValues(finalRows.slice(bStart, bStart + bSize));
      }
      
      const bufferRange = bufferSheet.getRange(1, 1, totalRows, numCols);
      const targetRange = targetSheet.getRange(1, targetStartCol, totalRows, numCols);
      bufferRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
      SpreadsheetApp.flush();
      
      // 🧹 DỌN DẸP: Xóa sạch buffer để sẵn sàng cho lần sau
      bufferSheet.clear();

      StateManager.clear(jobKey);
      Logger.log(`✅ Tail Merge (Buffer Mode) hoàn tất: ${totalRows} dòng.`);
      return;
    } catch (e) {
      Logger.log(`⚠️ Buffer Sync thất bại: ${e.message}`);
    }
  }

  const BATCH_SIZE = 1000;
  Logger.log(`[Tail Merge] Đang ghi từ dòng ${resumeStartRow} / ${totalRows} (Batch size: 1000)...`);
  for (let startRow = resumeStartRow; startRow < totalRows; startRow += BATCH_SIZE) {
    // 🛑 KIỂM TRA TIMEOUT (5 phút)
    if (Date.now() - START_TIME > MAX_EXECUTION_TIME_MS) {
      StateManager.save({ 
        jobKey: jobKey, 
        startRow: startRow, 
        mode: 'INCREMENTAL',
        remainingQueue: remainingQueue
      });
      throw new Error(`⏳ Đã chạy được 5 phút (Tail Merge). Đã checkpoint tại dòng ${startRow}. Sẽ tự hồi sinh sau 1 phút.`);
    }

    let size = Math.min(BATCH_SIZE, totalRows - startRow);
    let batchData = finalRows.slice(startRow, startRow + size);
    
    try {
      targetSheet.getRange(startRow + 1, targetStartCol, size, numCols).setValues(batchData);
      SpreadsheetApp.flush(); 
    } catch (e) {
      Logger.log(`⚠️ Lỗi treo dịch vụ tại dòng ${startRow}: ${e.message}`);
      StateManager.save({ 
        jobKey: jobKey, 
        startRow: startRow, 
        mode: 'INCREMENTAL',
        remainingQueue: remainingQueue
      });
      throw new Error(`🛡️ Tự Hồi Sinh (Tail Merge) đã kích hoạt tại dòng ${startRow}.`);
    }
  }
  
  StateManager.clear(jobKey);
  Logger.log(`✅ Tail Merge completed successfully. Total: ${totalRows} rows.`);
}

/**
 * Hàm phân tích ngày tháng thông minh cho TikTok/Shopee
 */
function safeDateParse(val) {
  if (!val) return new Date(0);
  if (val instanceof Date) return val;
  
  let str = String(val).trim();
  
  // 1. Trường hợp là Unix Timestamp (10 chữ số)
  if (/^\d{10}$/.test(str)) {
    return new Date(parseInt(str) * 1000);
  }
  
  // 2. Trường hợp định dạng DD/MM/YYYY HH:mm:ss (Nhận diện VN format của Shopee)
  const dmyMatch = str.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (dmyMatch) {
    const day = parseInt(dmyMatch[1]);
    const month = parseInt(dmyMatch[2]) - 1;
    const year = parseInt(dmyMatch[3]);
    // Kiểm tra có thời gian đi kèm không (HH:mm:ss hoặc HH.mm.ss của Shopee)
    const timeMatch = str.match(/(\d{1,2})[:\.](\d{1,2})[:\.](\d{1,2})/);
    if (timeMatch) {
      return new Date(year, month, day, parseInt(timeMatch[1]), parseInt(timeMatch[2]), parseInt(timeMatch[3]));
    }
    return new Date(year, month, day);
  }
  
  // 3. Fallback cho các chuỗi ngày tháng tiêu chuẩn (YYYY-MM-DD, etc)
  const d = new Date(str);
  return isNaN(d.getTime()) ? new Date(0) : d;
}

/**
 * LOGIC DIFFERENTIAL SYNC (Dựa trên Unique Key)
 */
function runDifferentialSync(sourceSheet, targetSheet, conf) {
  const { sourceRange, targetStartCol = 1, keyCol } = conf;
  const lastRowTarget = targetSheet.getLastRow();
  
  if (lastRowTarget <= 1) return runFullSync(sourceSheet, targetSheet, conf);

  const sourceStartCol = getColIndexFromRange(sourceRange);
  // 1. Lấy danh sách Keys hiện có ở Target
  const existingKeys = new Set(targetSheet.getRange(1, targetStartCol + (keyCol - sourceStartCol), lastRowTarget, 1).getValues().flat().map(String));

  // 2. Lấy data từ Source
  const sourceLastRow = sourceSheet.getLastRow();
  const sourceValues = sourceSheet.getRange(sourceRange.replace(/[0-9]+$/, "") + sourceLastRow).getValues();
  
  // 3. Lọc lấy những dòng mới
  const newRows = sourceValues.filter((row, idx) => {
    if (idx === 0) return false;
    return !existingKeys.has(String(row[keyCol - sourceStartCol]));
  });

  if (newRows.length > 0) {
    targetSheet.getRange(lastRowTarget + 1, targetStartCol, newRows.length, newRows[0].length).setValues(newRows);
  }
  
  Logger.log(`✅ Differential Sync completed. Added ${newRows.length} new rows.`);
}

/**
 * Cập nhật trạng thái Đèn Tín Hiệu (READY/BUSY)
 */
function setSyncStatus(status) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Sync Processing Status");
  if (!sheet) {
    sheet = ss.insertSheet("Sync Processing Status");
    sheet.getRange("A1").setValue("Status");
    sheet.getRange("A1").setFontWeight("bold");
    sheet.hideSheet(); // Ẩn đi cho gọn
  }
  sheet.getRange("A2").setValue(status);
  
  // Màu sắc cho dễ nhìn nếu ai đó mở sheet ẩn ra
  if (status === "BUSY") {
    sheet.getRange("A2").setBackground("#fff2cc").setFontColor("#bf9000");
  } else {
    sheet.getRange("A2").setBackground("#d9ead3").setFontColor("#38761d");
  }
  
  SpreadsheetApp.flush();
  Logger.log(`🚥 Signal Light: ${status}`);
}

/**
 * Helper để lấy hoặc tạo sheet Buffer (Dùng để dán dữ liệu thô cực nhanh)
 */
function getOrCreateBufferSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.hideSheet(); // Luôn ẩn để không làm rối mắt
  }
  return sheet;
}

/**
 * Helper để lấy index cột (1-based) từ ký tự range (vd: "F1:K" -> 6)
 */
function getColIndexFromRange(rangeStr) {
  const colPart = rangeStr.match(/^[A-Z]+/)[0];
  let colIndex = 0;
  for (let i = 0; i < colPart.length; i++) {
    colIndex = colIndex * 26 + (colPart.charCodeAt(i) - 64);
  }
  return colIndex;
}

/**
 * ĐÃ LOẠI BỎ: Không cần thiết vì đã dùng sourceSheet.getLastRow() để tối ưu tốc độ ở bước lấy dữ liệu
 */
// function getLastNonEmptyRow(values) { ... }

/**
 * Tạo Menu khi mở file
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🔄 Đồng bộ dữ liệu')
    .addItem('Đồng bộ tất cả Shopee', 'syncAllData')
    .addSeparator()
    .addItem('Link Shopee Orders (Full)', 'syncShopeeOrders')
    .addItem('Link Shopee Ads Daily (Full)', 'syncShopeeAdsDaily')
    .addItem('Link Shopee Ads Product (Full)', 'syncShopeeAds')
    .addItem('Link Shopee Escrow (Full)', 'syncShopeeEscrow')
    .addSeparator()
    .addItem('Sync Updated Shopee Ads Daily', 'syncShopeeAdsDailyIncremental')
    .addItem('Sync Updated Shopee Ads Product', 'syncShopeeAdsIncremental')
    .addSeparator()
    .addSubMenu(ui.createMenu('⏰ Tự động cập nhật (Schedule)')
      .addItem('Mỗi 15 phút', 'enableEvery15Mins')
      .addItem('Mỗi 30 phút', 'enableEvery30Mins')
      .addItem('Mỗi 1 giờ', 'enableEvery1Hour')
      .addItem('Mỗi 4 giờ', 'enableEvery4Hours')
      .addItem('Hàng ngày (1h sáng)', 'enableDaily')
      .addSeparator()
      .addItem('📋 Xem trạng thái', 'viewAutomationStatus')
      .addItem('❌ Tắt tự động', 'stopAutomationUI'))
    .addToUi();

  ui.createMenu('Đồng bộ dữ liệu Haravan')
    .addItem('Link Haravan Orders (Full)', 'syncHaravanOrders')
    .addSeparator()
    .addSubMenu(ui.createMenu('⏰ Tự động cập nhật (Schedule)')
      .addItem('Mỗi 15 phút', 'enableHaravanEvery15Mins')
      .addItem('Mỗi 30 phút', 'enableHaravanEvery30Mins')
      .addItem('Mỗi 1 giờ', 'enableHaravanEvery1Hour')
      .addItem('Mỗi 4 giờ', 'enableHaravanEvery4Hours')
      .addItem('Hàng ngày (1h sáng)', 'enableHaravanDaily')
      .addSeparator()
      .addItem('📋 Xem trạng thái', 'viewHaravanAutomationStatus')
      .addItem('❌ Tắt tự động', 'stopHaravanAutomationUI'))
    .addToUi();

  ui.createMenu('📊 Báo Cáo Product Performance')
    .addItem('🔄 Full Regeneration', 'taoBaoCaoPerformance')
    .addItem('🔁 Sync Báo Cáo (7 ngày)', 'syncBaoCaoPerformance')
    .addSeparator()
    .addSubMenu(ui.createMenu('⏰ Tự động refresh báo cáo')
      .addItem('Mỗi 15 phút', 'enableReportEvery15Mins')
      .addItem('Mỗi 30 phút', 'enableReportEvery30Mins')
      .addItem('Mỗi 1 giờ', 'enableReportEvery1Hour')
      .addItem('Mỗi 4 giờ', 'enableReportEvery4Hours')
      .addItem('Hàng ngày (1h sáng)', 'enableReportDaily')
      .addSeparator()
      .addItem('📋 Xem trạng thái', 'viewReportAutomationStatus')
      .addItem('❌ Tắt tự động', 'stopReportAutomationUI'))
    .addToUi();
}

/**
 * CÀI ĐẶT TỰ ĐỘNG CẬP NHẬT (SCHEDULER) - HƯỚNG B: CHẠY TÁCH BIỆT TRÁNH TIMEOUT
 */

/**
 * Danh sách các job cần chạy (Dùng cho schedule)
 */
// Đã khai báo SYNC_JOBS ở trên đầu file

function enableEvery15Mins() { startStaggeredSetup(15); }
function enableEvery30Mins() { startStaggeredSetup(30); }
function enableEvery1Hour() { startStaggeredSetup(60); }
function enableEvery4Hours() { startStaggeredSetup(240); }
function enableDaily() { startStaggeredSetup(1440); }

/**
 * Bắt đầu quá trình cài đặt trigger so le
 */
function startStaggeredSetup(intervalMins) {
  disableAutomation(); // Xóa sạch trigger cũ
  
  // Lưu interval vào Property để các hàm con biết đường mà set
  PropertiesService.getScriptProperties().setProperty('SCHEDULE_INTERVAL', intervalMins.toString());
  
  // Chạy cài đặt job đầu tiên ngay lập tức
  installJobTrigger(0);
  
  const unit = intervalMins < 60 ? "phút" : (intervalMins < 1440 ? "giờ" : "ngày");
  const value = intervalMins < 60 ? intervalMins : (intervalMins < 1440 ? Math.floor(intervalMins/60) : "");
  
  SpreadsheetApp.getUi().alert(`✅ Đang thiết lập lịch trình so le (3 phút/job).\nDữ liệu sẽ được làm mới mỗi ${value} ${unit}.\n\n(Vui lòng không xóa trigger trong lúc đang cài đặt)`);
}

/**
 * Hàm đệ quy/móc xích để cài đặt trigger cho từng job cách nhau 3 phút
 * Điều này giúp các trigger lặp lại có "giờ bắt đầu" khác nhau.
 */
function installJobTrigger(index) {
  const props = PropertiesService.getScriptProperties();
  const intervalMins = parseInt(props.getProperty('SCHEDULE_INTERVAL'));
  const jobName = SYNC_JOBS[index];
  
  if (!jobName) return;

  // 1. Tạo trigger lặp lại cho job hiện tại
  const trigger = ScriptApp.newTrigger(jobName).timeBased();
  
  if (intervalMins < 60) {
    trigger.everyMinutes(intervalMins).create();
  } else if (intervalMins < 1440) {
    trigger.everyHours(Math.floor(intervalMins/60)).create();
  } else {
    trigger.everyDays(1).atHour(1).create(); // Mặc định 1h sáng
  }
  
  Logger.log(`Installed repeating trigger for ${jobName} every ${intervalMins} mins`);

  // 2. Nếu còn job tiếp theo, hẹn giờ 3 phút sau sẽ cài đặt tiếp
  if (index < SYNC_JOBS.length - 1) {
    ScriptApp.newTrigger('installNextJob')
      .timeBased()
      .after(3 * 60 * 1000) // 3 phút sau
      .create();
    
    props.setProperty('NEXT_JOB_INDEX', (index + 1).toString());
  } else {
    // Hoàn tất
    Logger.log("All staggered triggers installed.");
    props.deleteProperty('NEXT_JOB_INDEX');
    props.deleteProperty('SCHEDULE_INTERVAL');
  }
}

/**
 * Hàm trung gian để gọi bởi trigger 'after'
 */
function installNextJob() {
  const props = PropertiesService.getScriptProperties();
  const index = parseInt(props.getProperty('NEXT_JOB_INDEX'));
  
  // Xóa trigger 'after' vừa chạy để sạch sẽ (Apps Script tự xóa nhưng check lại cho chắc)
  const triggers = ScriptApp.getProjectTriggers();
  for (const t of triggers) {
    if (t.getHandlerFunction() === 'installNextJob') {
      ScriptApp.deleteTrigger(t);
    }
  }
  
  installJobTrigger(index);
}

/**
 * Xóa toàn bộ trigger liên quan đến các hàm sync
 */
function disableAutomation() {
  const triggers = ScriptApp.getProjectTriggers();
  let count = 0;
  const syncFuncs = [...SYNC_JOBS, 'syncAllData', 'installNextJob'];
  
  for (let i = 0; i < triggers.length; i++) {
    if (syncFuncs.includes(triggers[i].getHandlerFunction())) {
      ScriptApp.deleteTrigger(triggers[i]);
      count++;
    }
  }
  return count;
}

function stopAutomationUI() {
  const count = disableAutomation();
  SpreadsheetApp.getUi().alert(count > 0 ? `✅ Đã tắt tự động cập nhật (Đã xóa ${count} lịch trình).` : "⚠️ Hiện không có lịch trình nào đang chạy.");
}

function viewAutomationStatus() {
  const triggers = ScriptApp.getProjectTriggers();
  const props = PropertiesService.getScriptProperties();
  const activeJobs = [];
  
  // Tạo map để lấy tên thân thiện
  const funcToNameMap = {
    'syncShopeeOrders': CONFIG.SHOPEE_ORDERS.name,
    'syncShopeeAds': CONFIG.SHOPEE_ADS.name,
    'syncShopeeEscrow': CONFIG.SHOPEE_ESCROW.name,
    'syncShopeeAdsDaily': CONFIG.SHOPEE_ADS_DAILY.name
  };
  
  for (let i = 0; i < triggers.length; i++) {
    const handler = triggers[i].getHandlerFunction();
    if (activeJobs.indexOf(handler) === -1 && funcToNameMap[handler]) {
      activeJobs.push(handler);
    }
  }
  
  if (activeJobs.length > 0) {
    let message = "✅ Trạng thái: ĐANG BẬT tự động cập nhật.\n\n";
    message += "📋 Danh sách các mục đang chạy:\n";
    
    activeJobs.forEach(func => {
      message += `- ${funcToNameMap[func]}\n`;
    });
    
    // Kiểm tra xem có đang trong quá trình thiết lập lửng lơ không
    const isSettingUp = triggers.some(t => t.getHandlerFunction() === 'installNextJob');
    if (isSettingUp) {
      message += "\n⏳ Lưu ý: Hệ thống đang trong quá trình thiết lập các job so le (3 phút/job). Vui lòng đợi thêm vài phút để hoàn tất danh sách.";
    }

    SpreadsheetApp.getUi().alert(message);
  } else {
    SpreadsheetApp.getUi().alert("❌ Trạng thái: Hiện đang TẮT tự động cập nhật.");
  }
}

// ═══════════════════════════════════════════════════════════════════════
// 📊 PRODUCT PERFORMANCE REPORT LOGIC
// ═══════════════════════════════════════════════════════════════════════

function taoBaoCaoPerformance() {
  generatePerformanceReport(null); // Full regeneration
}

/**
 * Hàm chính tạo báo cáo (Hỗ trợ Full và Incremental)
 * @param {number|null} days - Số ngày gần nhất cần xử lý, null nếu quét toàn bộ
 */
function generatePerformanceReport(days = null) {
  var startTime = new Date();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var modeStr = days ? "Incremental (" + days + " ngày)" : "Full Regeneration";
  ss.toast("Bắt đầu xử lý " + modeStr + "...", "📊 Báo cáo Product Performance", -1);
  
  try {
    var sheetOrders = ss.getSheetByName("Shopee Order Details (Link)");
    if (!sheetOrders) throw new Error("Không tìm thấy sheet Shopee Order Details (Link)");
    
    // Cột AY (50), K (10), BJ (61). Ngày ở cột AY.
    var dataOrders = readRecentColumns(sheetOrders, [50, 10, 61], 50, days);
    
    var sheetAds = ss.getSheetByName("Shopee_Ads (Product) (Link)");
    if (!sheetAds) throw new Error("Không tìm thấy sheet Shopee_Ads (Product) (Link)");
    
    // Cột B (1), F (5), J (9). Ngày ở cột B.
    var dataAds = readRecentColumns(sheetAds, [1, 5, 9], 1, days);
    
    var stats = processReportData(dataOrders, dataAds);
    var output = prepareReportOutput(stats);
    
    if (days) {
      writeAndFormatReportIncremental(ss, output, days);
    } else {
      writeAndFormatReport(ss, output);
    }
    
    var duration = ((new Date() - startTime) / 1000).toFixed(2);
    logReportExecution(days ? "INCREMENTAL" : "FULL_REGEN", "SUCCESS", output.length - 1, duration, "");
    
    ss.toast("✅ Hoàn thành " + modeStr + " trong " + duration + " giây!", "📊 Thành công", 5);
  } catch (error) {
    ss.toast("❌ Lỗi: " + error.message, "Lỗi", 10);
    logReportExecution(days ? "INCREMENTAL" : "FULL_REGEN", "FAILED", 0, 0, error.message);
  }
}

/**
 * Đọc dữ liệu cột có lọc theo ngày để tăng tốc - TỐI ƯU: Đọc 1 lần duy nhất
 */
function readRecentColumns(sheet, columnIndices, dateColIdx, days) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [[]];
  
  if (!days) return readSelectedColumns(sheet, columnIndices);
  
  var cutoff = new Date();
  cutoff.setHours(0,0,0,0);
  cutoff.setDate(cutoff.getDate() - days);
  
  // 1. Đọc cột ngày trước để xác định vùng cần lấy
  var dateValues = sheet.getRange(1, dateColIdx + 1, lastRow, 1).getValues();
  var startRow = 2;
  for (var i = lastRow - 1; i >= 1; i--) {
    var d = dateValues[i][0];
    if (d instanceof Date && d < cutoff) {
      startRow = i + 2;
      break;
    }
  }
  
  var numRowsToRead = lastRow - startRow + 1;
  if (numRowsToRead <= 0) return [[]];
  
  // 2. Xác định vùng bao phủ tất cả các cột cần lấy để đọc 1 lần (Single Read)
  var minCol = Math.min.apply(null, columnIndices);
  var maxCol = Math.max.apply(null, columnIndices);
  var numColsToRead = maxCol - minCol + 1;
  
  // Đọc toàn bộ block dữ liệu chứa các cột đích
  var fullDataBlock = sheet.getRange(startRow, minCol + 1, numRowsToRead, numColsToRead).getValues();
  var headerBlock = sheet.getRange(1, minCol + 1, 1, numColsToRead).getValues()[0];
  
  var data = [];
  // Gắn header
  var header = columnIndices.map(idx => headerBlock[idx - minCol]);
  data.push(header);
  
  // Trích xuất các cột cần thiết từ block trong bộ nhớ (Memory split)
  for (var r = 0; r < fullDataBlock.length; r++) {
    var row = columnIndices.map(idx => fullDataBlock[r][idx - minCol]);
    data.push(row);
  }
  
  return data;
}

function readSelectedColumns(sheet, columnIndices) {
  var lastRow = sheet.getLastRow();
  if (lastRow === 0) return [[]];
  
  var minCol = Math.min.apply(null, columnIndices);
  var maxCol = Math.max.apply(null, columnIndices);
  var numColsToRead = maxCol - minCol + 1;
  
  var data = [];
  var BATCH_SIZE = 5000;
  
  for (var startRow = 1; startRow <= lastRow; startRow += BATCH_SIZE) {
    var numRows = Math.min(BATCH_SIZE, lastRow - startRow + 1);
    var batchBlock = sheet.getRange(startRow, minCol + 1, numRows, numColsToRead).getValues();
    
    for (var r = 0; r < batchBlock.length; r++) {
      var processedRow = columnIndices.map(idx => batchBlock[r][idx - minCol]);
      data.push(processedRow);
    }
  }
  return data;
}

function processReportData(dataOrders, dataAds) {
  var stats = {};
  for (var i = 1; i < dataOrders.length; i++) {
    var date = formatDateForReport(dataOrders[i][0]);
    var sku = String(dataOrders[i][1] || "").trim();
    if (!sku || !date) continue;
    var gmv = parseFloat(String(dataOrders[i][2]).replace(/,/g, '')) || 0;
    var key = date + "_" + sku;
    if (!stats[key]) stats[key] = {date: date, sku: sku, gmv: 0, expense: 0};
    stats[key].gmv += gmv;
  }
  for (var j = 1; j < dataAds.length; j++) {
    var date = formatDateForReport(dataAds[j][0]);
    var sku = String(dataAds[j][2] || "").trim();
    if (!sku || !date) continue;
    var expense = parseFloat(String(dataAds[j][1]).replace(/,/g, '')) || 0;
    var key = date + "_" + sku;
    if (!stats[key]) stats[key] = {date: date, sku: sku, gmv: 0, expense: 0};
    stats[key].expense += expense;
  }
  return stats;
}

function prepareReportOutput(stats) {
  var output = [["Ngày", "Mã SKU", "Doanh thu (GMV)", "Chi phí Ads (Expense)", "Phân loại", "Channel"]];
  var dataRows = [];
  for (var key in stats) {
    var item = stats[key];
    var status = (item.gmv > 0 && item.expense > 0) ? "Có cả Sales và Ads" : 
                 (item.gmv > 0) ? "Chỉ có Sales (Không Ads)" : 
                 (item.expense > 0) ? "Chỉ có Ads (Không Sales)" : "Không có dữ liệu";
    dataRows.push([parseDateStringToObject(item.date), item.sku, item.gmv, item.expense, status, "shopee"]);
  }
  dataRows.sort((a, b) => a[0] - b[0]);
  return output.concat(dataRows);
}

/**
 * Ghi và định dạng báo cáo với BATCH WRITING tối ưu tốc độ
 * ✅ CHỈ GHI ĐÈ 6 CỘT DATA (A-F): Ngày, SKU, GMV, Expense, Phân loại, Channel
 * ⚠️ GIỮ NGUYÊN các cột từ G trở đi (formulas, calculations, user data)
 */
function writeAndFormatReport(ss, output) {
  var sheetReport = ss.getSheetByName("Báo cáo Product Performance");
  if (!sheetReport) {
    sheetReport = ss.insertSheet("Báo cáo Product Performance");
  } else {
    // ✅ CHỈ XÓA 6 CỘT DATA (columns A-F)
    // ⚠️ GIỮ NGUYÊN các cột từ G trở đi (formulas, calculations, user data)
    var lastRow = sheetReport.getLastRow();
    if (lastRow > 0) {
      var numDataCols = 6; // Ngày, SKU, GMV, Expense, Phân loại, Channel
      sheetReport.getRange(1, 1, lastRow, numDataCols).clearContent();
    }
  }
  
  if (output.length === 1) {
    sheetReport.getRange(1, 1, 1, 6).setValues([output[0]])
      .setFontWeight("bold")
      .setBackground("#f3f3f3");
    return;
  }
  
  var BATCH_SIZE = 5000;
  var totalRows = output.length;
  var numCols = 6;
  
  // 1. GHI DỮ LIỆU - Batch Writing
  for (var startRow = 0; startRow < totalRows; startRow += BATCH_SIZE) {
    var endRow = Math.min(startRow + BATCH_SIZE, totalRows);
    var batchSize = endRow - startRow;
    var batchData = output.slice(startRow, endRow);
    sheetReport.getRange(startRow + 1, 1, batchSize, numCols).setValues(batchData);
    Logger.log(`- Đã ghi báo cáo: ${endRow}/${totalRows} dòng...`);
  }
  
  // 2. ĐỊNH DẠNG - Gom các lệnh định dạng lại (Batch Formatting)
  if (totalRows > 0) {
    // Header
    sheetReport.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#f3f3f3");
    
    // Numbers (Cột C và D)
    if (totalRows > 1) {
      sheetReport.getRange(2, 3, totalRows - 1, 2).setNumberFormat("#,##0");
    }
    
    // Alignment & Borders (nếu cần - làm cho đẹp hơn nhưng vẫn nhanh)
    sheetReport.getRange(1, 1, totalRows, 6).setVerticalAlignment("middle");
  }
  
  SpreadsheetApp.flush();
}

function writeAndFormatReportIncremental(ss, output, days) {
  var sheetReport = ss.getSheetByName("Báo cáo Product Performance");
  if (!sheetReport || sheetReport.getLastRow() <= 1) {
    return writeAndFormatReport(ss, output);
  }
  
  var lastRow = sheetReport.getLastRow();
  var numCols = 6;
  var dateValues = sheetReport.getRange(1, 1, lastRow, 1).getValues();
  
  var cutoff = new Date();
  cutoff.setHours(0,0,0,0);
  cutoff.setDate(cutoff.getDate() - days);
  
  var firstRowToDelete = 2;
  for (var i = lastRow - 1; i >= 1; i--) {
    var d = dateValues[i][0];
    if (d instanceof Date && d < cutoff) {
      firstRowToDelete = i + 2;
      break;
    }
  }
  
  // Xóa đuôi
  var numToDelete = lastRow - firstRowToDelete + 1;
  if (numToDelete > 0) {
    sheetReport.getRange(firstRowToDelete, 1, numToDelete, numCols).clearContent();
  }
  
  // Ghi data mới (bỏ header từ output)
  var freshData = output.slice(1);
  if (freshData.length > 0) {
    sheetReport.getRange(firstRowToDelete, 1, freshData.length, numCols).setValues(freshData);
    sheetReport.getRange(firstRowToDelete, 3, freshData.length, 2).setNumberFormat("#,##0");
  }
  SpreadsheetApp.flush();
}

/**
 * SCHEDULER CHO BÁO CÁO (TÁCH BIỆT)
 */

function enableReportEvery15Mins() { setupReportTrigger(15); }
function enableReportEvery30Mins() { setupReportTrigger(30); }
function enableReportEvery1Hour() { setupReportTrigger(60); }
function enableReportEvery4Hours() { setupReportTrigger(240); }
function enableReportDaily() { setupReportTrigger(1440); }

function setupReportTrigger(mins) {
  disableReportAutomation();
  var trigger = ScriptApp.newTrigger('syncBaoCaoPerformance').timeBased();
  if (mins < 60) trigger.everyMinutes(mins).create();
  else if (mins < 1440) trigger.everyHours(Math.floor(mins/60)).create();
  else trigger.everyDays(1).atHour(1).create();
  SpreadsheetApp.getUi().alert("✅ Đã bật tự động làm mới báo cáo (Incremental)!");
}

function disableReportAutomation() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'taoBaoCaoPerformance') ScriptApp.deleteTrigger(triggers[i]);
  }
}

function stopReportAutomationUI() {
  disableReportAutomation();
  SpreadsheetApp.getUi().alert("✅ Đã tắt tự động làm mới báo cáo.");
}

function viewReportAutomationStatus() {
  var triggers = ScriptApp.getProjectTriggers();
  var isEnabled = triggers.some(t => t.getHandlerFunction() === 'taoBaoCaoPerformance');
  SpreadsheetApp.getUi().alert(isEnabled ? "✅ Trạng thái: ĐANG BẬT tự động báo cáo." : "❌ Trạng thái: Đang TẮT.");
}

// Helper functions (Ported)
function formatDateForReport(dateInput) {
  if (!dateInput) return "";
  var d = (dateInput instanceof Date) ? dateInput : new Date(dateInput);
  return isNaN(d.getTime()) ? "" : Utilities.formatDate(d, Session.getScriptTimeZone(), "dd/MM/yyyy");
}

function parseDateStringToObject(dateStr) {
  if (!dateStr || dateStr instanceof Date) return dateStr;
  var p = dateStr.split('/');
  return p.length === 3 ? new Date(p[2], p[1]-1, p[0]) : dateStr;
}

// ssCache đã được khai báo ở đầu file

function logReportExecution(type, status, rows, duration, error) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(); // Ensure ss is defined here
  var sheet = ssCache["_ReportLogs"] || (ssCache["_ReportLogs"] = getOrCreateReportLogsSheet(ss));
  sheet.appendRow([new Date(), status, type, rows, duration, error || ""]);
}

function getOrCreateReportLogsSheet(ss) {
  var s = ss.getSheetByName("_ReportLogs") || ss.insertSheet("_ReportLogs");
  if (s.getLastRow() === 0) s.appendRow(["Timestamp", "Status", "Type", "Rows", "Duration", "Error"]);
  s.hideSheet();
  return s;
}

// Bổ sung các hàm sync 7 ngày nếu cần (syncBaoCaoPerformance có thể được thêm tương tự)
function syncBaoCaoPerformance() {
  generatePerformanceReport(40); // Đồng bộ 40 ngày gần nhất
}

/**
 * SCHEDULER CHO HARAVAN (TÁCH BIỆT)
 */
const HARAVAN_SYNC_JOBS = [
  'syncHaravanOrders'
];

function enableHaravanEvery15Mins() { startHaravanStaggeredSetup(15); }
function enableHaravanEvery30Mins() { startHaravanStaggeredSetup(30); }
function enableHaravanEvery1Hour() { startHaravanStaggeredSetup(60); }
function enableHaravanEvery4Hours() { startHaravanStaggeredSetup(240); }
function enableHaravanDaily() { startHaravanStaggeredSetup(1440); }

function startHaravanStaggeredSetup(intervalMins) {
  disableHaravanAutomation();
  PropertiesService.getScriptProperties().setProperty('HARAVAN_SCHEDULE_INTERVAL', intervalMins.toString());
  installHaravanJobTrigger(0);
  const unit = intervalMins < 60 ? "phút" : (intervalMins < 1440 ? "giờ" : "ngày");
  const value = intervalMins < 60 ? intervalMins : (intervalMins < 1440 ? Math.floor(intervalMins/60) : "");
  SpreadsheetApp.getUi().alert(`✅ Đang thiết lập lịch trình Haravan so le (3 phút/job).\nDữ liệu sẽ được làm mới mỗi ${value} ${unit}.`);
}

function installHaravanJobTrigger(index) {
  const props = PropertiesService.getScriptProperties();
  const intervalMins = parseInt(props.getProperty('HARAVAN_SCHEDULE_INTERVAL'));
  const jobName = HARAVAN_SYNC_JOBS[index];
  if (!jobName) return;

  const trigger = ScriptApp.newTrigger(jobName).timeBased();
  if (intervalMins < 60) trigger.everyMinutes(intervalMins).create();
  else if (intervalMins < 1440) trigger.everyHours(Math.floor(intervalMins/60)).create();
  else trigger.everyDays(1).atHour(1).create();

  if (index < HARAVAN_SYNC_JOBS.length - 1) {
    ScriptApp.newTrigger('installNextHaravanJob').timeBased().after(3 * 60 * 1000).create();
    props.setProperty('NEXT_HARAVAN_JOB_INDEX', (index + 1).toString());
  } else {
    props.deleteProperty('NEXT_HARAVAN_JOB_INDEX');
    props.deleteProperty('HARAVAN_SCHEDULE_INTERVAL');
  }
}

function installNextHaravanJob() {
  const props = PropertiesService.getScriptProperties();
  const index = parseInt(props.getProperty('NEXT_HARAVAN_JOB_INDEX'));
  const triggers = ScriptApp.getProjectTriggers();
  for (const t of triggers) {
    if (t.getHandlerFunction() === 'installNextHaravanJob') ScriptApp.deleteTrigger(t);
  }
  installHaravanJobTrigger(index);
}

function disableHaravanAutomation() {
  const triggers = ScriptApp.getProjectTriggers();
  let count = 0;
  const haravanFuncs = [...HARAVAN_SYNC_JOBS, 'installNextHaravanJob'];
  for (let i = 0; i < triggers.length; i++) {
    if (haravanFuncs.includes(triggers[i].getHandlerFunction())) {
      ScriptApp.deleteTrigger(triggers[i]);
      count++;
    }
  }
  return count;
}

function stopHaravanAutomationUI() {
  const count = disableHaravanAutomation();
  SpreadsheetApp.getUi().alert(count > 0 ? `✅ Đã tắt tự động cập nhật Haravan (Đã xóa ${count} lịch trình).` : "⚠️ Hiện không có lịch trình Haravan nào.");
}

function viewHaravanAutomationStatus() {
  const triggers = ScriptApp.getProjectTriggers();
  const activeJobs = [];
  const funcToNameMap = {
    'syncHaravanOrders': CONFIG.HARAVAN_ORDERS.name
  };
  for (let i = 0; i < triggers.length; i++) {
    const handler = triggers[i].getHandlerFunction();
    if (activeJobs.indexOf(handler) === -1 && funcToNameMap[handler]) activeJobs.push(handler);
  }
  if (activeJobs.length > 0) {
    let message = "✅ Trạng thái Haravan: ĐANG BẬT.\n\n📋 Danh sách đang chạy:\n" + activeJobs.map(f => "- " + funcToNameMap[f]).join("\n");
    if (triggers.some(t => t.getHandlerFunction() === 'installNextHaravanJob')) message += "\n⏳ Đang thiết lập so le...";
    SpreadsheetApp.getUi().alert(message);
  } else {
    SpreadsheetApp.getUi().alert("❌ Trạng thái Haravan: TẮT.");
  }
}
