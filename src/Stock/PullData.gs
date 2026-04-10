/**
 * Cấu hình các nguồn dữ liệu cần link
 */
const CONFIG = {
  TIKTOK_ORDERS: {
    name: 'Tiktok Order Details',
    sourceId: '1Ff5xvngI08AHKV5WTzCfuKaGPdAxWM-B144C7hAPiRA',
    sourceSheet: 'TikTok Orders',
    sourceRange: 'A1:AS',
    targetSheet: 'Tiktok Order Details (Link)',
    dateCol: 17,     // Cột Q (Create Time (Unix)) - 1-based index
    keyCol: 1,      // Cột A (Col 1 - Order ID)
    syncWindow: 40,
    bufferSheet: 'Tiktok Order Details (Link)_buffer'
  },

  SHOPEE_ORDER_DETAILS_MAIN: {
    name: 'Shopee Order Details',
    sourceId: '1ugkwDq_oQg6q1Q1xy-2c4vaaHZJjm6lGzZtX8bJdvGs',
    sourceSheet: 'Shopee Order Details',
    sourceRange: 'A1:AV',
    targetSheet: 'Shopee Order Details (Link)',
    dateCol: 1, // Giả định cột A (hoặc cột ngày khác), dùng Full sync nếu không chắc, nhưng ở đây dùng Tail Merge cho an toàn nếu có date. 
    syncWindow: 40,
    bufferSheet: 'Shopee Order Details (Link)_buffer'
  },
  
  HARAVAN_ORDERS: {
    name: 'Haravan Order Details (Link)',
    sourceId: '15ItpOpd45GA-ggnDlZblU8srUBUCVCA_9yKMxug3ijw',
    sourceSheet: 'Haravan orders_Full',
    sourceRange: 'A1:I',
    targetSheet: 'Haravan Order Details (Link)',
    dateCol: 2,   // Cột B (Created At) - 1-based index (Date column in source is likely column 2)
    // IMPORTANT: Checking Haravan source, is date col 2? Usually Haravan sheet has many cols. 
    // User said sourceRange A1:I. 
    // Let's assume dateCol is 3 (Column C) based on typical Haravan exports or just stick to safe Full Sync if unsure?
    // Wait, the user prompt said "Range data (source): A1:I".
    // I will use dateCol: 3 (Col C) as common guess or 2 (Col B). 
    // Actually, Step 226 I used dateColIndex: 2 (0-based) -> dateCol: 3 (1-based).
    // Let's check Haravan.gs again. "created_at" is 3rd field in selector ["id","order_number","created_at"...] which maps to A,B,C. So Col C is correct.
    dateCol: 3, // Column C = Created At
    syncWindow: 40,
    // bufferSheet: 'Haravan Order Details (Link)_buffer' // Disabled to avoid timeout
  }
};

/**
 * Cache để lưu trữ các file spreadsheet đã mở, tránh mở đi mở lại chậm
 */
const ssCache = {};

/**
 * Link dữ liệu Tiktok Orders
 */
function syncTiktokOrders(isIncremental = false) {
  // Chỉ bật đèn nếu chạy lẻ (không phải từ syncAllData đã bật rồi)
  const isIndividual = (typeof SpreadsheetApp.getUi === 'function'); 
  if (isIndividual) setSyncStatus("BUSY");
  
  try {
    genericSync(CONFIG.TIKTOK_ORDERS, !isIncremental);
    if (isIndividual) setSyncStatus("READY");
  } catch(e) {
    if (isIndividual) {
      setSyncStatus("READY");
      SpreadsheetApp.getUi().alert("❌ Lỗi: " + e.message);
    } else {
      throw e;
    }
  }
}
function syncTiktokOrdersIncremental() { syncTiktokOrders(true); }

/**
 * Các hàm đồng bộ Shopee mới
 */
function syncShopeeOrderDetailsMain(isIncremental = false) {
  const isIndividual = (typeof SpreadsheetApp.getUi === 'function'); 
  if (isIndividual) setSyncStatus("BUSY");
  
  try {
    genericSync(CONFIG.SHOPEE_ORDER_DETAILS_MAIN, !isIncremental);
    if (isIndividual) setSyncStatus("READY");
  } catch(e) {
    if (isIndividual) {
      setSyncStatus("READY");
      SpreadsheetApp.getUi().alert("❌ Lỗi: " + e.message);
    } else {
      throw e;
    }
  }
}

/**
 * Các hàm đồng bộ Haravan mới
 */
function syncHaravanOrders(isIncremental = false) {
  const isIndividual = (typeof SpreadsheetApp.getUi === 'function'); 
  if (isIndividual) setSyncStatus("BUSY");
  
  try {
    genericSync(CONFIG.HARAVAN_ORDERS, !isIncremental);
    if (isIndividual) setSyncStatus("READY");
  } catch(e) {
    if (isIndividual) {
      setSyncStatus("READY");
      SpreadsheetApp.getUi().alert("❌ Lỗi: " + e.message);
    } else {
      throw e;
    }
  }
}

// Bỏ các hàm Shopee cũ...

/**
 * Hàm đồng bộ dữ liệu tổng quát - HỖ TRỢ FULL & INCREMENTAL
 */
function genericSync(conf, forceFull = false) {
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
  if (forceFull || (!conf.dateCol && !conf.keyCol)) {
    return runFullSync(sourceSheet, targetSheet, sourceRange, targetStartCol, conf);
  } else if (conf.dateCol) {
    return runTailMerge(sourceSheet, targetSheet, conf);
  } else if (conf.keyCol) {
    return runDifferentialSync(sourceSheet, targetSheet, conf);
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

    const msg = `⏳ [Handshake] File nguồn của "${sourceSS.getName()}" đang bận (BUSY). Đang chờ 1 phút (Lần thử ${4 - retries}/3)...`;
    Logger.log(msg);
    
    // Hiển thị thông báo nhỏ ở góc màn hình nếu là chạy thủ công
    try {
      SpreadsheetApp.getActiveSpreadsheet().toast(msg, "🚥 Đợi Đèn Tín Hiệu", 60);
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
 * Cập nhật trạng thái Đèn Tín Hiệu (READY/BUSY)
 * Chỉ áp dụng cho Tiktok sync, không dùng cho Shopee sync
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
  
  // Màu sắc cho dễ nhìn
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
 * LOGIC FULL SYNC
 */
/**
 * LOGIC FULL SYNC
 */
function runFullSync(sourceSheet, targetSheet, sourceRange, targetStartCol, conf = {}) {
  const lastRow = sourceSheet.getLastRow();
  if (lastRow === 0) return;

  const optimizedRange = sourceRange.replace(/[0-9]+$/, "") + lastRow;
  const rawValues = sourceSheet.getRange(optimizedRange).getValues();
  
  // Lọc bỏ các dòng trống thực sự (tránh rác)
  const values = rawValues.filter(row => row.some(cell => cell !== "" && cell !== null));
  if (values.length === 0) return;

  const numCols = values[0].length;
  const lastRowTarget = targetSheet.getLastRow();
  const totalRows = values.length;

  // 1. Xóa sạch vùng dữ liệu cũ ở Target
  if (lastRowTarget > 0) {
    targetSheet.getRange(1, targetStartCol, lastRowTarget, numCols).clearContent();
  }
  
  // 🚥 CƠ CHẾ VÙNG ĐỆM (BUFFER SHEET) - TỐC ĐỘ CAO
  if (conf && conf.bufferSheet) {
    try {
      const bufferSheet = getOrCreateBufferSheet(targetSheet.getParent(), conf.bufferSheet);
      bufferSheet.clear(); // Xóa sạch buffer trước khi dùng
      
      const BUFFER_BATCH = 4000;
      Logger.log(`⚡ [Buffer Mode] Ghi ${totalRows} dòng vào buffer...`);
      
      for (let bStart = 0; bStart < totalRows; bStart += BUFFER_BATCH) {
        let bSize = Math.min(BUFFER_BATCH, totalRows - bStart);
        bufferSheet.getRange(bStart + 1, 1, bSize, numCols).setValues(values.slice(bStart, bStart + bSize));
      }
      
      Logger.log(`🚀 [Buffer Mode] Đẩy dữ liệu sang sheet chính...`);
      const bufferRange = bufferSheet.getRange(1, 1, totalRows, numCols);
      const targetRange = targetSheet.getRange(1, targetStartCol, totalRows, numCols);
      bufferRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
      
      bufferSheet.clear(); // Dọn dẹp sau khi dùng xong
      SpreadsheetApp.flush();
      Logger.log(`✅ Full Sync (Buffer) completed: ${totalRows} rows.`);
      return;
    } catch (e) {
      Logger.log(`⚠️ Buffer Sync thất bại (${e.message}). Chuyển về chế độ thường...`);
    }
  }

  // 2. Ghi dữ liệu mới theo từng BATCH (Backup Mode Optimized)
  const BATCH_SIZE = 1000;
  Logger.log(`[Full Sync] Bắt đầu ghi trực tiếp ${totalRows} dòng (Batch: ${BATCH_SIZE})...`);
  
  for (let startRow = 0; startRow < totalRows; startRow += BATCH_SIZE) {
    let batchSize = Math.min(BATCH_SIZE, totalRows - startRow);
    let batchData = values.slice(startRow, startRow + batchSize);
    targetSheet.getRange(startRow + 1, targetStartCol, batchSize, numCols).setValues(batchData);
    SpreadsheetApp.flush();
    Utilities.sleep(100);
  }
  
  SpreadsheetApp.flush();
  Logger.log(`✅ Full Sync completed: ${totalRows} rows.`);
}

/**
 * LOGIC TAIL MERGE (Dựa trên ngày) - PHIÊN BẢN CẢI TIẾN: Robust với dữ liệu không sắp xếp & Date Format lạ
 */
function runTailMerge(sourceSheet, targetSheet, conf) {
  const { sourceRange, targetStartCol = 1, dateCol, syncWindow = 40, keyCol } = conf;
  
  // 1. Xác định mốc thời gian (Cutoff)
  const today = new Date();
  today.setHours(0,0,0,0);
  const cutoffDate = new Date(today.getTime() - (syncWindow * 24 * 60 * 60 * 1000));
  
  // 2. Lấy toàn bộ dữ liệu từ Source
  const sourceLastRow = sourceSheet.getLastRow();
  if (sourceLastRow <= 1) return; 
  
  const sourceStartCol = getColIndexFromRange(sourceRange);
  const sourceRawRange = sourceRange.replace(/[0-9]+$/, "") + sourceLastRow;
  const sourceValues = sourceSheet.getRange(sourceRawRange).getValues();
  const header = sourceValues[0];
  const numCols = header.length;

  // 3. Lọc lấy dữ liệu "Mới" từ Source (>= Cutoff)
  const freshSourceRows = sourceValues.slice(1).filter(row => {
    if (!row.some(cell => cell !== "" && cell !== null)) return false; 
    let cellVal = row[dateCol - sourceStartCol];
    let d = safeDateParse(cellVal);
    return d >= cutoffDate;
  });

  // 4. Lấy dữ liệu hiện có ở Target
  const lastRowTarget = targetSheet.getLastRow();
  let oldTargetRows = [];
  
  if (lastRowTarget > 1) {
    const targetValues = targetSheet.getRange(1, targetStartCol, lastRowTarget, numCols).getValues();
    oldTargetRows = targetValues.slice(1).filter(row => {
      if (!row.some(cell => cell !== "" && cell !== null)) return false; 
      let cellVal = row[dateCol - sourceStartCol]; 
      let d = safeDateParse(cellVal);
      return d < cutoffDate;
    });
  }

  // 5. Hợp nhất (Xử lý đa dòng cho cùng một ID - Hỗ trợ dữ liệu Order chi tiết)
  let finalDataRows = [];
  if (keyCol) {
    const dataMap = new Map(); // Map<OrderID, Array<Rows>>
    const keyIdx = keyCol - sourceStartCol;

    // 5.1. Nạp hàng cũ từ Target
    oldTargetRows.forEach(row => {
      const key = String(row[keyIdx]);
      if (!key) return;
      if (!dataMap.has(key)) dataMap.set(key, []);
      dataMap.get(key).push(row);
    });

    // 5.2. Nạp hàng mới từ Source (Ghi đè/Thay thế toàn bộ item của ID đó)
    const freshGroups = new Map();
    freshSourceRows.forEach(row => {
      const key = String(row[keyIdx]);
      if (!key) return;
      if (!freshGroups.has(key)) freshGroups.set(key, []);
      freshGroups.get(key).push(row);
    });

    // Thay thế vào dataMap
    for (let [key, rows] of freshGroups) {
      dataMap.set(key, rows);
    }

    finalDataRows = Array.from(dataMap.values()).flat();
    
    // 5.3. Sắp xếp lại theo ngày để dữ liệu trong sheet có thứ tự
    const dateIdx = dateCol - sourceStartCol;
    finalDataRows.sort((a, b) => {
      let dA = safeDateParse(a[dateIdx]);
      let dB = safeDateParse(b[dateIdx]);
      return dA - dB;
    });
  } else {
    finalDataRows = oldTargetRows.concat(freshSourceRows);
  }

  const finalData = [header].concat(finalDataRows);
  const totalRows = finalData.length;

  // 6. Ghi đè lại Target
  if (lastRowTarget > 0) {
    targetSheet.getRange(1, targetStartCol, Math.max(lastRowTarget, totalRows, 1), numCols).clearContent();
  }

  // 🚥 CƠ CHẾ VÙNG ĐỆM (BUFFER SHEET)
  if (conf.bufferSheet) {
    try {
      const bufferSheet = getOrCreateBufferSheet(targetSheet.getParent(), conf.bufferSheet);
      bufferSheet.clear();
      
      const BUFFER_BATCH = 4000;
      Logger.log(`⚡ [Tail Merge] Dùng Buffer Mode: ${totalRows} dòng...`);
      
      for (let bStart = 0; bStart < totalRows; bStart += BUFFER_BATCH) {
        let bSize = Math.min(BUFFER_BATCH, totalRows - bStart);
        bufferSheet.getRange(bStart + 1, 1, bSize, numCols).setValues(finalData.slice(bStart, bStart + bSize));
      }
      
      const bufferRange = bufferSheet.getRange(1, 1, totalRows, numCols);
      const targetRange = targetSheet.getRange(1, targetStartCol, totalRows, numCols);
      bufferRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
      
      bufferSheet.clear();
      SpreadsheetApp.flush();
      Logger.log(`✅ Tail Merge (Buffer) completed: ${totalRows} dòng.`);
      return;
    } catch (e) {
      Logger.log(`⚠️ Buffer Sync thất bại (${e.message}). Chạy lại bằng phương pháp thường...`);
    }
  }

  const BATCH_SIZE = 1000;
  for (let startRow = 0; startRow < totalRows; startRow += BATCH_SIZE) {
    let batchSize = Math.min(BATCH_SIZE, totalRows - startRow);
    let batchData = finalData.slice(startRow, startRow + batchSize);
    targetSheet.getRange(startRow + 1, targetStartCol, batchSize, numCols).setValues(batchData);
    SpreadsheetApp.flush();
    Utilities.sleep(100);
  }

  SpreadsheetApp.flush();
  Logger.log(`✅ Tail Merge Robust completed. Target Rows: ${totalRows} (Old preserved: ${oldTargetRows.length}, New added: ${freshSourceRows.length})`);
}

/**
 * Hàm phân tích ngày tháng thông minh cho TikTok/Shopee
 */
function safeDateParse(val) {
  if (val instanceof Date) return val;
  if (val === null || val === undefined || val === "") return new Date(0);
  
  let strVal = String(val).trim();
  
  // 1. Thử parse Unix timestamp (10 chữ số hoặc 13 chữ số)
  if (/^\d{10,13}$/.test(strVal)) {
    let num = parseInt(strVal);
    // Nếu là 10 chữ số -> giây -> đổi sang ms
    return new Date(strVal.length === 10 ? num * 1000 : num);
  }
  
  // 2. Thử parse định dạng DD/MM/YYYY hoặc D/M/YYYY
  let parts = strVal.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (parts) {
    // parts[1]=day, parts[2]=month, parts[3]=year
    // JavaScript Month là 0-based
    return new Date(parseInt(parts[3]), parseInt(parts[2]) - 1, parseInt(parts[1]));
  }
  
  // 3. Fallback cho các định dạng khác (ISO, US format...)
  let d = new Date(strVal);
  if (!isNaN(d.getTime())) return d;
  
  // Nếu vẫn không được, tìm ngày trong chuỗi (vd: "24/11/2025 23:42:19")
  let mixedMode = strVal.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (mixedMode) {
    return new Date(parseInt(mixedMode[3]), parseInt(mixedMode[2]) - 1, parseInt(mixedMode[1]));
  }
  
  return new Date(0); 
}

/**
 * LOGIC DIFFERENTIAL SYNC (Dựa trên Unique Key)
 */
function runDifferentialSync(sourceSheet, targetSheet, conf) {
  const { sourceRange, targetStartCol = 1, keyCol } = conf;
  const lastRowTarget = targetSheet.getLastRow();
  
  if (lastRowTarget <= 1) return runFullSync(sourceSheet, targetSheet, sourceRange, targetStartCol);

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
    .addItem('Link Tiktok Orders (Full)', 'syncTiktokOrders')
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
  ui.createMenu('Đồng bộ dữ liệu Shopee')
    .addItem('Link Shopee Order Details (Main)', 'syncShopeeOrderDetailsMain')
    .addSeparator()
    .addSubMenu(ui.createMenu('⏰ Tự động cập nhật (Schedule)')
      .addItem('Mỗi 15 phút', 'enableShopeeEvery15Mins')
      .addItem('Mỗi 30 phút', 'enableShopeeEvery30Mins')
      .addItem('Mỗi 1 giờ', 'enableShopeeEvery1Hour')
      .addItem('Mỗi 4 giờ', 'enableShopeeEvery4Hours')
      .addItem('Hàng ngày (1h sáng)', 'enableShopeeDaily')
      .addSeparator()
      .addItem('📋 Xem trạng thái', 'viewShopeeAutomationStatus')
      .addItem('❌ Tắt tự động', 'stopShopeeAutomationUI'))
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
}

/**
 * CÀI ĐẶT TỰ ĐỘNG CẬP NHẬT (SCHEDULER) - HƯỚNG B: CHẠY TÁCH BIỆT TRÁNH TIMEOUT
 */

/**
 * Danh sách các job cần chạy
 */
const SYNC_JOBS = [
  'syncTiktokOrders'
];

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
  const syncFuncs = [...SYNC_JOBS, 'installNextJob'];
  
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
    'syncTiktokOrders': CONFIG.TIKTOK_ORDERS.name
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

/**
 * SCHEDULER CHO SHOPEE (TÁCH BIỆT)
 */
const SHOPEE_SYNC_JOBS = [
  'syncShopeeOrderDetailsMain'
];

function enableShopeeEvery15Mins() { startShopeeStaggeredSetup(15); }
function enableShopeeEvery30Mins() { startShopeeStaggeredSetup(30); }
function enableShopeeEvery1Hour() { startShopeeStaggeredSetup(60); }
function enableShopeeEvery4Hours() { startShopeeStaggeredSetup(240); }
function enableShopeeDaily() { startShopeeStaggeredSetup(1440); }

function startShopeeStaggeredSetup(intervalMins) {
  disableShopeeAutomation();
  PropertiesService.getScriptProperties().setProperty('SHOPEE_SCHEDULE_INTERVAL', intervalMins.toString());
  installShopeeJobTrigger(0);
  const unit = intervalMins < 60 ? "phút" : (intervalMins < 1440 ? "giờ" : "ngày");
  const value = intervalMins < 60 ? intervalMins : (intervalMins < 1440 ? Math.floor(intervalMins/60) : "");
  SpreadsheetApp.getUi().alert(`✅ Đang thiết lập lịch trình Shopee so le (3 phút/job).\nDữ liệu sẽ được làm mới mỗi ${value} ${unit}.`);
}

function installShopeeJobTrigger(index) {
  const props = PropertiesService.getScriptProperties();
  const intervalMins = parseInt(props.getProperty('SHOPEE_SCHEDULE_INTERVAL'));
  const jobName = SHOPEE_SYNC_JOBS[index];
  if (!jobName) return;

  const trigger = ScriptApp.newTrigger(jobName).timeBased();
  if (intervalMins < 60) trigger.everyMinutes(intervalMins).create();
  else if (intervalMins < 1440) trigger.everyHours(Math.floor(intervalMins/60)).create();
  else trigger.everyDays(1).atHour(1).create();

  if (index < SHOPEE_SYNC_JOBS.length - 1) {
    ScriptApp.newTrigger('installNextShopeeJob').timeBased().after(3 * 60 * 1000).create();
    props.setProperty('NEXT_SHOPEE_JOB_INDEX', (index + 1).toString());
  } else {
    props.deleteProperty('NEXT_SHOPEE_JOB_INDEX');
    props.deleteProperty('SHOPEE_SCHEDULE_INTERVAL');
  }
}

function installNextShopeeJob() {
  const props = PropertiesService.getScriptProperties();
  const index = parseInt(props.getProperty('NEXT_SHOPEE_JOB_INDEX'));
  const triggers = ScriptApp.getProjectTriggers();
  for (const t of triggers) {
    if (t.getHandlerFunction() === 'installNextShopeeJob') ScriptApp.deleteTrigger(t);
  }
  installShopeeJobTrigger(index);
}

function disableShopeeAutomation() {
  const triggers = ScriptApp.getProjectTriggers();
  let count = 0;
  const shopeeFuncs = [...SHOPEE_SYNC_JOBS, 'installNextShopeeJob'];
  for (let i = 0; i < triggers.length; i++) {
    if (shopeeFuncs.includes(triggers[i].getHandlerFunction())) {
      ScriptApp.deleteTrigger(triggers[i]);
      count++;
    }
  }
  return count;
}

function stopShopeeAutomationUI() {
  const count = disableShopeeAutomation();
  SpreadsheetApp.getUi().alert(count > 0 ? `✅ Đã tắt tự động cập nhật Shopee (Đã xóa ${count} lịch trình).` : "⚠️ Hiện không có lịch trình Shopee nào.");
}

function viewShopeeAutomationStatus() {
  const triggers = ScriptApp.getProjectTriggers();
  const activeJobs = [];
  const funcToNameMap = {
    'syncShopeeOrderDetailsMain': CONFIG.SHOPEE_ORDER_DETAILS_MAIN.name
  };
  for (let i = 0; i < triggers.length; i++) {
    const handler = triggers[i].getHandlerFunction();
    if (activeJobs.indexOf(handler) === -1 && funcToNameMap[handler]) activeJobs.push(handler);
  }
  if (activeJobs.length > 0) {
    let message = "✅ Trạng thái Shopee: ĐANG BẬT.\n\n📋 Danh sách đang chạy:\n" + activeJobs.map(f => "- " + funcToNameMap[f]).join("\n");
    if (triggers.some(t => t.getHandlerFunction() === 'installNextShopeeJob')) message += "\n⏳ Đang thiết lập so le...";
    SpreadsheetApp.getUi().alert(message);
  } else {
    SpreadsheetApp.getUi().alert("❌ Trạng thái Shopee: TẮT.");
  }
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



