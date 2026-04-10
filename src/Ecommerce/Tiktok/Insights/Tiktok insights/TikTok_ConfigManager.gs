/**
 * TikTok_ConfigManager.gs
 * System_Config & Execution_Logs — Centralized config management for TikTok Insights.
 * Inspired by Facebook Social's ConfigManager.gs pattern.
 * Handles CRUD for System_Config sheet, Execution Logs, and Dashboard data endpoints.
 */

const TIKTOK_CONFIG_SHEET_NAME = 'System_Config';
const TIKTOK_CONFIG_HEADERS = [
  'report_type', 'sheet_name', 'auto_sync',
  'sync_strategy', 'last_manual_fetch', 'last_auto_sync',
  'last_date_start', 'last_date_end',
  'next_sync_start', 'next_sync_end', 'next_full_fetch'
];

const TIKTOK_REPORT_LABELS = {
  'profile_insights': 'Profile Daily Insights',
  'post_data': 'Post Performance',
  'benchmark_data': 'Business Benchmarks'
};

const TIKTOK_LOG_SHEET_NAME = 'Execution_Logs';
const TIKTOK_LOG_HEADERS = [
  'timestamp', 'status', 'report_type', 'action_type',
  'sheet_name', 'date_range_start', 'date_range_end',
  'records_fetched', 'execution_time_seconds',
  'errors_count', 'error_details', 'execution_id'
];

// ============================================
// SYSTEM_CONFIG SHEET CRUD
// ============================================

/**
 * Creates or repairs the System_Config sheet with 10-column header.
 */
function initTikTokConfigSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(TIKTOK_CONFIG_SHEET_NAME);
  
  if (!sheet) {
    sheet = ss.insertSheet(TIKTOK_CONFIG_SHEET_NAME);
    sheet.getRange(1, 1, 1, TIKTOK_CONFIG_HEADERS.length).setValues([TIKTOK_CONFIG_HEADERS]);
    sheet.getRange(1, 1, 1, TIKTOK_CONFIG_HEADERS.length)
      .setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, TIKTOK_CONFIG_HEADERS.length, 150);
    Logger.log('✅ Created System_Config sheet');
  } else {
    // Self-heal: verify header row
    const existingHeaders = sheet.getRange(1, 1, 1, TIKTOK_CONFIG_HEADERS.length).getValues()[0];
    if (existingHeaders[0] !== TIKTOK_CONFIG_HEADERS[0] || existingHeaders.length < TIKTOK_CONFIG_HEADERS.length) {
      sheet.getRange(1, 1, 1, TIKTOK_CONFIG_HEADERS.length).setValues([TIKTOK_CONFIG_HEADERS]);
      sheet.getRange(1, 1, 1, TIKTOK_CONFIG_HEADERS.length)
        .setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

/**
 * Returns all config rows as an array of objects.
 */
function getAllTikTokConfigRows() {
  const sheet = initTikTokConfigSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  
  const data = sheet.getRange(2, 1, lastRow - 1, TIKTOK_CONFIG_HEADERS.length).getValues();
  return data.map((row, idx) => {
    const obj = {};
    TIKTOK_CONFIG_HEADERS.forEach((h, i) => {
      obj[h] = row[i];
    });
    obj._rowIndex = idx + 2; // 1-indexed sheet row
    return obj;
  });
}

/**
 * Upsert a config row. Key = report_type + sheet_name.
 * If exists: updates specified fields. If not: inserts new row.
 */
function upsertTikTokConfigRow(reportType, sheetName, updates) {
  const sheet = initTikTokConfigSheet();
  const rows = getAllTikTokConfigRows();
  
  const existing = rows.find(r =>
    r.report_type === reportType &&
    r.sheet_name === sheetName
  );
  
  // Determine sync strategy
  const strategy = (reportType === 'profile_insights') ? 'Incremental-T3' : (reportType === 'post_data' ? 'Incremental-T60' : 'FullRefresh');
  
  if (existing) {
    // Update existing row
    const rowIdx = existing._rowIndex;
    const currentRow = sheet.getRange(rowIdx, 1, 1, TIKTOK_CONFIG_HEADERS.length).getValues()[0];
    
    TIKTOK_CONFIG_HEADERS.forEach((h, i) => {
      if (updates[h] !== undefined) {
        currentRow[i] = updates[h];
      }
    });
    currentRow[3] = strategy; // Always refresh strategy (index 3 = sync_strategy)
    sheet.getRange(rowIdx, 1, 1, TIKTOK_CONFIG_HEADERS.length).setValues([currentRow]);
  } else {
    // Insert new row
    const newRow = TIKTOK_CONFIG_HEADERS.map(h => {
      if (h === 'report_type') return reportType;
      if (h === 'sheet_name') return sheetName;
      if (h === 'sync_strategy') return strategy;
      if (h === 'auto_sync') return false;
      if (h === 'next_full_fetch' && reportType === 'post_data') return getTikTokLastDayOfCurrentMonth();
      if (updates[h] !== undefined) return updates[h];
      return '';
    });
    sheet.appendRow(newRow);
  }
}

/**
 * Toggle auto_sync for a specific row.
 */
function toggleTikTokAutoSync(reportType, sheetName, enabled) {
  upsertTikTokConfigRow(reportType, sheetName, { auto_sync: enabled });
}

/**
 * Bulk stop auto_sync (Delete Trigger) from Dashboard UI.
 * @param {Array<string>} selectedKeys - e.g ["profile_insights|Sheet1", "post_data|Sheet2"]
 */
function bulkStopTikTokSync(selectedKeys) {
  if (!selectedKeys || selectedKeys.length === 0) return { count: 0 };
  
  let count = 0;
  selectedKeys.forEach(key => {
    const parts = key.split('|');
    if (parts.length === 2) {
      const reportType = parts[0];
      const sheetName = parts[1];
      // Set auto_sync to false
      upsertTikTokConfigRow(reportType, sheetName, { auto_sync: false });
      count++;
    }
  });
  
  // Optional: Check if any auto-sync is left. If none, we could delete the main trigger.
  // We'll leave the trigger running to keep it simple, it'll just exit early.
  
  return { count: count };
}

/**
 * Recalculate next_sync_start/end for a config row based on report type and existing sheet data.
 */
function recalcTikTokNextSyncRange(configRow) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(configRow.sheet_name);
  let nextStart = '', nextEnd = '';
  
  if (configRow.report_type === 'profile_insights') {
    // T-3 incremental: find MAX(Date) in target sheet, then sync from lastDate-1 to T-3
    const today = new Date();
    const maxAllowedEnd = new Date(today);
    maxAllowedEnd.setDate(today.getDate() - 3); // T-3 for data latency
    
    if (sheet && sheet.getLastRow() > 1) {
      // Find max date in column A
      const dr = sheet.getDataRange().getValues();
      let maxDate = new Date(1970, 0, 1);
      for (let i = 1; i < dr.length; i++) {
        const d = new Date(dr[i][0]);
        if (!isNaN(d) && d > maxDate) maxDate = d;
      }
      if (maxDate.getFullYear() > 1970) {
        const start = new Date(maxDate);
        start.setDate(start.getDate() - 1); // Overlap 1 day
        
        // Safety: if start > maxAllowedEnd, just refresh last valid day
        if (start > maxAllowedEnd) {
          nextStart = formatDate(maxAllowedEnd);
        } else {
          nextStart = formatDate(start);
        }
        nextEnd = formatDate(maxAllowedEnd);
      }
    }
    if (!nextStart) {
      // Fallback: 30 days initial
      const start = new Date(maxAllowedEnd);
      start.setDate(maxAllowedEnd.getDate() - 30);
      nextStart = formatDate(start);
      nextEnd = formatDate(maxAllowedEnd);
    }
  } else if (configRow.report_type === 'post_data') {
    // T-60 incremental: find MAX(create_time) in target sheet
    const today = new Date();
    
    if (sheet && sheet.getLastRow() > 1) {
      const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      const createTimeColIdx = headers.indexOf('create_time');
      
      if (createTimeColIdx >= 0) {
        const dr = sheet.getDataRange().getValues();
        let maxDate = new Date(2024, 0, 1);
        for (let i = 1; i < dr.length; i++) {
          const d = new Date(dr[i][createTimeColIdx]);
          if (!isNaN(d) && d > maxDate) maxDate = d;
        }
        const start = new Date(maxDate);
        start.setDate(start.getDate() - 60);
        nextStart = formatDate(start);
        nextEnd = formatDate(today);
      }
    }
    
    if (!nextStart) {
      nextStart = '2024-01-01';
      nextEnd = formatDate(today);
    }
  } else {
    // benchmark_data: FullRefresh — no date range needed
    nextStart = 'N/A (Lifetime)';
    nextEnd = 'N/A (Lifetime)';
  }
  
  return { next_sync_start: nextStart, next_sync_end: nextEnd };
}

/**
 * Get last day of current month as YYYY-MM-DD
 */
function getTikTokLastDayOfCurrentMonth() {
  const now = new Date();
  const lastDay = new Date(now.getFullYear(), now.getMonth() + 1, 0);
  return formatDate(lastDay);
}

// ============================================
// EXECUTION_LOGS SHEET
// ============================================

/**
 * Write Execution Log with Auto-Cleanup and Formatting.
 */
function writeTikTokExecutionLog(logData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(TIKTOK_LOG_SHEET_NAME);
  
  if (!sheet) {
    sheet = ss.insertSheet(TIKTOK_LOG_SHEET_NAME);
    sheet.getRange(1, 1, 1, TIKTOK_LOG_HEADERS.length).setValues([TIKTOK_LOG_HEADERS]);
    sheet.getRange(1, 1, 1, TIKTOK_LOG_HEADERS.length)
      .setFontWeight('bold').setBackground('#333333').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    // Hide execution_id column (last column)
    sheet.hideColumns(TIKTOK_LOG_HEADERS.length);
    Logger.log('✅ Created Execution_Logs sheet');
  }
  
  // Append log row
  const row = [
    logData.timestamp || new Date(),
    logData.status || 'Unknown',
    logData.report_type || '',
    logData.action_type || 'Manual',
    logData.sheet_name || '',
    logData.date_range_start || '',
    logData.date_range_end || '',
    logData.records_fetched || 0,
    logData.execution_time_seconds || 0,
    logData.errors_count || 0,
    logData.error_details || '',
    logData.execution_id || Utilities.getUuid()
  ];
  
  sheet.appendRow(row);
  const newRowIdx = sheet.getLastRow();
  const statusCell = sheet.getRange(newRowIdx, 2);
  
  // Visual formatting based on status
  if (logData.status === 'Success') {
    statusCell.setBackground('#d4edda').setFontColor('#155724').setFontWeight('bold');
  } else if (logData.status === 'Partial') {
    statusCell.setBackground('#fff3cd').setFontColor('#856404').setFontWeight('bold');
  } else {
    statusCell.setBackground('#f8d7da').setFontColor('#721c24').setFontWeight('bold');
  }
  
  // Auto-Cleanup: Keep only latest 500 logs
  const maxLogs = 500;
  const numRows = sheet.getLastRow() - 1; // Exclude header
  if (numRows > maxLogs) {
    sheet.deleteRows(2, numRows - maxLogs);
  }
  
  return { success: true };
}

/**
 * Open Execution_Logs sheet (for menu).
 */
function openExecutionLogs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logSheet = ss.getSheetByName(TIKTOK_LOG_SHEET_NAME);
  
  if (!logSheet) {
    SpreadsheetApp.getUi().alert('Execution_Logs sheet not found. Run an import first.');
    return;
  }
  ss.setActiveSheet(logSheet);
}

// ============================================
// DASHBOARD DATA ENDPOINTS (for Sidebar)
// ============================================

/**
 * Get Dashboard Data grouped by report_type → sheets.
 */
function getTikTokDashboardData() {
  const rows = getAllTikTokConfigRows();
  const scheduleText = getTikTokScheduleText();
  
  // Group by report_type
  const reportMap = {};
  rows.forEach(row => {
    const rt = row.report_type || 'unknown';
    if (!reportMap[rt]) {
      reportMap[rt] = { 
        reportType: rt, 
        label: TIKTOK_REPORT_LABELS[rt] || rt, 
        sheets: [] 
      };
    }
    
    // Recalculate next sync range
    const nextRange = recalcTikTokNextSyncRange(row);
    
    // Safe Date stringifier
    const safeDateStr = (val, isTime) => {
      if (!val) return isTime ? 'Never' : '';
      if (val instanceof Date) {
        return Utilities.formatDate(val, Session.getScriptTimeZone(), isTime ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd');
      }
      return String(val);
    };
    
    reportMap[rt].sheets.push({
      sheetName: row.sheet_name,
      autoSync: row.auto_sync === true || String(row.auto_sync).toUpperCase() === 'TRUE',
      strategy: row.sync_strategy || 'Incremental-T3',
      lastManual: safeDateStr(row.last_manual_fetch, true),
      lastAuto: safeDateStr(row.last_auto_sync, true),
      nextSyncStart: nextRange.next_sync_start,
      nextSyncEnd: nextRange.next_sync_end,
      nextFullFetch: (rt === 'post_data') ? safeDateStr(row.next_full_fetch || getTikTokLastDayOfCurrentMonth(), false) : null
    });
  });
  
  return {
    scheduleText: scheduleText,
    reports: Object.values(reportMap)
  };
}

/**
 * Get current schedule text.
 */
function getTikTokScheduleText() {
  const props = PropertiesService.getScriptProperties();
  const interval = props.getProperty('TIKTOK_SYNC_INTERVAL');
  if (!interval) return 'Disabled';
  
  const hrs = parseInt(interval) / 60;
  let txt = hrs >= 24 ? 'Daily (1 AM)' : `Every ${hrs} Hours`;
  
  const est = getTikTokNextRunEstimate();
  if (est) txt += ` (Next: ~${est})`;
  return txt;
}

/**
 * Calculates estimated next run time.
 */
function getTikTokNextRunEstimate() {
  const props = PropertiesService.getScriptProperties();
  const intervalMins = parseInt(props.getProperty('TIKTOK_SYNC_INTERVAL'));
  if (!intervalMins) return null;
  
  const setTime = parseInt(props.getProperty('TIKTOK_SCHEDULE_SET_TIME'));
  
  // Find latest last_auto_sync among all active configs
  const rows = getAllTikTokConfigRows();
  let maxLastSync = 0;
  rows.forEach(r => {
    if ((r.auto_sync === true || String(r.auto_sync).toUpperCase() === 'TRUE') && r.last_auto_sync) {
      const d = (r.last_auto_sync instanceof Date) ? r.last_auto_sync : new Date(r.last_auto_sync);
      if (!isNaN(d.getTime()) && d.getTime() > maxLastSync) maxLastSync = d.getTime();
    }
  });
  
  if (intervalMins === 24 * 60) {
    // Daily at 1 AM
    const next = new Date();
    if (next.getHours() >= 1) next.setDate(next.getDate() + 1);
    next.setHours(1, 0, 0, 0);
    return Utilities.formatDate(next, Session.getScriptTimeZone(), 'HH:mm dd/MM');
  } else {
    // Every X hours
    const baseTime = maxLastSync > 0 ? maxLastSync : (setTime || 0);
    if (!baseTime) return null;
    
    let next = baseTime;
    const now = Date.now();
    const intervalMs = intervalMins * 60 * 1000;
    while (next < now) next += intervalMs;
    return Utilities.formatDate(new Date(next), Session.getScriptTimeZone(), 'HH:mm dd/MM');
  }
}

/**
 * Get config for Auto-Sync tab.
 */
function getTikTokAutoSyncConfig() {
  const rows = getAllTikTokConfigRows();
  const grouped = {};
  
  rows.forEach(r => {
    const rt = r.report_type;
    if (!grouped[rt]) grouped[rt] = { label: TIKTOK_REPORT_LABELS[rt] || rt, sheets: [] };
    grouped[rt].sheets.push({
      sheetName: r.sheet_name,
      autoSync: r.auto_sync === true || String(r.auto_sync).toUpperCase() === 'TRUE',
      strategy: r.sync_strategy || 'Incremental-T3'
    });
  });
  
  return {
    modules: Object.entries(grouped).map(([key, val]) => ({
      reportType: key,
      label: val.label,
      sheets: val.sheets
    }))
  };
}

/**
 * UI: Toggle auto-sync from sidebar.
 */
function toggleTikTokAutoSyncFromUI(reportType, sheetName, enabled) {
  toggleTikTokAutoSync(reportType, sheetName, enabled);
  return true;
}

// ============================================
// SCHEDULE MANAGEMENT (Phase 3)
// ============================================

/**
 * UI: Update schedule (trigger frequency). Called from Auto-Sync tab.
 */
function updateTikTokSchedule(freqHrs) {
  if (freqHrs === "0" || freqHrs === 0) {
    stopTikTokAutomation(true);
    return "Auto-Sync disabled.";
  }
  
  // Clear existing autoSyncTask triggers
  stopTikTokAutomation(true);
  
  const trigger = ScriptApp.newTrigger('tiktokAutoSyncTask').timeBased();
  
  if (String(freqHrs) === "24") {
    trigger.everyDays(1).atHour(1).create();
  } else {
    trigger.everyHours(parseInt(freqHrs)).create();
  }
  
  const props = PropertiesService.getScriptProperties();
  props.setProperty('TIKTOK_SYNC_INTERVAL', String(parseInt(freqHrs) * 60));
  props.setProperty('TIKTOK_SCHEDULE_SET_TIME', String(new Date().getTime()));
  
  return `Schedule active: Every ${String(freqHrs) === "24" ? 'Day at 1AM' : freqHrs + ' hours'}`;
}

/**
 * Stop all auto-sync triggers (including worker one-shot triggers).
 */
function stopTikTokAutomation(silent) {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    const handler = t.getHandlerFunction();
    if (handler === 'tiktokAutoSyncTask' || handler === 'tiktokSyncWorker') {
      ScriptApp.deleteTrigger(t);
    }
  });
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('TIKTOK_SYNC_INTERVAL');
  props.deleteProperty('TIKTOK_SCHEDULE_SET_TIME');
  props.deleteProperty('TIKTOK_SYNC_QUEUE');
  props.deleteProperty('TIKTOK_SYNC_QUEUE_TIMESTAMP');
  if (!silent) {
    SpreadsheetApp.getUi().alert("❌ TikTok Auto-Sync disabled.");
  }
}

// ============================================
// AUTO-SYNC TASK (Phase 3) — Chained Execution
// ============================================

const TIKTOK_SYNC_QUEUE_KEY = 'TIKTOK_SYNC_QUEUE';
const TIKTOK_SYNC_QUEUE_TS_KEY = 'TIKTOK_SYNC_QUEUE_TIMESTAMP';
const TIKTOK_STALE_QUEUE_MS = 30 * 60 * 1000; // 30 minutes
const TIKTOK_CHAIN_DELAY_MS = 5000; // 5 seconds between chained executions

/**
 * Central auto-sync entry point. Called by the main scheduled trigger.
 * Builds a queue of active modules → kicks off chained execution (1 module per execution).
 */
function tiktokAutoSyncTask() {
  const props = PropertiesService.getScriptProperties();
  
  // ===== STALE QUEUE PROTECTION =====
  const existingQueue = props.getProperty(TIKTOK_SYNC_QUEUE_KEY);
  if (existingQueue) {
    const queueTs = parseInt(props.getProperty(TIKTOK_SYNC_QUEUE_TS_KEY) || '0');
    const queueAge = Date.now() - queueTs;
    
    if (queueAge < TIKTOK_STALE_QUEUE_MS) {
      // Queue is still fresh → another chain is actively running, skip this trigger
      Logger.log(`[TikTok AutoSync] ⏳ Active queue found (age: ${Math.round(queueAge / 1000)}s). Skipping to avoid conflict.`);
      return;
    } else {
      // Queue is stale (zombie) → reset it
      Logger.log(`[TikTok AutoSync] ⚠️ Stale queue detected (age: ${Math.round(queueAge / 60000)} min). Resetting...`);
      props.deleteProperty(TIKTOK_SYNC_QUEUE_KEY);
      props.deleteProperty(TIKTOK_SYNC_QUEUE_TS_KEY);
      // Also cleanup any orphaned worker triggers
      cleanupWorkerTriggers_();
    }
  }
  
  // ===== BUILD QUEUE FROM ACTIVE CONFIG ROWS =====
  const confRows = getAllTikTokConfigRows();
  if (!confRows || confRows.length === 0) {
    Logger.log("[TikTok AutoSync] No config rows found. Skipping.");
    return;
  }
  
  const activeRows = confRows.filter(r => 
    r.auto_sync === true || String(r.auto_sync).toUpperCase() === 'TRUE'
  );
  if (activeRows.length === 0) {
    Logger.log("[TikTok AutoSync] No active auto-sync sheets found.");
    return;
  }
  
  // Build queue items: "report_type|sheet_name"
  const queueItems = activeRows.map(r => `${r.report_type}|${r.sheet_name}`);
  Logger.log(`[TikTok AutoSync] 📋 Built queue with ${queueItems.length} module(s): ${queueItems.join(', ')}`);
  
  // Save queue + timestamp
  props.setProperty(TIKTOK_SYNC_QUEUE_KEY, JSON.stringify(queueItems));
  props.setProperty(TIKTOK_SYNC_QUEUE_TS_KEY, String(Date.now()));
  
  // ===== PROCESS FIRST ITEM DIRECTLY (no need to chain for the first one) =====
  tiktokSyncWorker();
}

/**
 * Worker function: processes ONE module from the queue, then chains to the next.
 * Each invocation runs in its own GAS execution context (isolated 6-min limit).
 */
function tiktokSyncWorker() {
  const props = PropertiesService.getScriptProperties();
  
  // ===== READ QUEUE =====
  const queueJson = props.getProperty(TIKTOK_SYNC_QUEUE_KEY);
  if (!queueJson) {
    Logger.log('[TikTok Worker] Queue is empty. Nothing to do.');
    cleanupWorkerTriggers_();
    return;
  }
  
  let queue;
  try {
    queue = JSON.parse(queueJson);
  } catch (e) {
    Logger.log(`[TikTok Worker] ❌ Invalid queue JSON. Resetting. Error: ${e.message}`);
    props.deleteProperty(TIKTOK_SYNC_QUEUE_KEY);
    props.deleteProperty(TIKTOK_SYNC_QUEUE_TS_KEY);
    cleanupWorkerTriggers_();
    return;
  }
  
  if (!Array.isArray(queue) || queue.length === 0) {
    Logger.log('[TikTok Worker] ✅ Queue exhausted. All modules synced.');
    props.deleteProperty(TIKTOK_SYNC_QUEUE_KEY);
    props.deleteProperty(TIKTOK_SYNC_QUEUE_TS_KEY);
    cleanupWorkerTriggers_();
    return;
  }
  
  // ===== STALE QUEUE CHECK =====
  const queueTs = parseInt(props.getProperty(TIKTOK_SYNC_QUEUE_TS_KEY) || '0');
  if (Date.now() - queueTs > TIKTOK_STALE_QUEUE_MS) {
    Logger.log(`[TikTok Worker] ⚠️ Queue is stale (> ${TIKTOK_STALE_QUEUE_MS / 60000} min). Aborting.`);
    props.deleteProperty(TIKTOK_SYNC_QUEUE_KEY);
    props.deleteProperty(TIKTOK_SYNC_QUEUE_TS_KEY);
    cleanupWorkerTriggers_();
    return;
  }
  
  // ===== POP FIRST ITEM =====
  const currentItem = queue.shift(); // Remove first item
  const parts = currentItem.split('|');
  
  if (parts.length !== 2) {
    Logger.log(`[TikTok Worker] ⚠️ Invalid queue item: "${currentItem}". Skipping.`);
    // Save remaining queue and chain
    props.setProperty(TIKTOK_SYNC_QUEUE_KEY, JSON.stringify(queue));
    if (queue.length > 0) chainNextWorker_();
    else cleanupQueue_(props);
    return;
  }
  
  const reportType = parts[0];
  const sheetName = parts[1];
  
  Logger.log(`[TikTok Worker] 🔄 Processing: ${sheetName} (${reportType}) — ${queue.length} remaining in queue`);
  
  // ===== SAVE UPDATED QUEUE (remaining items) BEFORE processing =====
  // This ensures if this execution crashes, the current item won't be retried endlessly
  props.setProperty(TIKTOK_SYNC_QUEUE_KEY, JSON.stringify(queue));
  
  // ===== EXECUTE SYNC FOR THIS MODULE =====
  try {
    // Read the config row for this module
    const confRows = getAllTikTokConfigRows();
    const row = confRows.find(r => r.report_type === reportType && r.sheet_name === sheetName);
    
    if (!row) {
      Logger.log(`[TikTok Worker] ⚠️ Config row not found for ${reportType}|${sheetName}. Skipping.`);
    } else {
      // Get saved import config
      const userProps = PropertiesService.getUserProperties();
      const configKey = 'last_import_config_' + sheetName;
      const savedConfigJson = userProps.getProperty(configKey);
      
      if (!savedConfigJson) {
        Logger.log(`[TikTok Worker] ⚠️ No saved config for ${sheetName}. Skipping.`);
      } else {
        const savedConfig = JSON.parse(savedConfigJson);
        
        // Recalculate sync range
        const freshRange = recalcTikTokNextSyncRange(row);
        
        // Build refresh config
        const refreshConfig = {
          reportType: savedConfig.reportType,
          dimension: savedConfig.dimension,
          filters: savedConfig.filters || {},
          metrics: savedConfig.metrics,
          sheetName: row.sheet_name,
          updateMode: 'auto_refresh'
        };
        
        // Add date params based on report type
        const reportConfig = typeof REPORT_CONFIGS !== 'undefined' ? REPORT_CONFIGS[savedConfig.reportType] : null;
        if (reportConfig) {
          if (!reportConfig.noDateRange || savedConfig.reportType === 'post_data') {
            refreshConfig.startDate = freshRange.next_sync_start;
            refreshConfig.endDate = freshRange.next_sync_end;
          }
        }
        
        // Execute fetch
        const result = fetchBusinessDataFromSidebar(refreshConfig);
        
        if (result.success) {
          Logger.log(`[TikTok Worker] ✅ ${sheetName}: ${result.message}`);
        } else {
          Logger.log(`[TikTok Worker] ❌ ${sheetName}: ${result.message}`);
        }
      }
    }
  } catch (e) {
    Logger.log(`[TikTok Worker] ❌ Error processing ${sheetName}: ${e.message}`);
  }
  
  // ===== CHAIN TO NEXT MODULE OR CLEANUP =====
  if (queue.length > 0) {
    Logger.log(`[TikTok Worker] ⏭️ Chaining next module (${queue.length} remaining). Creating one-shot trigger...`);
    chainNextWorker_();
  } else {
    Logger.log('[TikTok Worker] ✅ All modules synced. Cleaning up queue.');
    cleanupQueue_(props);
  }
}

/**
 * Create a one-shot trigger to call tiktokSyncWorker after a short delay.
 * This ensures the next module runs in a fresh GAS execution context.
 */
function chainNextWorker_() {
  // First clean up any existing worker triggers to avoid duplicates
  cleanupWorkerTriggers_();
  
  ScriptApp.newTrigger('tiktokSyncWorker')
    .timeBased()
    .after(TIKTOK_CHAIN_DELAY_MS)
    .create();
  
  Logger.log(`[TikTok Worker] ⏱️ One-shot trigger created (${TIKTOK_CHAIN_DELAY_MS}ms delay).`);
}

/**
 * Clean up all one-shot worker triggers.
 */
function cleanupWorkerTriggers_() {
  const triggers = ScriptApp.getProjectTriggers();
  let cleaned = 0;
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'tiktokSyncWorker') {
      ScriptApp.deleteTrigger(t);
      cleaned++;
    }
  });
  if (cleaned > 0) {
    Logger.log(`[TikTok Worker] 🧹 Cleaned up ${cleaned} worker trigger(s).`);
  }
}

/**
 * Clean up queue properties after all modules are done.
 */
function cleanupQueue_(props) {
  props.deleteProperty(TIKTOK_SYNC_QUEUE_KEY);
  props.deleteProperty(TIKTOK_SYNC_QUEUE_TS_KEY);
  cleanupWorkerTriggers_();
}

// ============================================
// MONTHLY FULL FETCH TASK
// ============================================

/**
 * Monthly Full Fetch Task (Run manually or via Monthly Trigger)
 * Fetch all Post Data lifetime (from 2024-01-01 to Today).
 */
function tiktokMonthlyFullFetchTask() {
  const confRows = getAllTikTokConfigRows();
  if (!confRows || confRows.length === 0) {
    Logger.log("No System Config found. Skipping monthly fetch.");
    return;
  }
  
  // Only target active post_data rows
  const activePostRows = confRows.filter(r => 
    r.report_type === 'post_data' && 
    (r.auto_sync === true || String(r.auto_sync).toUpperCase() === 'TRUE')
  );

  if (activePostRows.length === 0) {
    Logger.log("No active post_data syncs found. Skipping.");
    return;
  }
  
  activePostRows.forEach(row => {
    try {
      Logger.log(`[TikTok MonthlyFetch] Syncing: ${row.sheet_name} (${row.report_type})`);
      
      const props = PropertiesService.getUserProperties();
      const configKey = 'last_import_config_' + row.sheet_name;
      const savedConfigJson = props.getProperty(configKey);
      if (!savedConfigJson) return;
      
      const savedConfig = JSON.parse(savedConfigJson);
      const today = new Date();
      
      const refreshConfig = {
        reportType: savedConfig.reportType,
        dimension: savedConfig.dimension,
        filters: savedConfig.filters || {},
        metrics: savedConfig.metrics,
        sheetName: row.sheet_name,
        updateMode: 'auto_refresh',
        startDate: '2024-01-01',
        endDate: formatDate(today)
      };
      
      // Execute fetch
      const result = fetchBusinessDataFromSidebar(refreshConfig);
      
      if (result.success) {
        Logger.log(`[TikTok MonthlyFetch] ✅ ${row.sheet_name}: ${result.message}`);
        
        // Update next_full_fetch to exactly next month on success
        const nextDate = new Date();
        nextDate.setMonth(nextDate.getMonth() + 1);
        upsertTikTokConfigRow(row.report_type, row.sheet_name, {
          next_full_fetch: getTikTokLastDayOfCurrentMonth()
        });
      } else {
        Logger.log(`[TikTok MonthlyFetch] ❌ ${row.sheet_name}: ${result.message}`);
      }
      
    } catch (e) {
      Logger.log(`[TikTok MonthlyFetch] Error on ${row.sheet_name}: ${e.message}`);
    }
  });
  
  Logger.log("[TikTok MonthlyFetch] All tasks completed.");
}

// ============================================
// MIGRATION (Legacy to New System)
// ============================================

/**
 * Run this ONCE to migrate from per-sheet triggers to the new centralized system.
 * It will:
 * 1. Find all 'autoRefreshData' triggers
 * 2. Get their mapped sheet names
 * 3. Read the legacy config from UserProperties
 * 4. Upsert into System_Config with auto_sync = true
 * 5. Delete the legacy triggers
 */
function migrateLegacyTikTokTriggers() {
  Logger.log('=== STARTING LOGIC MIGRATION ===');
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  let migratedCount = 0;
  
  // Create System_Config if not exists
  initTikTokConfigSheet();
  
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'autoRefreshData') {
      const triggerId = trigger.getUniqueId();
      const sheetName = props.getProperty('trigger_' + triggerId);
      
      if (sheetName) {
        // Read old config
        const configKey = 'last_import_config_' + sheetName;
        const savedConfigJson = props.getProperty(configKey);
        
        if (savedConfigJson) {
          try {
            const savedConfig = JSON.parse(savedConfigJson);
            
            // Upsert to new System_Config
            Logger.log(`Migrating sheet: ${sheetName} (Report: ${savedConfig.reportType})`);
            upsertTikTokConfigRow(savedConfig.reportType, sheetName, {
              auto_sync: true,
              last_date_start: savedConfig.startDate || '',
              last_date_end: savedConfig.endDate || ''
            });
            migratedCount++;
            
          } catch (e) {
            Logger.log(`Error parsing config for ${sheetName}: ${e.message}`);
          }
        }
        
        // Clean up legacy trigger mapping
        props.deleteProperty('trigger_' + triggerId);
      }
      
      // Delete legacy trigger
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  Logger.log(`=== MIGRATION COMPLETE. Successfully migrated: ${migratedCount} triggers ===`);
  if (migratedCount > 0) {
    // If we migrated something, turn on the new global trigger (default to 24h as safe fallback)
    updateTikTokSchedule(24);
    Logger.log('Started new global trigger (Daily at 1AM)');
  }
}
