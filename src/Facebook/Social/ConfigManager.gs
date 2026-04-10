/**
 * ConfigManager.gs
 * Multi-Sheet Config Architecture — Table-based System_Config with 13 columns.
 * Handles CRUD operations, UI endpoints, Dashboard data, and Auto-Sync coordination.
 */

const CONFIG_SHEET_NAME = 'System_Config';
const CONFIG_HEADERS = [
  'fanpage_id', 'fanpage_name', 'module', 'sheet_name', 'auto_sync',
  'sync_strategy', 'last_manual_fetch', 'last_auto_sync',
  'last_date_start', 'last_date_end',
  'next_sync_start', 'next_sync_end', 'next_full_fetch'
];
const MODULE_LABELS = {
  'page_insights': 'Page Insights',
  'audience_city': 'Audience by City',
  'audience_country': 'Audience by Country',
  'post_performance': 'Post Performance'
};

// ============================================
// SYSTEM_CONFIG SHEET CRUD
// ============================================

/**
 * Creates or repairs the System_Config sheet with the 13-column header.
 */
function initSystemConfigSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG_SHEET_NAME);
    sheet.getRange(1, 1, 1, CONFIG_HEADERS.length).setValues([CONFIG_HEADERS]);
    sheet.getRange(1, 1, 1, CONFIG_HEADERS.length)
      .setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, CONFIG_HEADERS.length, 140);
  } else {
    // Self-heal: check if header row is correct
    const existingHeaders = sheet.getRange(1, 1, 1, CONFIG_HEADERS.length).getValues()[0];
    if (existingHeaders[0] !== CONFIG_HEADERS[0] || existingHeaders.length < CONFIG_HEADERS.length) {
      sheet.getRange(1, 1, 1, CONFIG_HEADERS.length).setValues([CONFIG_HEADERS]);
      sheet.getRange(1, 1, 1, CONFIG_HEADERS.length)
        .setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

/**
 * Returns all config rows as an array of objects.
 */
function getAllConfigRows() {
  const sheet = initSystemConfigSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  
  const data = sheet.getRange(2, 1, lastRow - 1, CONFIG_HEADERS.length).getValues();
  return data.map((row, idx) => {
    const obj = {};
    CONFIG_HEADERS.forEach((h, i) => {
      obj[h] = row[i];
    });
    obj._rowIndex = idx + 2; // 1-indexed sheet row
    return obj;
  });
}

/**
 * Upsert a config row. Key = fanpage_id + module + sheet_name.
 * If exists: updates specified fields. If not: inserts new row.
 */
function upsertConfigRow(fanpageId, module, sheetName, updates) {
  const sheet = initSystemConfigSheet();
  const rows = getAllConfigRows();
  
  const existing = rows.find(r =>
    String(r.fanpage_id) === String(fanpageId) &&
    r.module === module &&
    r.sheet_name === sheetName
  );
  
  // Determine strategy
  const strategy = (module === 'post_performance') ? 'R-60' : 'T-3';
  
  if (existing) {
    // Update existing row
    const rowIdx = existing._rowIndex;
    const currentRow = sheet.getRange(rowIdx, 1, 1, CONFIG_HEADERS.length).getValues()[0];
    
    CONFIG_HEADERS.forEach((h, i) => {
      if (updates[h] !== undefined) {
        currentRow[i] = updates[h];
      }
    });
    currentRow[5] = strategy; // Always refresh strategy
    sheet.getRange(rowIdx, 1, 1, CONFIG_HEADERS.length).setValues([currentRow]);
  } else {
    // Insert new row
    const newRow = CONFIG_HEADERS.map(h => {
      if (h === 'fanpage_id') return fanpageId;
      if (h === 'module') return module;
      if (h === 'sheet_name') return sheetName;
      if (h === 'sync_strategy') return strategy;
      if (h === 'auto_sync') return false;
      if (h === 'next_full_fetch' && module === 'post_performance') {
        return getLastDayOfCurrentMonth();
      }
      if (updates[h] !== undefined) return updates[h];
      return '';
    });
    sheet.appendRow(newRow);
  }
}

/**
 * Toggle auto_sync for a specific row.
 */
function toggleAutoSync(fanpageId, module, sheetName, enabled) {
  upsertConfigRow(fanpageId, module, sheetName, { auto_sync: enabled });
}

/**
 * Recalculate next_sync_start/end for a specific config row by reading the target sheet.
 */
function recalcNextSyncRange(configRow) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(configRow.sheet_name);
  let nextStart = '', nextEnd = '';
  
  if (configRow.module === 'post_performance') {
    // Rolling 60
    const end = new Date();
    const start = new Date(); start.setDate(start.getDate() - 60);
    nextStart = formatDate(start);
    nextEnd = formatDate(end);
  } else {
    // T-3: find MAX(Date) in target sheet
    if (sheet && sheet.getLastRow() > 1) {
      const dr = sheet.getDataRange().getValues();
      let maxDate = new Date(1970, 0, 1);
      for (let i = 1; i < dr.length; i++) {
        const d = new Date(dr[i][0]);
        if (!isNaN(d) && d > maxDate) maxDate = d;
      }
      if (maxDate.getFullYear() > 1970) {
        const start = new Date(maxDate); start.setDate(start.getDate() - 3);
        nextStart = formatDate(start);
        nextEnd = formatDate(new Date());
      }
    }
    if (!nextStart) {
      // Fallback if sheet is empty
      const start = new Date(); start.setDate(start.getDate() - 3);
      nextStart = formatDate(start);
      nextEnd = formatDate(new Date());
    }
  }
  
  return { next_sync_start: nextStart, next_sync_end: nextEnd };
}

/**
 * Get last day of current month as YYYY-MM-DD
 */
function getLastDayOfCurrentMonth() {
  const now = new Date();
  const lastDay = new Date(now.getFullYear(), now.getMonth() + 1, 0);
  return formatDate(lastDay);
}

/**
 * Returns distinct fanpages from config.
 */
function getDistinctFanpages() {
  const rows = getAllConfigRows();
  const map = {};
  rows.forEach(r => {
    if (r.fanpage_id) {
      map[r.fanpage_id] = r.fanpage_name || r.fanpage_id;
    }
  });
  return Object.entries(map).map(([id, name]) => ({ id, name }));
}

/**
 * Returns config rows filtered by fanpage.
 */
function getConfigByFanpage(fanpageId) {
  return getAllConfigRows().filter(r => String(r.fanpage_id) === String(fanpageId));
}

// ============================================
// UI ENDPOINTS
// ============================================

/**
 * Check connection status on sidebar load.
 */
function checkInitialStatus() {
  try {
    const token = getPageAccessToken();
    if (token) {
      const testResult = testConnection(token);
      if (testResult.success) {
        return {
          isConnected: true,
          name: testResult.data.name || 'Connected Account',
          token: token
        };
      }
    }
    return { isConnected: false, name: '', token: null };
  } catch(e) {
    return { isConnected: false, name: '', token: null };
  }
}

/**
 * Disconnect and clean up.
 */
function deleteConnection() {
  deletePageAccessToken();
  stopAutomation(true);
  return true;
}

/**
 * Get Facebook Pages for sidebar dropdown.
 */
function getManagedPagesSidebar() {
  try {
    const token = getPageAccessToken();
    if (!token) return { success: false, error: "No token. Please re-connect." };
    
    const url = `https://graph.facebook.com/v24.0/me/accounts?access_token=${token}&limit=100`;
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const data = JSON.parse(response.getContentText());
    if (data.error) throw new Error(data.error.message);
    
    return {
      success: true,
      pages: (data.data || []).map(p => ({
        id: p.id,
        name: p.name,
        access_token: p.access_token
      }))
    };
  } catch(e) {
    return { success: false, error: e.message };
  }
}

/**
 * UI: Save page mapping (called when user selects a page in Fetch Data tab)
 */
function updatePageMapping(pageId, pageName, pageToken) {
  // Store token for legacy Code.gs compatibility
  const props = PropertiesService.getScriptProperties();
  props.setProperty(`PAGE_TOKEN_${pageId}`, pageToken);
  // Also store as last-used page
  props.setProperty('LAST_PAGE_ID', pageId);
  props.setProperty('LAST_PAGE_NAME', pageName);
  props.setProperty('LAST_PAGE_TOKEN', pageToken);
  return true;
}

/**
 * UI: Run Manual Import and register config rows.
 * Called from the Fetch Data tab.
 */
function runManualSyncFromUI(params) {
  // params: { fanpageId, fanpageName, fanpageToken, dateStart, dateEnd,
  //           modules: [{ module, sheetName }] }
  
  if (!params.fanpageId) throw new Error("Please select a Fanpage.");
  if (!params.dateStart || !params.dateEnd) throw new Error("Please select a date range.");
  if (!params.modules || params.modules.length === 0) throw new Error("Select at least one data module.");
  
  const now = formatDateTime(new Date());
  const results = [];
  
  // Build importConfig for each module group
  const importConfig = {
    pageId: params.fanpageId,
    pageName: params.fanpageName,
    pageAccessToken: params.fanpageToken,
    dateStart: params.dateStart,
    dateEnd: params.dateEnd,
    importPageInsights: false,
    importAudienceCity: false,
    importAudienceCountry: false,
    importPostInsights: false,
    isIncremental: true,
    isAutoSync: false
  };
  
  // Map modules to import flags and sheet names
  params.modules.forEach(m => {
    if (m.module === 'page_insights') {
      importConfig.importPageInsights = true;
      importConfig.pageMetricsSheet = m.sheetName;
    } else if (m.module === 'audience_city') {
      importConfig.importAudienceCity = true;
      importConfig.audienceCitySheet = m.sheetName;
    } else if (m.module === 'audience_country') {
      importConfig.importAudienceCountry = true;
      importConfig.audienceCountrySheet = m.sheetName;
    } else if (m.module === 'post_performance') {
      importConfig.importPostInsights = true;
      importConfig.postsSheet = m.sheetName;
    }
  });
  
  // Run the import
  const result = importPageAndPostInsights(importConfig);
  
  // Upsert config rows for each module
  params.modules.forEach(m => {
    const nextRange = recalcNextSyncRange({ module: m.module, sheet_name: m.sheetName });
    upsertConfigRow(params.fanpageId, m.module, m.sheetName, {
      fanpage_name: params.fanpageName,
      last_manual_fetch: now,
      last_date_start: params.dateStart,
      last_date_end: params.dateEnd,
      next_sync_start: nextRange.next_sync_start,
      next_sync_end: nextRange.next_sync_end,
      next_full_fetch: (m.module === 'post_performance') ? getLastDayOfCurrentMonth() : ''
    });
  });
  
  return result;
}

/**
 * UI: Save Auto-Sync toggle for a specific sheet row.
 */
function toggleAutoSyncFromUI(fanpageId, module, sheetName, enabled) {
  toggleAutoSync(fanpageId, module, sheetName, enabled);
  return true;
}

/**
 * UI: Update schedule (trigger frequency).
 */
function updateSchedule(freqHrs) {
  if (freqHrs === "0") {
    stopAutomation(true);
    return "Auto-Sync disabled.";
  }
  
  stopAutomation(true);
  const trigger = ScriptApp.newTrigger('autoSyncTask').timeBased();
  
  if (freqHrs === "24") {
    trigger.everyDays(1).atHour(1).create();
  } else {
    trigger.everyHours(parseInt(freqHrs)).create();
  }
  
  PropertiesService.getScriptProperties().setProperty('SYNC_INTERVAL', String(parseInt(freqHrs) * 60));
  PropertiesService.getScriptProperties().setProperty('SCHEDULE_SET_TIME', String(new Date().getTime()));
  return `Schedule active: Every ${freqHrs === "24" ? 'Day at 1AM' : freqHrs + ' hours'}`;
}

/**
 * UI: Get current schedule text.
 */
function getScheduleText() {
  const props = PropertiesService.getScriptProperties();
  const interval = props.getProperty('SYNC_INTERVAL');
  if (!interval) return 'Disabled';
  
  const hrs = parseInt(interval) / 60;
  const est = getGlobalNextRunEstimate();
  let txt = hrs >= 24 ? 'Daily (1 AM)' : `Every ${hrs} Hours`;
  if (est) txt += ` (Estimated Next Run: ~${est})`;
  return txt;
}

/**
 * Calculates estimated next run time based on global interval and last execution.
 */
function getGlobalNextRunEstimate() {
  const props = PropertiesService.getScriptProperties();
  const intervalMins = parseInt(props.getProperty('SYNC_INTERVAL'));
  if (!intervalMins) return null;
  
  const setTime = parseInt(props.getProperty('SCHEDULE_SET_TIME'));
  if (!setTime && intervalMins !== 24 * 60) return null;

  // Find latest last_auto_sync among all active configs to factor in drift
  const rows = getAllConfigRows();
  let maxLastSync = 0;
  rows.forEach(r => {
    if ((r.auto_sync === true || String(r.auto_sync).toUpperCase() === 'TRUE') && r.last_auto_sync) {
      if (r.last_auto_sync instanceof Date) {
        if (r.last_auto_sync.getTime() > maxLastSync) maxLastSync = r.last_auto_sync.getTime();
      } else {
        const d = new Date(r.last_auto_sync);
        if (!isNaN(d.getTime()) && d.getTime() > maxLastSync) maxLastSync = d.getTime();
      }
    }
  });

  if (intervalMins === 24 * 60) {
     // Daily at 1 AM. We find the next 1AM.
     const next = new Date();
     if (next.getHours() >= 1) {
       next.setDate(next.getDate() + 1);
     }
     next.setHours(1, 0, 0, 0);
     return Utilities.formatDate(next, Session.getScriptTimeZone(), 'HH:mm dd/MM');
  } else {
     // Every X hours
     const baseTime = maxLastSync > 0 ? maxLastSync : setTime;
     if (!baseTime) return null;

     let next = baseTime;
     const now = Date.now();
     const intervalMs = intervalMins * 60 * 1000;
     
     // Fast forward to future
     while (next < now) {
       next += intervalMs;
     }
     return Utilities.formatDate(new Date(next), Session.getScriptTimeZone(), 'HH:mm dd/MM');
  }
}

// ============================================
// DASHBOARD DATA
// ============================================

/**
 * UI: Get Dashboard Data grouped by Fanpage → Module → Sheets.
 */
function getDashboardData() {
  const rows = getAllConfigRows();
  const scheduleText = getScheduleText();
  
  // Group by fanpage
  const fanpageMap = {};
  rows.forEach(row => {
    const fpId = row.fanpage_id || 'unknown';
    if (!fanpageMap[fpId]) {
      fanpageMap[fpId] = { id: fpId, name: row.fanpage_name || fpId, modules: {} };
    }
    
    const mod = row.module || 'unknown';
    if (!fanpageMap[fpId].modules[mod]) {
      fanpageMap[fpId].modules[mod] = { label: MODULE_LABELS[mod] || mod, sheets: [] };
    }
    
    // Recalculate next sync range
    const nextRange = recalcNextSyncRange(row);
    
    // Safe Date stringifier for client serialization
    const safeDateStr = (val, isTime = false) => {
      if (!val) return isTime ? 'Never' : '';
      if (val instanceof Date) {
        return Utilities.formatDate(val, Session.getScriptTimeZone(), isTime ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd');
      }
      return String(val);
    };

    fanpageMap[fpId].modules[mod].sheets.push({
      sheetName: row.sheet_name,
      autoSync: row.auto_sync === true || row.auto_sync === 'TRUE',
      strategy: row.sync_strategy || 'T-3',
      lastManual: safeDateStr(row.last_manual_fetch, true),
      lastAuto: safeDateStr(row.last_auto_sync, true),
      nextSyncStart: nextRange.next_sync_start,
      nextSyncEnd: nextRange.next_sync_end,
      nextFullFetch: (mod === 'post_performance') ? safeDateStr(row.next_full_fetch || getLastDayOfCurrentMonth(), false) : null
    });
  });
  
  return {
    scheduleText: scheduleText,
    fanpages: Object.values(fanpageMap)
  };
}

/**
 * UI: Get config rows for the Auto-Sync tab, filtered by fanpage.
 */
function getAutoSyncConfig(fanpageId) {
  const rows = getConfigByFanpage(fanpageId);
  const grouped = {};
  
  rows.forEach(r => {
    const mod = r.module;
    if (!grouped[mod]) grouped[mod] = { label: MODULE_LABELS[mod] || mod, sheets: [] };
    grouped[mod].sheets.push({
      sheetName: r.sheet_name,
      autoSync: r.auto_sync === true || r.auto_sync === 'TRUE',
      strategy: r.sync_strategy || 'T-3'
    });
  });
  
  return {
    modules: Object.entries(grouped).map(([key, val]) => ({
      module: key,
      label: val.label,
      sheets: val.sheets
    }))
  };
}

/**
 * Bulk Stop Auto-Sync for multiple config rows.
 * @param {string[]} keys  Array of "fanpage_id|module|sheet_name" strings.
 * @returns {{ count: number }}
 */
function bulkStopAutoSync(keys) {
  let count = 0;
  keys.forEach(key => {
    const parts = key.split('|');
    if (parts.length === 3) {
      const [fanpageId, module, sheetName] = parts;
      upsertConfigRow(fanpageId, module, sheetName, { auto_sync: false });
      count++;
    }
  });
  return { count: count };
}
