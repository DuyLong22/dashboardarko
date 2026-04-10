// ============================================
// Code.gs - Main Entry Point (FIXED VERSION)
// ============================================

/**
 * Creates custom menu when spreadsheet opens
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🐼Marketing Data Connector🐼')
    .addItem('Open Dashboard', 'showSidebar')
    .addSeparator()
    .addItem('Schedule Auto Refresh', 'setupTriggers')
    .addItem('View Active Schedules', 'viewActiveTriggers')
    .addItem('Clear All Schedules', 'clearAllTriggers')
    .addToUi();
}

/**
 * Shows the main sidebar UI
 */
function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Marketing Data Connector')
    .setWidth(350);
  SpreadsheetApp.getUi().showSidebar(html);
}


// ============================================
// Config.gs - Configuration Management
// ============================================

/**
 * Save platform credentials securely
 */
function saveCredentials(platform, credentials) {
  const props = PropertiesService.getUserProperties();
  props.setProperty(`${platform}_credentials`, JSON.stringify(credentials));
  return { success: true, message: 'Credentials saved successfully' };
}

/**
 * Get platform credentials
 */
function getCredentials(platform) {
  const props = PropertiesService.getUserProperties();
  const creds = props.getProperty(`${platform}_credentials`);
  return creds ? JSON.parse(creds) : null;
}

/**
 * Delete platform credentials
 */
function deleteCredentials(platform) {
  const props = PropertiesService.getUserProperties();
  props.deleteProperty(`${platform}_credentials`);
  return { success: true };
}

/**
 * Get all connected platforms
 */
function getConnectedPlatforms() {
  const props = PropertiesService.getUserProperties();
  const platforms = [];
  
  if (props.getProperty('facebook_credentials')) platforms.push('facebook');
  
  return platforms;
}


// ============================================
// Facebook.gs - Facebook Marketing API
// ============================================

const FB_API_VERSION = 'v24.0';
const FB_BASE_URL = `https://graph.facebook.com/${FB_API_VERSION}`;

// Define action metric types
const ACTION_METRIC_TYPES = {
  'landing_page_view': 'landing_page_view',
  'cost_per_landing_page_view': 'landing_page_view',
  'messaging_conversation_started': 'onsite_conversion.messaging_conversation_started_7d',
  'cost_per_messaging_conversation_started': 'onsite_conversion.messaging_conversation_started_7d',
  'purchase': 'purchase',
  'cost_per_purchase': 'purchase',
  'purchase_conversion_value': 'purchase',
  'lead': 'lead',
  'cost_per_lead': 'lead',
  'lead_conversion_value': 'lead',
  'add_to_cart': 'add_to_cart',
  'cost_per_add_to_cart': 'add_to_cart',
  'add_to_cart_conversion_value': 'add_to_cart',
  'initiate_checkout': 'initiate_checkout',
  'cost_per_initiate_checkout': 'initiate_checkout',
  'initiate_checkout_conversion_value': 'initiate_checkout',
  'complete_registration': 'complete_registration',
  'cost_per_complete_registration': 'complete_registration',
  'complete_registration_conversion_value': 'complete_registration'
};

/**
 * Test Facebook connection
 */
function testFacebookConnection(accessToken) {
  try {
    const url = `${FB_BASE_URL}/me?access_token=${accessToken}`;
    const response = UrlFetchApp.fetch(url);
    const data = JSON.parse(response.getContentText());
    return { success: true, data: data };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Get Facebook Ad Accounts
 */
function getFacebookAdAccounts(accessToken) {
  try {
    const url = `${FB_BASE_URL}/me/adaccounts?access_token=${accessToken}&fields=id,name,account_status,currency,timezone_name&limit=500`;
    const response = UrlFetchApp.fetch(url);
    const data = JSON.parse(response.getContentText());
    return { success: true, accounts: data.data };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Get last import date from sheet to determine incremental update range
 */
function getLastImportDate(sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      return null;
    }
    
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return null;
    }
    
    const dates = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
    
    let maxDate = null;
    dates.forEach(row => {
      if (row[0]) {
        const dateStr = row[0].toString();
        if (!maxDate || dateStr > maxDate) {
          maxDate = dateStr;
        }
      }
    });
    
    return maxDate;
  } catch (e) {
    Logger.log('Error getting last import date: ' + e.message);
    return null;
  }
}

/**
 * ✅ FIXED: Create unique row key with proper null handling and date normalization
 */
function createRowKey(row, level, breakdowns) {
  const normalize = (val) => {
    if (val === null || val === undefined || val === '') return '';
    
    // ✅ Handle Date objects from sheet
    if (val instanceof Date) {
      return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    }
    
    const str = String(val).trim();
    
    // ✅ Normalize date format (handle YYYY-MM-DD strings)
    if (str.match(/^\d{4}-\d{2}-\d{2}/)) {
      return str.substring(0, 10); // Extract YYYY-MM-dd only
    }
    
    // ✅ Handle other date string formats (e.g., "Tue Oct 28 2025...")
    if (str.match(/^(Mon|Tue|Wed|Thu|Fri|Sat|Sun)/)) {
      try {
        const date = new Date(str);
        return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } catch (e) {
        return str;
      }
    }
    
    return str;
  };
  
  const parts = [
    normalize(row.date_start),
    normalize(row.date_stop),
    normalize(row.account_name)
  ];
  
  // ✅ Only add level-specific fields if they exist in the row
  if (level === 'campaign' || level === 'adset' || level === 'ad') {
    if (row.campaign_name !== undefined) {
      parts.push(normalize(row.campaign_name));
    }
  }
  if (level === 'adset' || level === 'ad') {
    if (row.adset_name !== undefined) {
      parts.push(normalize(row.adset_name));
    }
  }
  if (level === 'ad') {
    if (row.ad_name !== undefined) {
      parts.push(normalize(row.ad_name));
    }
  }
  
  // Add breakdown dimensions if any
  if (breakdowns && breakdowns.length > 0) {
    breakdowns.forEach(breakdown => {
      if (row[breakdown] !== undefined) {
        parts.push(normalize(row[breakdown]));
      }
    });
  }
  
  return parts.join('|');
}

/**
 * Split date range into chunks for large data
 */
function splitDateRangeIntoChunks(dateStart, dateEnd, chunkDays = 30) {
  const chunks = [];
  let currentStart = new Date(dateStart);
  const endDate = new Date(dateEnd);
  
  while (currentStart <= endDate) {
    let currentEnd = new Date(currentStart);
    currentEnd.setDate(currentEnd.getDate() + chunkDays - 1);
    if (currentEnd > endDate) currentEnd = endDate;
    
    chunks.push({
      start: formatDate(currentStart),
      end: formatDate(currentEnd)
    });
    
    currentStart.setDate(currentStart.getDate() + chunkDays);
  }
  return chunks;
}

/**
 * Fetch Facebook Ads Insights with chunking for large data
 */
function fetchFacebookInsights(config) {
  const {
    dateStart,
    dateEnd,
    breakdowns
  } = config;
  const rangeDays = (new Date(dateEnd) - new Date(dateStart)) / (1000 * 60 * 60 * 24);
  const hasBreakdowns = breakdowns && breakdowns.length > 0;
  let allData = [];
  
  const chunkSize = hasBreakdowns ? 15 : 30;
  if (rangeDays > 90 || (hasBreakdowns && rangeDays > 30)) {
    const chunks = splitDateRangeIntoChunks(dateStart, dateEnd, chunkSize);
    chunks.forEach((chunk, index) => {
      Logger.log(`Fetching chunk ${index + 1}/${chunks.length}: ${chunk.start} to ${chunk.end}`);
      const chunkConfig = { ...config, dateStart: chunk.start, dateEnd: chunk.end };
      const chunkResult = fetchInsightsSingle(chunkConfig);
      if (chunkResult.success) {
        allData.push(...chunkResult.data);
      } else {
        Logger.log(`Chunk ${index + 1} failed: ${chunkResult.error}. Skipping...`);
      }
      Utilities.sleep(1000);
    });
  } else {
    const result = fetchInsightsSingle(config);
    if (result.success) allData = result.data;
  }
  
  return { 
    success: allData.length > 0, 
    data: allData, 
    count: allData.length,
    selectedMetrics: config.selectedMetrics || [] 
  };
}

/**
 * Core fetch for single range (original logic with async fallback)
 */
function fetchInsightsSingle(config) {
  const {
    accessToken,
    adAccountId,
    dateStart,
    dateEnd,
    level,
    fields,
    selectedMetrics,
    breakdowns,
    hasActionMetrics,
    limit = 1000
  } = config;
  try {
    const allData = [];
    let nextUrl = null;
    let apiFields = [...fields];
    
    // Add dimension fields based on level
    const dimensionFields = [];
    if (level === 'campaign' || level === 'adset' || level === 'ad') {
      dimensionFields.push('campaign_name');
    }
    if (level === 'adset' || level === 'ad') {
      dimensionFields.push('adset_name');
    }
    if (level === 'ad') {
      dimensionFields.push('ad_name');
    }
    if (selectedMetrics.includes('objective')) {
      dimensionFields.push('objective');
    }
    if (selectedMetrics.includes('optimization_goal')) {
      dimensionFields.push('optimization_goal');
    }
    
    // Add dimension fields to apiFields if not already included
    dimensionFields.forEach(field => {
      if (!apiFields.includes(field)) {
        apiFields.push(field);
      }
    });
    
    if (hasActionMetrics) {
      const actionApiFields = ['actions', 'action_values', 'cost_per_action_type'];
      actionApiFields.forEach(field => {
        if (!apiFields.includes(field)) apiFields.push(field);
      });
    }
    
    const baseUrl = `${FB_BASE_URL}/${adAccountId}/insights`;
    const params = {
      access_token: accessToken,
      level: level,
      fields: apiFields.join(','),
      limit: limit.toString(),
      time_increment: '1',
      time_range: JSON.stringify({ since: dateStart, until: dateEnd }),
      action_report_time: 'conversion'
    };
    
    const hasBreakdowns = breakdowns && breakdowns.length > 0;
    const today = formatDate(new Date());
    const isTodayIncluded = dateEnd >= today;
    
    if (hasBreakdowns) {
      params.breakdowns = breakdowns.join(',');
      if (isTodayIncluded) {
        Logger.log('Warning: Breakdowns with today\'s data may be preliminary or empty.');
      }
    }
    
    if (hasActionMetrics && config.actionBreakdowns) {
      params.action_breakdowns = config.actionBreakdowns.join(',');
    }
    
    const queryString = Object.entries(params).map(([k, v]) => `${k}=${encodeURIComponent(v)}`).join('&');
    nextUrl = `${baseUrl}?${queryString}`;
    
    while (nextUrl) {
      Utilities.sleep(200);
      const response = UrlFetchApp.fetch(nextUrl, { muteHttpExceptions: true });
      const jsonData = JSON.parse(response.getContentText());
      
      if (jsonData.error) {
        throw new Error(jsonData.error.message);
      }
      
      if (jsonData.data && jsonData.data.length > 0) {
        allData.push(...jsonData.data);
      }
      
      nextUrl = jsonData.paging && jsonData.paging.next ? jsonData.paging.next : null;
      
      if (allData.length > 50000) {
        Logger.log('Warning: Reached 50k rows limit');
        break;
      }
    }
    
    if (allData.length === 0 && hasBreakdowns && isTodayIncluded) {
      Logger.log('Fallback: Pulling aggregate data without breakdowns.');
      const fallbackConfig = { ...config, breakdowns: [] };
      const fallbackResult = fetchInsightsSingle(fallbackConfig);
      if (fallbackResult.success) allData.push(...fallbackResult.data);
    }
    
    return { success: true, data: allData, count: allData.length };
  } catch (e) {
    Logger.log(`Sync fetch failed: ${e.message}. Trying async fallback.`);
    return fetchAsyncInsights(config);
  }
}

/**
 * Async fallback for large or failing queries
 */
function fetchAsyncInsights(config) {
  const {
    accessToken,
    adAccountId,
    dateStart,
    dateEnd,
    level,
    fields,
    selectedMetrics,
    breakdowns,
    hasActionMetrics
  } = config;
  try {
    let apiFields = [...fields];
    
    // Add dimension fields based on level (same as in fetchInsightsSingle)
    const dimensionFields = [];
    if (level === 'campaign' || level === 'adset' || level === 'ad') {
      dimensionFields.push('campaign_name');
    }
    if (level === 'adset' || level === 'ad') {
      dimensionFields.push('adset_name');
    }
    if (level === 'ad') {
      dimensionFields.push('ad_name');
    }
    if (selectedMetrics.includes('objective')) {
      dimensionFields.push('objective');
    }
    if (selectedMetrics.includes('optimization_goal')) {
      dimensionFields.push('optimization_goal');
    }
    
    // Add dimension fields to apiFields if not already included
    dimensionFields.forEach(field => {
      if (!apiFields.includes(field)) {
        apiFields.push(field);
      }
    });
    
    if (hasActionMetrics) {
      const actionApiFields = ['actions', 'action_values', 'cost_per_action_type'];
      actionApiFields.forEach(field => {
        if (!apiFields.includes(field)) apiFields.push(field);
      });
    }
    
    const baseUrl = `${FB_BASE_URL}/${adAccountId}/insights`;
    const params = {
      access_token: accessToken,
      level: level,
      fields: apiFields.join(','),
      time_increment: '1',
      time_range: JSON.stringify({ since: dateStart, until: dateEnd }),
      action_report_time: 'conversion',
      async: 'true'
    };
    
    if (breakdowns && breakdowns.length > 0) params.breakdowns = breakdowns.join(',');
    if (hasActionMetrics && config.actionBreakdowns) params.action_breakdowns = config.actionBreakdowns.join(',');
    
    const queryString = Object.entries(params).map(([k, v]) => `${k}=${encodeURIComponent(v)}`).join('&');
    const response = UrlFetchApp.fetch(baseUrl, {
      method: 'post',
      payload: queryString,
      muteHttpExceptions: true
    });
    const jsonData = JSON.parse(response.getContentText());
    
    if (jsonData.error) throw new Error(jsonData.error.message);
    
    const reportRunId = jsonData.report_run_id;
    let status = 'Job Pending';
    let allData = [];
    
    const startTime = new Date().getTime();
    while (status !== 'Job Completed' && (new Date().getTime() - startTime) < 300000) {
      Utilities.sleep(5000);
      const statusResponse = UrlFetchApp.fetch(`${FB_BASE_URL}/${reportRunId}?access_token=${accessToken}`);
      const statusData = JSON.parse(statusResponse.getContentText());
      status = statusData.async_status;
      if (status === 'Job Failed') throw new Error('Async job failed');
    }
    
    if (status === 'Job Completed') {
      let nextUrl = `${FB_BASE_URL}/${reportRunId}/insights?access_token=${accessToken}`;
      while (nextUrl) {
        const insightsResponse = UrlFetchApp.fetch(nextUrl);
        const insightsData = JSON.parse(insightsResponse.getContentText());
        if (insightsData.data) allData.push(...insightsData.data);
        nextUrl = insightsData.paging && insightsData.paging.next ? insightsData.paging.next : null;
      }
    }
    
    return { success: allData.length > 0, data: allData, count: allData.length };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Parse action-based metrics from Facebook API response
 */
function parseActionMetrics(row, selectedMetrics) {
  const actionMetrics = {};
  
  if (!selectedMetrics || selectedMetrics.length === 0) {
    return actionMetrics;
  }
  
  const neededActionTypes = new Set();
  selectedMetrics.forEach(metric => {
    if (ACTION_METRIC_TYPES[metric]) {
      neededActionTypes.add(ACTION_METRIC_TYPES[metric]);
    }
  });
  
  neededActionTypes.forEach(actionType => {
    actionMetrics[actionType] = {
      value: 0,
      cost_per: 0,
      conversion_value: 0
    };
  });
  
  if (row.actions && Array.isArray(row.actions)) {
    row.actions.forEach(action => {
      if (neededActionTypes.has(action.action_type)) {
        actionMetrics[action.action_type].value = parseFloat(action.value) || 0;
      }
    });
  }
  
  if (row.cost_per_action_type && Array.isArray(row.cost_per_action_type)) {
    row.cost_per_action_type.forEach(costAction => {
      if (neededActionTypes.has(costAction.action_type)) {
        actionMetrics[costAction.action_type].cost_per = parseFloat(costAction.value) || 0;
      }
    });
  }
  
  if (row.action_values && Array.isArray(row.action_values)) {
    row.action_values.forEach(actionValue => {
      if (neededActionTypes.has(actionValue.action_type)) {
        actionMetrics[actionValue.action_type].conversion_value = parseFloat(actionValue.value) || 0;
      }
    });
  }
  
  return actionMetrics;
}

/**
 * Convert row to array based on headers
 */
function rowToArray(row, headers, selectedMetrics, breakdowns) { // Added breakdowns parameter
  const rowData = [];
  
  const actionMapping = {
    'landing_page_view': 'landing_page_view',
    'cost_per_landing_page_view': 'landing_page_view',
    'messaging_conversation_started': 'onsite_conversion.messaging_conversation_started_7d',
    'cost_per_messaging_conversation_started': 'onsite_conversion.messaging_conversation_started_7d',
    'purchase': 'purchase',
    'cost_per_purchase': 'purchase',
    'purchase_conversion_value': 'purchase',
    'lead': 'lead',
    'cost_per_lead': 'lead',
    'lead_conversion_value': 'lead',
    'add_to_cart': 'add_to_cart',
    'cost_per_add_to_cart': 'add_to_cart',
    'add_to_cart_conversion_value': 'add_to_cart',
    'initiate_checkout': 'initiate_checkout',
    'cost_per_initiate_checkout': 'initiate_checkout',
    'initiate_checkout_conversion_value': 'initiate_checkout',
    'complete_registration': 'complete_registration',
    'cost_per_complete_registration': 'complete_registration',
    'complete_registration_conversion_value': 'complete_registration'
  };
  
  const actionMetrics = parseActionMetrics(row, selectedMetrics);
  
  // Define string fields including breakdowns
  const stringFields = [
    'date_start', 'date_stop', 'account_name', 'campaign_name', 'adset_name', 'ad_name',
    'objective', 'optimization_goal', ...(breakdowns || [])
  ];
  
  headers.forEach(header => {
    if (stringFields.includes(header)) {
      rowData.push(row[header] || '');
    } else if (actionMapping[header]) {
      const actionType = actionMapping[header];
      const metrics = actionMetrics[actionType] || { value: 0, cost_per: 0, conversion_value: 0 };
      
      if (header.startsWith('cost_per_')) {
        rowData.push(metrics.cost_per);
      } else if (header.endsWith('_conversion_value')) {
        rowData.push(metrics.conversion_value);
      } else {
        rowData.push(metrics.value);
      }
    } else {
      rowData.push(row[header] ? parseFloat(row[header]) : 0);
    }
  });
  
  return rowData;
}

/**
 * Compare two arrays for equality
 */
function arraysEqual(arr1, arr2) {
  if (arr1.length !== arr2.length) return false;
  for (let i = 0; i < arr1.length; i++) {
    if (arr1[i] !== arr2[i]) return false;
  }
  return true;
}

/**
 * Build headers from selected metrics
 */
function buildHeaders(selectedMetrics, level, breakdowns) { // Added breakdowns parameter
  const headers = ['date_start', 'date_stop', 'account_name'];
  
  if (level === 'campaign' || level === 'adset' || level === 'ad') {
    headers.push('campaign_name');
  }
  if (level === 'adset' || level === 'ad') {
    headers.push('adset_name');
  }
  if (level === 'ad') {
    headers.push('ad_name');
  }
  
  // Add breakdowns before metrics
  if (breakdowns && breakdowns.length > 0) {
    breakdowns.forEach(breakdown => {
      if (!headers.includes(breakdown)) {
        headers.push(breakdown);
      }
    });
  }
  
  const basicMetrics = [
    'spend', 'clicks', 'cpc', 'ctr', 'inline_link_clicks', 'cost_per_inline_link_click',
    'inline_link_click_ctr', 'objective', 'optimization_goal', 'cpm', 'frequency',
    'impressions', 'reach', 'unique_clicks', 'cost_per_unique_click',
    'unique_inline_link_clicks', 'cost_per_unique_inline_link_click'
  ];
  
  basicMetrics.forEach(metric => {
    if (selectedMetrics.includes(metric)) {
      headers.push(metric);
    }
  });
  
  const actionMetricsList = [
    'landing_page_view', 'cost_per_landing_page_view',
    'messaging_conversation_started', 'cost_per_messaging_conversation_started',
    'purchase', 'cost_per_purchase', 'purchase_conversion_value',
    'lead', 'cost_per_lead', 'lead_conversion_value',
    'add_to_cart', 'cost_per_add_to_cart', 'add_to_cart_conversion_value',
    'initiate_checkout', 'cost_per_initiate_checkout', 'initiate_checkout_conversion_value',
    'complete_registration', 'cost_per_complete_registration', 'complete_registration_conversion_value'
  ];
  
  actionMetricsList.forEach(metric => {
    if (selectedMetrics.includes(metric)) {
      headers.push(metric);
    }
  });
  
  return headers;
}

/**
 * ✅ FIXED: Write Facebook data to sheet with PROPER incremental update
 */
function writeFacebookDataToSheet(data, sheetName, selectedMetrics, config) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  
  let updateMode = config.updateMode || 'incremental';
  const level = config.level || 'ad';
  const breakdowns = config.breakdowns || [];
  
  // Build new headers (updated to include breakdowns)
  const newHeaders = buildHeaders(selectedMetrics, level, breakdowns);
  
  // ✅ Store config for next time
  const props = PropertiesService.getUserProperties();
  props.setProperty('last_sheet_config_' + sheetName, JSON.stringify({
    level: level,
    breakdowns: breakdowns,
    headers: newHeaders,
    metrics: selectedMetrics,
    timestamp: new Date().toISOString()
  }));
  
  // ✅ Header validation - WARN only, don't force full import
  let headersMismatch = false;
  let oldHeaders = [];
  let oldConfig = null;
  
  if (sheet && sheet.getLastRow() > 0) {
    const lastCol = sheet.getLastColumn();
    if (lastCol > 0) {
      oldHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
      
      // Get previous config
      const savedConfig = props.getProperty('last_sheet_config_' + sheetName);
      if (savedConfig) {
        oldConfig = JSON.parse(savedConfig);
      }
      
      // Compare headers
      if (!arraysEqual(newHeaders, oldHeaders)) {
        headersMismatch = true;
        Logger.log('⚠️ Headers mismatch detected!');
        Logger.log('Old headers: ' + oldHeaders.join(', '));
        Logger.log('New headers: ' + newHeaders.join(', '));
        
        // ✅ Only warn, let user decide
        if (updateMode === 'incremental') {
          Logger.log('⚠️ WARNING: Headers changed but Incremental mode selected');
          Logger.log('💡 Recommendation: Use Full Import mode when changing metrics/level');
        }
      }
    }
  }
  
  if (data.length === 0) {
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    sheet.getRange(1, 1).setValue('No data found for selected criteria');
    return { success: true, message: 'No data found' };
  }
  
  // ============================================
  // FULL IMPORT MODE
  // ============================================
  if (updateMode === 'full') {
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    } else {
      sheet.clear();
    }
    
    sheet.appendRow(newHeaders);
    
    const rows = data.map(row => rowToArray(row, newHeaders, selectedMetrics, breakdowns)); // Pass breakdowns
    
    if (rows.length > 0) {
      sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    }
    
    // Format header
    sheet.getRange(1, 1, 1, newHeaders.length)
      .setFontWeight('bold')
      .setBackground('#4285f4')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    
    return { 
      success: true, 
      message: `Full import completed: ${data.length} rows imported to ${sheetName}`, 
      rows: data.length,
      mode: 'full'
    };
  }
  
  // ============================================
  // ✅ INCREMENTAL MODE - PROPERLY FIXED
  // ============================================
  
  if (!sheet) {
    // First time import, create new sheet
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(newHeaders);
    
    const rows = data.map(row => rowToArray(row, newHeaders, selectedMetrics, breakdowns)); // Pass breakdowns
    if (rows.length > 0) {
      sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    }
    
    sheet.getRange(1, 1, 1, newHeaders.length)
      .setFontWeight('bold')
      .setBackground('#4285f4')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    
    return { 
      success: true, 
      message: `Initial import: ${data.length} rows imported to ${sheetName}`, 
      rows: data.length,
      mode: 'initial'
    };
  }
  
  // Existing sheet - incremental update
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const existingData = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  
  const existingKeys = new Map();
  existingData.forEach((rowArray, index) => {
    const rowObj = {};
    newHeaders.forEach((header, colIndex) => {
      rowObj[header] = rowArray[colIndex];
    });
    const key = createRowKey(rowObj, level, breakdowns);
    existingKeys.set(key, { rowIndex: index + 2, data: rowArray });
  });
  
  let inserted = 0;
  let updated = 0;
  let skipped = 0;
  const newRows = [];
  const updates = [];
  
  data.forEach(apiRow => {
    const rowArray = rowToArray(apiRow, newHeaders, selectedMetrics, breakdowns);
    const rowObj = {};
    newHeaders.forEach((header, colIndex) => {
      rowObj[header] = rowArray[colIndex];
    });
    const key = createRowKey(rowObj, level, breakdowns);
    
    if (existingKeys.has(key)) {
      const existing = existingKeys.get(key);
      if (!arraysEqual(rowArray, existing.data)) {
        updates.push({ rowIndex: existing.rowIndex, data: rowArray });
        updated++;
      } else {
        skipped++;
      }
    } else {
      newRows.push(rowArray);
      inserted++;
    }
  });
  
  // Append new rows in batch
  if (newRows.length > 0) {
    const newRowStart = lastRow + 1;
    sheet.getRange(newRowStart, 1, newRows.length, newHeaders.length).setValues(newRows);
  }
  
  // Update existing rows one by one (since they may be scattered)
  updates.forEach(update => {
    sheet.getRange(update.rowIndex, 1, 1, newHeaders.length).setValues([update.data]);
  });
  
  // Format header if needed
  sheet.getRange(1, 1, 1, newHeaders.length)
    .setFontWeight('bold')
    .setBackground('#4285f4')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  
  return {
    success: true,
    message: `Incremental update: ${inserted} new rows added, ${updated} rows updated, ${skipped} rows unchanged in ${sheetName}`,
    inserted: inserted,
    updated: updated,
    skipped: skipped,
    total: data.length,
    mode: 'incremental'
  };
}

/**
 * Format date to YYYY-MM-DD
 */
function formatDate(date) {
  return Utilities.formatDate(date, 'UTC', 'yyyy-MM-dd');
}

/**
 * Get date range presets
 */
function getDateRangePresets() {
  const now = new Date();
  const yesterday = new Date(now);
  yesterday.setDate(yesterday.getDate() - 1);
  
  const last7days = new Date(now);
  last7days.setDate(last7days.getDate() - 7);
  
  const last30days = new Date(now);
  last30days.setDate(last30days.getDate() - 30);
  
  const thisMonthStart = new Date(now.getFullYear(), now.getMonth(), 1);
  
  const lastMonthStart = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const lastMonthEnd = new Date(now.getFullYear(), now.getMonth(), 0);
  
  return {
    yesterday: { start: formatDate(yesterday), end: formatDate(yesterday) },
    last7days: { start: formatDate(last7days), end: formatDate(now) },
    last30days: { start: formatDate(last30days), end: formatDate(now) },
    thisMonth: { start: formatDate(thisMonthStart), end: formatDate(now) },
    lastMonth: { start: formatDate(lastMonthStart), end: formatDate(lastMonthEnd) },
    today: { start: formatDate(now), end: formatDate(now) }
  };
}


// ============================================
// Logging.gs - Enhanced Logging System
// ============================================

/**
 * ✨ NEW: Enhanced logging to sheet
 */
function logToSheetEnhanced(logEntry) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let logSheet = ss.getSheetByName('Logs');
   
    if (!logSheet) {
      logSheet = ss.insertSheet('Logs');
      logSheet.appendRow([
        'Name', 'Type', 'Timestamp', 'Sheet', 'Message', 'Performance (ms)', 'User', 'Status', 'Details'
      ]);
      logSheet.setFrozenRows(1);
    }
    
    const user = Session.getEffectiveUser().getEmail();
    const timestamp = new Date();
    
    const details = logEntry.metadata ? JSON.stringify(logEntry.metadata) : '';
    
    logSheet.appendRow([
      logEntry.name || 'Unnamed',
      logEntry.type || 'General',
      timestamp,
      logEntry.sheet || 'N/A',
      logEntry.message || '',
      logEntry.performanceMs || 0,
      user,
      logEntry.status || 'INFO',
      details
    ]);
    
  } catch (e) {
    Logger.log('Logging error: ' + e.message);
  }
}

/**
 * Start performance timer
 */
function startPerformanceTimer() {
  return new Date().getTime();
}

/**
 * Get performance duration
 */
function getPerformanceDuration(startTime) {
  return new Date().getTime() - startTime;
}
/**
 * ✨ NEW: View logs with filtering
 */
function viewLogsDialog() {
  const html = HtmlService.createHtmlOutputFromFile('LogsViewer')
    .setWidth(900)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'View Logs');
}
/**
 * ✨ NEW: Get logs data for viewer
 */
function getLogsData(filterType, limit) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName('Logs');
   
    if (!logSheet || logSheet.getLastRow() <= 1) {
      return { success: true, logs: [] };
    }
   
    const lastRow = logSheet.getLastRow();
    const startRow = Math.max(2, lastRow - (limit || 100) + 1);
    const numRows = lastRow - startRow + 1;
   
    const data = logSheet.getRange(startRow, 1, numRows, 9).getValues();
   
    // Filter by type if specified
    let logs = data.map(row => ({
      name: row[0],
      type: row[1],
      timestamp: row[2],
      sheet: row[3],
      message: row[4],
      performance: row[5],
      user: row[6],
      status: row[7],
      details: row[8]
    }));
   
    if (filterType && filterType !== 'all') {
      logs = logs.filter(log => log.type === filterType);
    }
   
    // Reverse to show newest first
    logs.reverse();
   
    return { success: true, logs: logs };
   
  } catch (e) {
    return { success: false, error: e.message };
  }
}
/**
 * ✨ NEW: Clear old logs (keep last N days)
 */
function clearOldLogs(daysToKeep) {
  const startTime = startPerformanceTimer();
 
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName('Logs');
   
    if (!logSheet || logSheet.getLastRow() <= 1) {
      return { success: true, message: 'No logs to clear' };
    }
   
    const cutoffDate = new Date();
    cutoffDate.setDate(cutoffDate.getDate() - (daysToKeep || 30));
   
    const data = logSheet.getRange(2, 3, logSheet.getLastRow() - 1, 1).getValues(); // Timestamp column
   
    let rowsToDelete = 0;
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] < cutoffDate) {
        rowsToDelete++;
      } else {
        break; // Assuming logs are sorted by date
      }
    }
   
    if (rowsToDelete > 0) {
      logSheet.deleteRows(2, rowsToDelete);
     
      logToSheetEnhanced({
        name: '🧹 Clean Logs',
        type: 'Maintenance',
        sheet: 'Logs',
        message: `Deleted ${rowsToDelete} log entries older than ${daysToKeep} days`,
        performanceMs: getPerformanceDuration(startTime),
        status: 'SUCCESS',
        metadata: {
          rowsDeleted: rowsToDelete,
          cutoffDate: cutoffDate.toISOString()
        }
      });
     
      return { success: true, message: `Cleared ${rowsToDelete} old log entries` };
    } else {
      return { success: true, message: 'No old logs to clear' };
    }
   
  } catch (e) {
    logToSheetEnhanced({
      name: '🧹 Clean Logs',
      type: 'Maintenance',
      sheet: 'Logs',
      message: 'Error: ' + e.message,
      performanceMs: getPerformanceDuration(startTime),
      status: 'ERROR',
      metadata: { error: e.stack }
    });
   
    return { success: false, error: e.message };
  }
}

// ============================================
// Triggers.gs - Scheduled Refresh (FIXED - Multi-sheet Support)
// ============================================

/**
 * ✅ FIXED: Setup triggers - only show existing sheets
 */
function setupTriggers() {
  const startTime = startPerformanceTimer();
  const ui = SpreadsheetApp.getUi();
 
  try {
    const props = PropertiesService.getUserProperties();
    const allKeys = props.getKeys();
    
    // ✅ Get actual sheets from spreadsheet
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const actualSheets = ss.getSheets().map(sheet => sheet.getName());
    
    // ✅ Filter configs to only include existing sheets
    const sheetConfigs = [];
    allKeys.forEach(key => {
      if (key.startsWith('last_sheet_config_')) {
        const sheetName = key.replace('last_sheet_config_', '');
        
        // ✅ Only add if sheet actually exists
        if (actualSheets.includes(sheetName)) {
          sheetConfigs.push(sheetName);
        } else {
          // ✅ Optional: Clean up old configs
          Logger.log(`Cleaning up config for deleted sheet: ${sheetName}`);
          props.deleteProperty(key);
        }
      }
    });
   
    if (sheetConfigs.length === 0) {
      ui.alert('No sheets found',
        'Please import data to at least one sheet first before setting up auto-refresh.',
        ui.ButtonSet.OK);
     
      logToSheetEnhanced({
        name: '⚙️ Trigger Setup',
        type: 'Settings',
        sheet: 'N/A',
        message: 'Failed: No sheets available for auto-refresh setup',
        performanceMs: getPerformanceDuration(startTime),
        status: 'WARNING'
      });
      return;
    }
   
    let sheetListText = 'Available sheets:\n\n';
    sheetConfigs.forEach((name, index) => {
      sheetListText += `${index + 1}. ${name}\n`;
    });
    sheetListText += `\nEnter sheet number (1-${sheetConfigs.length}):`;
   
    const sheetResponse = ui.prompt(
      'Select Sheet for Auto Refresh',
      sheetListText,
      ui.ButtonSet.OK_CANCEL
    );
   
    if (sheetResponse.getSelectedButton() !== ui.Button.OK) {
      logToSheetEnhanced({
        name: '⚙️ Trigger Setup',
        type: 'Settings',
        sheet: 'N/A',
        message: 'Cancelled by user',
        performanceMs: getPerformanceDuration(startTime),
        status: 'INFO'
      });
      return;
    }
   
    const sheetIndex = parseInt(sheetResponse.getResponseText()) - 1;
    if (isNaN(sheetIndex) || sheetIndex < 0 || sheetIndex >= sheetConfigs.length) {
      ui.alert('Invalid selection');
     
      logToSheetEnhanced({
        name: '⚙️ Trigger Setup',
        type: 'Settings',
        sheet: 'N/A',
        message: 'Failed: Invalid sheet selection',
        performanceMs: getPerformanceDuration(startTime),
        status: 'ERROR'
      });
      return;
    }
   
    const selectedSheet = sheetConfigs[sheetIndex];
   
    const frequencyResponse = ui.prompt(
      'Schedule Auto Refresh for: ' + selectedSheet,
      'Enter refresh frequency:\n1 = Hourly\n2 = Daily\n3 = Weekly',
      ui.ButtonSet.OK_CANCEL
    );
   
    if (frequencyResponse.getSelectedButton() !== ui.Button.OK) {
      return;
    }
   
    const frequency = frequencyResponse.getResponseText();
   
    clearTriggersForSheet(selectedSheet);
   
    let trigger;
    let scheduleText = '';
   
    switch (frequency) {
      case '1':
        trigger = ScriptApp.newTrigger('autoRefreshData')
          .timeBased()
          .everyHours(1)
          .create();
        scheduleText = 'Hourly';
        break;
      case '2':
        trigger = ScriptApp.newTrigger('autoRefreshData')
          .timeBased()
          .everyDays(1)
          .atHour(6)
          .create();
        scheduleText = 'Daily at 6 AM';
        break;
      case '3':
        trigger = ScriptApp.newTrigger('autoRefreshData')
          .timeBased()
          .everyWeeks(1)
          .onWeekDay(ScriptApp.WeekDay.MONDAY)
          .atHour(6)
          .create();
        scheduleText = 'Weekly (Monday 6 AM)';
        break;
      default:
        ui.alert('Invalid option');
       
        logToSheetEnhanced({
          name: '⚙️ Trigger Setup',
          type: 'Settings',
          sheet: selectedSheet,
          message: 'Failed: Invalid frequency option',
          performanceMs: getPerformanceDuration(startTime),
          status: 'ERROR'
        });
        return;
    }
   
    const triggerId = trigger.getUniqueId();
    props.setProperty('trigger_' + triggerId, selectedSheet);
   
    ui.alert('Auto-refresh enabled',
      `Sheet: ${selectedSheet}\nSchedule: ${scheduleText}`,
      ui.ButtonSet.OK);
   
    logToSheetEnhanced({
      name: '⚙️ Trigger Setup',
      type: 'Settings',
      sheet: selectedSheet,
      message: `Auto-refresh enabled with schedule: ${scheduleText}`,
      performanceMs: getPerformanceDuration(startTime),
      status: 'SUCCESS',
      metadata: {
        triggerId: triggerId,
        frequency: scheduleText,
        nextRun: trigger.getTriggerSource()
      }
    });
   
  } catch (e) {
    logToSheetEnhanced({
      name: '⚙️ Trigger Setup',
      type: 'Settings',
      sheet: 'N/A',
      message: 'Error: ' + e.message,
      performanceMs: getPerformanceDuration(startTime),
      status: 'ERROR',
      metadata: { error: e.stack }
    });
  }
}

/**
 * ✅ NEW: Clear triggers for specific sheet
 */
function clearTriggersForSheet(sheetName) {
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  triggers.forEach(trigger => {
    const triggerId = trigger.getUniqueId();
    const mappedSheet = props.getProperty('trigger_' + triggerId);
    
    if (mappedSheet === sheetName) {
      ScriptApp.deleteTrigger(trigger);
      props.deleteProperty('trigger_' + triggerId);
    }
  });
}

/**
 * ✅ UPDATED: Clear all triggers with logging
 */
function clearAllTriggers() {
  const startTime = startPerformanceTimer();
 
  try {
    const props = PropertiesService.getUserProperties();
    const triggers = ScriptApp.getProjectTriggers();
   
    const triggerCount = triggers.length;
    const clearedSheets = [];
   
    triggers.forEach(trigger => {
      const triggerId = trigger.getUniqueId();
      const sheetName = props.getProperty('trigger_' + triggerId);
      if (sheetName) {
        clearedSheets.push(sheetName);
      }
      props.deleteProperty('trigger_' + triggerId);
      ScriptApp.deleteTrigger(trigger);
    });
   
    SpreadsheetApp.getUi().alert('All auto-refresh schedules cleared');
   
    // ✨ Enhanced logging
    logToSheetEnhanced({
      name: '🗑️ Clear All Triggers',
      type: 'Settings',
      sheet: clearedSheets.join(', ') || 'N/A',
      message: `Cleared ${triggerCount} trigger(s) for ${clearedSheets.length} sheet(s)`,
      performanceMs: getPerformanceDuration(startTime),
      status: 'SUCCESS',
      metadata: {
        triggerCount: triggerCount,
        sheets: clearedSheets
      }
    });
   
  } catch (e) {
    logToSheetEnhanced({
      name: '🗑️ Clear All Triggers',
      type: 'Settings',
      sheet: 'N/A',
      message: 'Error: ' + e.message,
      performanceMs: getPerformanceDuration(startTime),
      status: 'ERROR',
      metadata: { error: e.stack }
    });
  }
}

/**
 * ✅ NEW: View all active triggers
 */
function viewActiveTriggers() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  if (triggers.length === 0) {
    ui.alert('No active triggers', 'No auto-refresh schedules are currently active.', ui.ButtonSet.OK);
    return;
  }
  
  let message = 'Active Auto-Refresh Schedules:\n\n';
  
  triggers.forEach((trigger, index) => {
    const triggerId = trigger.getUniqueId();
    const sheetName = props.getProperty('trigger_' + triggerId) || 'Unknown';
    
    message += `${index + 1}. Sheet: ${sheetName}\n`;
    message += `   Handler: ${trigger.getHandlerFunction()}\n\n`;
  });
  
  ui.alert('Active Triggers', message, ui.ButtonSet.OK);
}

function autoRefreshData(e) {
  const startTime = startPerformanceTimer();
  let sheetName = null;
  
  try {
    const props = PropertiesService.getUserProperties();
    if (e && e.triggerUid) {
      sheetName = props.getProperty('trigger_' + e.triggerUid);
    }
    
    if (!sheetName) {
      const lastConfig = props.getProperty('last_import_config');
      if (!lastConfig) {
        logToSheetEnhanced({
          name: '🤖 Auto Refresh',
          type: 'Trigger',
          sheet: 'N/A',
          message: 'Failed: No import configuration found',
          performanceMs: getPerformanceDuration(startTime),
          status: 'WARNING'
        });
        return;
      }
      const config = JSON.parse(lastConfig);
      sheetName = config.sheetName || 'Facebook_Ads_Data';
    }
    
    const sheetConfigKey = 'last_sheet_config_' + sheetName;
    const sheetConfigJson = props.getProperty(sheetConfigKey);
    if (!sheetConfigJson) {
      logToSheetEnhanced({
        name: '🤖 Auto Refresh',
        type: 'Trigger',
        sheet: sheetName,
        message: 'Failed: No sheet configuration found',
        performanceMs: getPerformanceDuration(startTime),
        status: 'WARNING'
      });
      return;
    }
    
    const sheetConfig = JSON.parse(sheetConfigJson);
    const lastImportConfig = props.getProperty('last_import_config');
    if (!lastImportConfig) {
      logToSheetEnhanced({
        name: '🤖 Auto Refresh',
        type: 'Trigger',
        sheet: sheetName,
        message: 'Failed: No import configuration found',
        performanceMs: getPerformanceDuration(startTime),
        status: 'WARNING'
      });
      return;
    }
    
    const importConfig = JSON.parse(lastImportConfig);
    
    // Always force full import for auto refresh
    let config = {
      ...importConfig,
      sheetName: sheetName,
      level: sheetConfig.level,
      breakdowns: sheetConfig.breakdowns,
      selectedMetrics: sheetConfig.metrics,
      updateMode: 'full'  // Force full import
    };
    
    // Thêm rolling dateEnd tự động đến ngày hiện tại
    config.dateEnd = formatDate(new Date());  // Override dateEnd để rolling
    
    logToSheetEnhanced({
      name: '🤖 Auto Refresh',
      type: 'Trigger',
      sheet: sheetName,
      message: `Triggering FULL import with rolling dateEnd. Date range: ${config.dateStart} to ${config.dateEnd}.`,
      performanceMs: getPerformanceDuration(startTime),
      status: 'INFO'
    });
    
    let result;
    
    if (config.platform === 'facebook') {
      if (config.adAccountIds && config.adAccountIds.length > 0) {
        result = importMarketingDataMultipleAccounts(config);
      } else if (config.adAccountId) {
        result = fetchFacebookInsights(config);
        if (result.success) {
          result = writeFacebookDataToSheet(result.data, config.sheetName, config.selectedMetrics || [], config);
        }
      }
      
      if (result && result.success) {
        logToSheetEnhanced({
          name: '🤖 Auto Refresh',
          type: 'Trigger',
          sheet: sheetName,
          message: result.message,
          performanceMs: getPerformanceDuration(startTime),
          status: 'SUCCESS',
          metadata: {
            mode: result.mode || config.updateMode,
            inserted: result.inserted || 0,
            updated: result.updated || 0,
            skipped: result.skipped || 0,
            dateRange: `${config.dateStart} to ${config.dateEnd}`,
            accounts: config.adAccountIds ? config.adAccountIds.length : 1
          }
        });
      } else {
        logToSheetEnhanced({
          name: '🤖 Auto Refresh',
          type: 'Trigger',
          sheet: sheetName,
          message: 'Failed: ' + (result ? result.error : 'Unknown error'),
          performanceMs: getPerformanceDuration(startTime),
          status: 'ERROR',
          metadata: {
            config: config,
            error: result ? result.error : 'Unknown'
          }
        });
      }
    }
    
  } catch (e) {
    logToSheetEnhanced({
      name: '🤖 Auto Refresh',
      type: 'Trigger',
      sheet: sheetName || 'Unknown',
      message: 'Error: ' + e.message,
      performanceMs: getPerformanceDuration(startTime),
      status: 'ERROR',
      metadata: {
        error: e.stack,
        triggerUid: e ? e.triggerUid : 'N/A'
      }
    });
  }
}



// ============================================
// Main Import Function
// ============================================

/**
 * ✅ UPDATED: Main import function with enhanced logging
 */
function importMarketingDataMultipleAccounts(config) {
  const startTime = startPerformanceTimer();
  const sheetName = config.sheetName || 'Facebook_Ads_Data';
 
  try {
    const { platform, adAccountIds, updateMode } = config;
   
    if (platform !== 'facebook') {
      logToSheetEnhanced({
        name: updateMode === 'full' ? '📥 Full Import' : '🔄 Incremental Update',
        type: 'Manual Import',
        sheet: sheetName,
        message: 'Failed: Only Facebook Ads is supported',
        performanceMs: getPerformanceDuration(startTime),
        status: 'ERROR'
      });
      return { success: false, error: 'Only Facebook Ads is supported' };
    }
   
    if (!adAccountIds || adAccountIds.length === 0) {
      logToSheetEnhanced({
        name: updateMode === 'full' ? '📥 Full Import' : '🔄 Incremental Update',
        type: 'Manual Import',
        sheet: sheetName,
        message: 'Failed: No ad accounts selected',
        performanceMs: getPerformanceDuration(startTime),
        status: 'ERROR'
      });
      return { success: false, error: 'No ad accounts selected' };
    }
   
    PropertiesService.getUserProperties().setProperty('last_import_config', JSON.stringify(config));
   
    const allData = [];
    let totalCount = 0;
    const errors = [];
   
    for (let i = 0; i < adAccountIds.length; i++) {
      const accountId = adAccountIds[i];
      const accountName = config.accountNames ? config.accountNames[i] : accountId;
     
      Logger.log('Fetching data from account ' + (i + 1) + '/' + adAccountIds.length + ': ' + accountName);
     
      try {
        const singleAccountConfig = {
          ...config,
          adAccountId: accountId
        };
       
        const result = fetchFacebookInsights(singleAccountConfig);
       
        if (result.success) {
          result.data.forEach(row => row.account_name = accountName);
          allData.push(...result.data);
          totalCount += result.count;
          Logger.log('✓ Account ' + accountName + ': ' + result.count + ' rows');
        } else {
          errors.push('Account ' + accountName + ': ' + result.error);
          Logger.log('✗ Account ' + accountName + ': ' + result.error);
        }
       
        if (i < adAccountIds.length - 1) {
          Utilities.sleep(500);
        }
       
      } catch (e) {
        errors.push('Account ' + accountName + ': ' + e.message);
        Logger.log('✗ Account ' + accountName + ': ' + e.message);
      }
    }
   
    if (allData.length > 0) {
      const writeResult = writeFacebookDataToSheet(
        allData,
        sheetName,
        config.selectedMetrics || [],
        config
      );
     
      if (writeResult.success) {
        let message = writeResult.message;
        message += ' | Total accounts: ' + adAccountIds.length;
       
        if (errors.length > 0) {
          message += ' | Errors: ' + errors.length + ' account(s) failed';
          writeResult.warnings = errors;
        }
       
        writeResult.message = message;
        writeResult.accountsProcessed = adAccountIds.length;
        writeResult.accountsSucceeded = adAccountIds.length - errors.length;
        writeResult.accountsFailed = errors.length;
       
        // ✨ Enhanced success logging
        logToSheetEnhanced({
          name: updateMode === 'full' ? '📥 Full Import' : '🔄 Incremental Update',
          type: 'Manual Import',
          sheet: sheetName,
          message: message,
          performanceMs: getPerformanceDuration(startTime),
          status: errors.length > 0 ? 'WARNING' : 'SUCCESS',
          metadata: {
            mode: writeResult.mode,
            totalRows: allData.length,
            inserted: writeResult.inserted || allData.length,
            updated: writeResult.updated || 0,
            skipped: writeResult.skipped || 0,
            accountsTotal: adAccountIds.length,
            accountsSucceeded: adAccountIds.length - errors.length,
            accountsFailed: errors.length,
            dateRange: `${config.dateStart} to ${config.dateEnd}`,
            level: config.level,
            breakdowns: config.breakdowns || [],
            metrics: config.selectedMetrics.length,
            errors: errors
          }
        });
      } else {
        // ✨ Enhanced error logging
        logToSheetEnhanced({
          name: updateMode === 'full' ? '📥 Full Import' : '🔄 Incremental Update',
          type: 'Manual Import',
          sheet: sheetName,
          message: 'Failed: ' + writeResult.error,
          performanceMs: getPerformanceDuration(startTime),
          status: 'ERROR',
          metadata: {
            accountsTotal: adAccountIds.length,
            error: writeResult.error
          }
        });
      }
     
      return writeResult;
    } else {
      const errorMessage = 'No data retrieved from any account';
     
      logToSheetEnhanced({
        name: updateMode === 'full' ? '📥 Full Import' : '🔄 Incremental Update',
        type: 'Manual Import',
        sheet: sheetName,
        message: errorMessage,
        performanceMs: getPerformanceDuration(startTime),
        status: 'ERROR',
        metadata: {
          accountsTotal: adAccountIds.length,
          errors: errors
        }
      });
     
      return {
        success: false,
        error: errorMessage,
        details: errors.join('; ')
      };
    }
   
  } catch (e) {
    logToSheetEnhanced({
      name: config.updateMode === 'full' ? '📥 Full Import' : '🔄 Incremental Update',
      type: 'Manual Import',
      sheet: sheetName,
      message: 'Error: ' + e.message,
      performanceMs: getPerformanceDuration(startTime),
      status: 'ERROR',
      metadata: {
        error: e.stack,
        config: config
      }
    });
   
    return { success: false, error: e.message };
  }
}

/**
 * Main function to import data from single Facebook ad account (kept for backward compatibility)
 */
function importMarketingData(config) {
  try {
    const { platform } = config;
    
    // Save config for auto-refresh
    PropertiesService.getUserProperties().setProperty('last_import_config', JSON.stringify(config));
    
    if (platform === 'facebook') {
      const result = fetchFacebookInsights(config);
      
      if (result.success) {
        return writeFacebookDataToSheet(
          result.data, 
          config.sheetName || 'Facebook_Data', 
          config.selectedMetrics || [],
          config
        );
      }
      return result;
    } else {
      return { success: false, error: 'Only Facebook Ads is supported' };
    }
    
  } catch (e) {
    return { success: false, error: e.message };
  }
}
