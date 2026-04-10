// ===== SHOPEE ADS - UNIFIED BACKEND (V2) =====
// Updated with date chunking, metrics selection, and 6-month validation

// ===== CONFIG =====
const CONFIG = {
  SHOPEE_BASE_URL: 'https://partner.shopeemobile.com',
  PARTNER_ID: 2014257,
  PARTNER_KEY: 'shpk686d615367736e734e796251724969594763674d6c56735a6f4c6f69764f',
  SHOP_ID: 862437930,
  ACCESS_TOKEN: null, // ⚡ Dynamic - fetched from RefreshAccessToken(Link) sheet
  MAX_RETRIES: 3,
  RETRY_DELAY: 2000,
  MAX_DAYS_PER_CALL: 30,  // Shopee API limit: 1 month per call
  MAX_MONTHS_BACK: 6       // Shopee API limit: 6 months historical data
};

// ===== DYNAMIC ACCESS TOKEN =====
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
    
    // Find row with latest timestamp_call (column A)
    var latestRow = null;
    var latestTimestamp = null;
    
    for (var i = 1; i < values.length; i++) { // Skip header row
      var timestampCell = values[i][0]; // Column A
      
      if (!timestampCell) continue; // Skip empty rows
      
      var timestamp;
      if (timestampCell instanceof Date) {
        timestamp = timestampCell;
      } else if (typeof timestampCell === 'string') {
        timestamp = new Date(timestampCell);
      } else {
        continue;
      }
      
      if (isNaN(timestamp.getTime())) continue; // Invalid date
      
      if (!latestTimestamp || timestamp > latestTimestamp) {
        latestTimestamp = timestamp;
        latestRow = i;
      }
    }
    
    if (latestRow === null) {
      throw new Error('NO_VALID_DATA: No valid timestamp found in column A of sheet "' + sheetName + '". Please check data format (expected: mm/dd/yyyy hh:mm:ss).');
    }
    
    var accessToken = values[latestRow][4]; // Column E (index 4)
    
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
      throw error; // Rethrow custom errors
    }
    
    throw new Error('TOKEN_FETCH_ERROR: Failed to get access token from sheet "RefreshAccessToken(Link)". Error: ' + error.toString() + '\n\nPlease check:\n1. Sheet exists\n2. IMPORTRANGE is working\n3. Data format is correct');
  }
}

// ===== REPORT CONFIGS WITH AVAILABLE METRICS =====
const REPORT_CONFIGS = {
  'all_cpc_daily': {
    name: 'All CPC Ads - Daily Performance',
    apiPath: '/api/v2/ads/get_all_cpc_ads_daily_performance',
    description: 'Shop-level overview of all CPC campaigns (daily)',
    dateFormat: 'dd-MM-yyyy',
    requiresDateRange: true,
    supportsMultipleDays: true,
    availableMetrics: [
      { key: 'date', label: 'Date', type: 'dimension', required: true },
      { key: 'impression', label: 'Impressions', type: 'metric' },
      { key: 'clicks', label: 'Clicks', type: 'metric' },
      { key: 'ctr', label: 'CTR', type: 'metric' },
      { key: 'direct_order', label: 'Direct Orders', type: 'metric' },
      { key: 'broad_order', label: 'Broad Orders', type: 'metric' },
      { key: 'direct_conversions', label: 'Direct Conversions', type: 'metric' },
      { key: 'broad_conversions', label: 'Broad Conversions', type: 'metric' },
      { key: 'direct_item_sold', label: 'Direct Items Sold', type: 'metric' },
      { key: 'broad_item_sold', label: 'Broad Items Sold', type: 'metric' },
      { key: 'direct_gmv', label: 'Direct GMV', type: 'metric' },
      { key: 'broad_gmv', label: 'Broad GMV', type: 'metric' },
      { key: 'expense', label: 'Expense', type: 'metric' },
      { key: 'cost_per_conversion', label: 'Cost Per Conversion', type: 'metric' },
      { key: 'direct_roas', label: 'Direct ROAS', type: 'metric' },
      { key: 'broad_roas', label: 'Broad ROAS', type: 'metric' }
    ]
  },
  'all_cpc_hourly': {
    name: 'All CPC Ads - Hourly Performance',
    apiPath: '/api/v2/ads/get_all_cpc_ads_hourly_performance',
    description: 'Shop-level hourly metrics (supports multiple days)',
    dateFormat: 'DD-MM-YYYY',
    requiresDateRange: true,
    supportsMultipleDays: true,
    maxDaysPerCall: 1,  // Shopee API limit: 1 day per call for hourly data
    availableMetrics: [
      { key: 'hour', label: 'Hour', type: 'dimension', required: true },
      { key: 'date', label: 'Date', type: 'dimension', required: true },
      { key: 'impression', label: 'Impressions', type: 'metric' },
      { key: 'clicks', label: 'Clicks', type: 'metric' },
      { key: 'ctr', label: 'CTR', type: 'metric' },
      { key: 'direct_order', label: 'Direct Orders', type: 'metric' },
      { key: 'broad_order', label: 'Broad Orders', type: 'metric' },
      { key: 'direct_conversions', label: 'Direct Conversions', type: 'metric' },
      { key: 'broad_conversions', label: 'Broad Conversions', type: 'metric' },
      { key: 'direct_item_sold', label: 'Direct Items Sold', type: 'metric' },
      { key: 'broad_item_sold', label: 'Broad Items Sold', type: 'metric' },
      { key: 'direct_gmv', label: 'Direct GMV', type: 'metric' },
      { key: 'broad_gmv', label: 'Broad GMV', type: 'metric' },
      { key: 'expense', label: 'Expense', type: 'metric' },
      { key: 'cost_per_conversion', label: 'Cost Per Conversion', type: 'metric' },
      { key: 'direct_roas', label: 'Direct ROAS', type: 'metric' },
      { key: 'broad_roas', label: 'Broad ROAS', type: 'metric' }
    ]
  },
  'product_campaign_list': {
    name: 'Product Campaign ID List',
    apiPath: '/api/v2/ads/get_product_level_campaign_id_list',
    description: 'Get all campaign IDs (auto/manual)',
    supportsPagination: true,
    filters: {
      ad_type: {
        label: 'Ad Type',
        options: ['all', 'auto', 'manual'],
        default: 'all'
      }
    },
    availableMetrics: [
      { key: 'shop_id', label: 'Shop ID', type: 'dimension', required: true },
      { key: 'region', label: 'Region', type: 'dimension', required: true },
      { key: 'ad_type', label: 'Ad Type', type: 'dimension', required: true },
      { key: 'campaign_id', label: 'Campaign ID', type: 'dimension', required: true }
    ]
  },
  'product_campaign_daily': {
    name: 'Product Campaign - Daily Performance',
    apiPath: '/api/v2/ads/get_product_campaign_daily_performance',
    description: 'Campaign-level daily metrics',
    dateFormat: 'DD-MM-YYYY',
    requiresDateRange: true,
    requiresCampaignIds: true,
    autoCampaignIds: true,
    availableMetrics: [
      { key: 'shop_id', label: 'Shop ID', type: 'dimension', required: true },
      { key: 'region', label: 'Region', type: 'dimension', required: true },
      { key: 'campaign_id', label: 'Campaign ID', type: 'dimension', required: true },
      { key: 'ad_type', label: 'Ad Type', type: 'dimension', required: true },
      { key: 'campaign_placement', label: 'Campaign Placement', type: 'dimension', required: true },
      { key: 'ad_name', label: 'Ad Name', type: 'dimension', required: true },
      { key: 'date', label: 'Date', type: 'dimension', required: true },
      { key: 'impression', label: 'Impressions', type: 'metric' },
      { key: 'clicks', label: 'Clicks', type: 'metric' },
      { key: 'ctr', label: 'CTR', type: 'metric' },
      { key: 'expense', label: 'Expense', type: 'metric' },
      { key: 'broad_gmv', label: 'Broad GMV', type: 'metric' },
      { key: 'broad_order', label: 'Broad Orders', type: 'metric' },
      { key: 'broad_order_amount', label: 'Broad Order Amount', type: 'metric' },
      { key: 'broad_roi', label: 'Broad ROI', type: 'metric' },
      { key: 'broad_cir', label: 'Broad CIR', type: 'metric' },
      { key: 'cr', label: 'Conversion Rate', type: 'metric' },
      { key: 'cpc', label: 'CPC', type: 'metric' },
      { key: 'direct_order', label: 'Direct Orders', type: 'metric' },
      { key: 'direct_order_amount', label: 'Direct Order Amount', type: 'metric' },
      { key: 'direct_gmv', label: 'Direct GMV', type: 'metric' },
      { key: 'direct_roi', label: 'Direct ROI', type: 'metric' },
      { key: 'direct_cir', label: 'Direct CIR', type: 'metric' },
      { key: 'direct_cr', label: 'Direct CR', type: 'metric' },
      { key: 'cpdc', label: 'CPDC', type: 'metric' }
    ]
  },
  'product_campaign_hourly': {
    name: 'Product Campaign - Hourly Performance',
    apiPath: '/api/v2/ads/get_product_campaign_hourly_performance',
    description: 'Campaign-level hourly metrics (supports multiple days)',
    dateFormat: 'DD-MM-YYYY',
    requiresDateRange: true,
    supportsMultipleDays: true,
    maxDaysPerCall: 1,  // Shopee API limit: 1 day per call for hourly data
    requiresCampaignIds: true,
    autoCampaignIds: true,
    availableMetrics: [
      { key: 'shop_id', label: 'Shop ID', type: 'dimension', required: true },
      { key: 'region', label: 'Region', type: 'dimension', required: true },
      { key: 'campaign_id', label: 'Campaign ID', type: 'dimension', required: true },
      { key: 'ad_type', label: 'Ad Type', type: 'dimension', required: true },
      { key: 'campaign_placement', label: 'Campaign Placement', type: 'dimension', required: true },
      { key: 'ad_name', label: 'Ad Name', type: 'dimension', required: true },
      { key: 'date', label: 'Date', type: 'dimension', required: true },
      { key: 'hour', label: 'Hour', type: 'dimension', required: true },
      { key: 'impression', label: 'Impressions', type: 'metric' },
      { key: 'clicks', label: 'Clicks', type: 'metric' },
      { key: 'ctr', label: 'CTR', type: 'metric' },
      { key: 'expense', label: 'Expense', type: 'metric' },
      { key: 'broad_gmv', label: 'Broad GMV', type: 'metric' },
      { key: 'broad_order', label: 'Broad Orders', type: 'metric' },
      { key: 'broad_order_amount', label: 'Broad Order Amount', type: 'metric' },
      { key: 'broad_roi', label: 'Broad ROI', type: 'metric' },
      { key: 'broad_cir', label: 'Broad CIR', type: 'metric' },
      { key: 'cr', label: 'Conversion Rate', type: 'metric' },
      { key: 'cpc', label: 'CPC', type: 'metric' },
      { key: 'direct_order', label: 'Direct Orders', type: 'metric' },
      { key: 'direct_order_amount', label: 'Direct Order Amount', type: 'metric' },
      { key: 'direct_gmv', label: 'Direct GMV', type: 'metric' },
      { key: 'direct_roi', label: 'Direct ROI', type: 'metric' },
      { key: 'direct_cir', label: 'Direct CIR', type: 'metric' },
      { key: 'direct_cr', label: 'Direct CR', type: 'metric' },
      { key: 'cpdc', label: 'CPDC', type: 'metric' }
    ]
  },
  'product_campaign_settings': {
    name: 'Product Campaign Settings',
    apiPath: '/api/v2/ads/get_product_level_campaign_setting_info',
    description: 'Campaign configuration details',
    requiresCampaignIds: true,
    autoCampaignIds: true,
    filters: {
      info_type_list: {
        label: 'Info Types',
        default: '1,2,3,4',
        description: '1=Common, 2=Manual Bidding, 3=Auto Bidding, 4=Auto Product Ads'
      }
    },
    availableMetrics: [
      { key: 'shop_id', label: 'Shop ID', type: 'dimension', required: true },
      { key: 'region', label: 'Region', type: 'dimension', required: true },
      { key: 'campaign_id', label: 'Campaign ID', type: 'dimension', required: true },
      { key: 'ad_type', label: 'Ad Type', type: 'dimension', required: true },
      { key: 'ad_name', label: 'Ad Name', type: 'dimension', required: true },
      { key: 'campaign_status', label: 'Status', type: 'metric' },
      { key: 'bidding_method', label: 'Bidding Method', type: 'metric' },
      { key: 'campaign_placement', label: 'Placement', type: 'metric' },
      { key: 'campaign_budget', label: 'Budget', type: 'metric' },
      { key: 'campaign_start_time', label: 'Start Time', type: 'metric' },
      { key: 'campaign_end_time', label: 'End Time', type: 'metric' },
      { key: 'item_id_list', label: 'Item IDs', type: 'metric' },
      { key: 'manual_enhanced_cpc', label: 'Enhanced CPC', type: 'metric' },
      { key: 'manual_selected_keywords', label: 'Keywords', type: 'metric' },
      { key: 'manual_discovery_locations', label: 'Discovery Locations', type: 'metric' },
      { key: 'auto_roas_target', label: 'Auto ROAS Target', type: 'metric' },
      { key: 'product_name', label: 'Product Name', type: 'metric' },
      { key: 'product_status', label: 'Product Status', type: 'metric' },
      { key: 'item_id', label: 'Item ID', type: 'metric' }
    ]
  }
};

// ===== CACHE FOR CAMPAIGN IDS =====
const DATA_CACHE = {
  campaignIds: []
};

// ===== MAIN ENTRY POINT =====
function fetchShopeeDataFromSidebar(params) {
  try {
    Logger.clear();
    Logger.log('🚀 SHOPEE ADS DATA FETCH V2');
    Logger.log('Params: ' + JSON.stringify(params));
    
    const { reportType, sheetName, startDate, endDate, performanceDate, adType, infoTypeList, selectedMetrics } = params;
    
    // Validate
    if (!reportType || !sheetName) {
      throw new Error('Report type and sheet name are required');
    }
    
    const config = REPORT_CONFIGS[reportType];
    if (!config) {
      throw new Error('Invalid report type: ' + reportType);
    }
    
    // Validate metrics (except for reports with all required dimensions)
    const hasOptionalMetrics = config.availableMetrics.some(m => m.type === 'metric' && !m.required);
    if (hasOptionalMetrics && (!selectedMetrics || selectedMetrics.length === 0)) {
      throw new Error('Please select at least one metric');
    }
    
    Logger.log(`📊 Report: ${config.name}`);
    Logger.log(`📄 Sheet: ${sheetName}`);
    Logger.log(`📋 Selected metrics: ${selectedMetrics.length}`);
    
    // Validate 6-month limit
    if (startDate) {
      validateDateRange(startDate, endDate);
    }
    if (performanceDate) {
      validateSingleDate(performanceDate);
    }
    
    // Get or create sheet
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      Logger.log(`✅ Created new sheet: ${sheetName}`);
    } else {
    Logger.log(`✅ Using existing sheet: ${sheetName}`);
    // ⚠️ Clear logic moved to write functions to preserve formulas
    }
    
    // Fetch data based on report type
    const fetchStartTime = new Date();
    let allData = [];
    let stats = {};
    
    switch (reportType) {
      case 'all_cpc_daily':
        if (!startDate || !endDate) {
          throw new Error('Start date and end date are required');
        }
        allData = fetchAllCpcDailyWithChunking(startDate, endDate);
        
        // Filter out any records outside the requested date range
        const beforeFilter = allData.length;
        allData = filterDataByDateRange(allData, startDate, endDate);
        
        stats = { 
          dateRange: `${startDate} to ${endDate}`, 
          chunks: Math.ceil(getDaysDifference(startDate, endDate) / CONFIG.MAX_DAYS_PER_CALL),
          recordsBeforeFilter: beforeFilter,
          recordsAfterFilter: allData.length
        };
        break;
        
      case 'all_cpc_hourly':
        if (!startDate || !endDate) {
          throw new Error('Start date and end date are required');
        }
        allData = fetchAllCpcHourlyWithChunking(startDate, endDate);
        
        const totalHourlyDays = getDaysDifference(startDate, endDate) + 1;
        stats = { 
          dateRange: `${startDate} to ${endDate}`,
          days: totalHourlyDays,
          estimatedHours: totalHourlyDays * 24
        };
        break;
        
      case 'product_campaign_list':
        allData = fetchProductCampaignList(adType || 'all');
        stats = { adType: adType || 'all' };
        break;
        
      case 'product_campaign_daily':
        if (!startDate || !endDate) {
          throw new Error('Start date and end date are required');
        }
        let campaignIds = params.campaignIds;
        if (!campaignIds || campaignIds.length === 0) {
          Logger.log('\n✨ AUTO-FILLING CAMPAIGN IDS');
          campaignIds = getCampaignIdsForDateRange();
          if (campaignIds.length === 0) {
            throw new Error('No campaigns found. Please check if campaigns exist.');
          }
          Logger.log(`✅ Auto-filled ${campaignIds.length} campaign IDs`);
        }
        allData = fetchProductCampaignDailyWithChunking(startDate, endDate, campaignIds);
        
        // Filter out any records outside the requested date range
        const beforeCampaignFilter = allData.length;
        allData = filterDataByDateRange(allData, startDate, endDate);
        
        stats = { 
          dateRange: `${startDate} to ${endDate}`, 
          campaigns: campaignIds.length, 
          chunks: Math.ceil(getDaysDifference(startDate, endDate) / CONFIG.MAX_DAYS_PER_CALL),
          recordsBeforeFilter: beforeCampaignFilter,
          recordsAfterFilter: allData.length
        };
        break;
        
      case 'product_campaign_hourly':
        if (!startDate || !endDate) {
          throw new Error('Start date and end date are required');
        }
        let hourlyIds = params.campaignIds;
        if (!hourlyIds || hourlyIds.length === 0) {
          Logger.log('\n✨ AUTO-FILLING CAMPAIGN IDS');
          hourlyIds = getCampaignIdsForDateRange();
          if (hourlyIds.length === 0) {
            throw new Error('No campaigns found.');
          }
          Logger.log(`✅ Auto-filled ${hourlyIds.length} campaign IDs`);
        }
        allData = fetchProductCampaignHourlyWithChunking(startDate, endDate, hourlyIds);
        
        const totalCampaignHourlyDays = getDaysDifference(startDate, endDate) + 1;
        stats = { 
          dateRange: `${startDate} to ${endDate}`,
          campaigns: hourlyIds.length,
          days: totalCampaignHourlyDays
        };
        break;
        
      case 'product_campaign_settings':
        let settingsIds = params.campaignIds;
        if (!settingsIds || settingsIds.length === 0) {
          Logger.log('\n✨ AUTO-FILLING CAMPAIGN IDS');
          settingsIds = getCampaignIdsForDateRange();
          if (settingsIds.length === 0) {
            throw new Error('No campaigns found.');
          }
          Logger.log(`✅ Auto-filled ${settingsIds.length} campaign IDs`);
        }
        allData = fetchProductCampaignSettings(settingsIds, infoTypeList || '1,2,3,4');
        stats = { campaigns: settingsIds.length };
        break;
        
      default:
        throw new Error('Report type not implemented: ' + reportType);
    }
    
    const fetchTime = Math.round((new Date() - fetchStartTime) / 1000);
    Logger.log(`\n⏱️ Fetch completed in ${fetchTime}s`);
    Logger.log(`📊 Records fetched: ${allData.length}`);
    
    // Write to sheet with selected metrics
    const writeStartTime = new Date();
    const updateMode = params.updateMode || 'normal';
    
    if (updateMode === 'rolling_90') {
      // ⚡ Rolling 90-day update mode (for auto-refresh)
      handleShopeeRolling90DayUpdate(sheet, allData, config, selectedMetrics);
    } else {
  writeDataToSheetWithMetrics(sheet, allData, config, selectedMetrics);
  
  // ✅ SAVE CONFIG for auto-refresh (only on manual import)
  const props = PropertiesService.getUserProperties();
  const configKey = 'shopee_last_import_config_' + sheetName;
  
  props.setProperty(configKey, JSON.stringify({
    reportType: reportType,
    startDate: startDate,
    endDate: endDate,
    selectedMetrics: selectedMetrics,
    campaignIds: params.campaignIds || [],
    adType: params.adType || 'all',
    infoTypeList: params.infoTypeList || '1,2,3,4',
    sheetName: sheetName,  // ← THÊM: Track sheet name
    timestamp: new Date().toISOString()  // ← THÊM: Track khi config được save
  }));
  
  Logger.log(`✅ Saved config for auto-refresh: ${sheetName} at ${new Date().toISOString()}`);
}
    
    const writeTime = Math.round((new Date() - writeStartTime) / 1000);
    
    // Format sheet
    formatSheet(sheet, config);
    
    return {
      success: true,
      message: `Successfully fetched ${allData.length} records`,
      sheetName: sheetName,
      stats: {
        records: allData.length,
        fetchTime: fetchTime,
        writeTime: writeTime,
        totalTime: fetchTime + writeTime,
        ...stats
      }
    };
    
  } catch (error) {
    Logger.log(`❌ Error: ${error.toString()}`);
    Logger.log(`Stack: ${error.stack}`);
    logError(error, params);
    
    return {
      success: false,
      message: error.message || 'Unknown error occurred'
    };
  }
}

// ===== DATE VALIDATION =====
function validateDateRange(startDateStr, endDateStr) {
  const startDate = parseDateDDMMYYYY(startDateStr);
  const endDate = parseDateDDMMYYYY(endDateStr);
  const today = new Date();
  const sixMonthsAgo = new Date();
  sixMonthsAgo.setMonth(today.getMonth() - CONFIG.MAX_MONTHS_BACK);
  
  if (startDate < sixMonthsAgo) {
    throw new Error(`Start date cannot be earlier than ${CONFIG.MAX_MONTHS_BACK} months ago. Shopee API limit: ads.performance.error_date_too_old`);
  }
  
  Logger.log(`✅ Date range validated: ${startDateStr} to ${endDateStr}`);
}

function validateSingleDate(dateStr) {
  const date = parseDateDDMMYYYY(dateStr);
  const today = new Date();
  const sixMonthsAgo = new Date();
  sixMonthsAgo.setMonth(today.getMonth() - CONFIG.MAX_MONTHS_BACK);
  
  if (date < sixMonthsAgo) {
    throw new Error(`Date cannot be earlier than ${CONFIG.MAX_MONTHS_BACK} months ago. Shopee API limit: ads.performance.error_date_too_old`);
  }
  
  Logger.log(`✅ Date validated: ${dateStr}`);
}

// ===== DATE CHUNKING FOR > 1 MONTH RANGES =====
function splitDateRangeIntoChunks(startDateStr, endDateStr) {
  const chunks = [];
  let currentStart = parseDateDDMMYYYY(startDateStr);
  const finalEnd = parseDateDDMMYYYY(endDateStr);
  
  while (currentStart <= finalEnd) {
    const currentEnd = new Date(currentStart);
    currentEnd.setDate(currentEnd.getDate() + CONFIG.MAX_DAYS_PER_CALL - 1);
    
    if (currentEnd > finalEnd) {
      currentEnd.setTime(finalEnd.getTime());
    }
    
    chunks.push({
      start: formatDateDDMMYYYY(currentStart),
      end: formatDateDDMMYYYY(currentEnd)
    });
    
    currentStart.setDate(currentStart.getDate() + CONFIG.MAX_DAYS_PER_CALL);
  }
  
  return chunks;
}

// ===== SPLIT DATE RANGE INTO INDIVIDUAL DAYS =====
function splitDateRangeIntoDays(startDateStr, endDateStr) {
  const days = [];
  let currentDate = parseDateDDMMYYYY(startDateStr);
  const finalDate = parseDateDDMMYYYY(endDateStr);
  
  while (currentDate <= finalDate) {
    days.push(formatDateDDMMYYYY(currentDate));
    currentDate.setDate(currentDate.getDate() + 1);
  }
  
  return days;
}

// ===== FETCH WITH CHUNKING =====
function fetchAllCpcDailyWithChunking(startDate, endDate) {
  const totalDays = getDaysDifference(startDate, endDate) + 1;
  Logger.log(`\n📅 Fetching All CPC Daily: ${startDate} to ${endDate} (${totalDays} days)`);
  
  if (totalDays <= CONFIG.MAX_DAYS_PER_CALL) {
    Logger.log('  Single API call (within 30-day limit)');
    return fetchAllCpcDaily(startDate, endDate);
  }
  
  // Split into chunks
  const chunks = splitDateRangeIntoChunks(startDate, endDate);
  Logger.log(`  ⚠️ Range exceeds 30 days, splitting into ${chunks.length} chunks`);
  
  let allData = [];
  chunks.forEach((chunk, index) => {
    Logger.log(`  Chunk ${index + 1}/${chunks.length}: ${chunk.start} to ${chunk.end}`);
    const chunkData = fetchAllCpcDaily(chunk.start, chunk.end);
    allData = allData.concat(chunkData);
    
    if (index < chunks.length - 1) {
      Utilities.sleep(500); // Rate limiting
    }
  });
  
  Logger.log(`  ✅ Total records: ${allData.length}`);
  return allData;
}

// ===== FILTER DATA BY DATE RANGE =====
function filterDataByDateRange(data, startDateStr, endDateStr) {
  if (!data || data.length === 0) return data;
  
  Logger.log(`\n🔍 Filtering data by date range: ${startDateStr} to ${endDateStr}`);
  
  const startDate = parseDateDDMMYYYY(startDateStr);
  const endDate = parseDateDDMMYYYY(endDateStr);
  
  const filtered = data.filter(record => {
    if (!record.date) return true; // Keep records without date
    
    try {
      const recordDate = parseDateDDMMYYYY(record.date);
      return recordDate >= startDate && recordDate <= endDate;
    } catch (error) {
      Logger.log(`  ⚠️ Could not parse date: ${record.date}`);
      return false; // Remove records with invalid dates
    }
  });
  
  const removed = data.length - filtered.length;
  if (removed > 0) {
    Logger.log(`  ⚠️ Removed ${removed} records outside date range`);
  }
  Logger.log(`  ✅ Kept ${filtered.length} records within range`);
  
  return filtered;
}

function fetchProductCampaignDailyWithChunking(startDate, endDate, campaignIds) {
  const totalDays = getDaysDifference(startDate, endDate) + 1;
  Logger.log(`\n📊 Fetching Campaign Daily: ${startDate} to ${endDate} (${totalDays} days)`);
  Logger.log(`  Campaigns: ${campaignIds.length}`);
  
  if (totalDays <= CONFIG.MAX_DAYS_PER_CALL) {
    Logger.log('  Single date range (within 30-day limit)');
    return fetchProductCampaignDaily(startDate, endDate, campaignIds);
  }
  
  // Split into chunks
  const chunks = splitDateRangeIntoChunks(startDate, endDate);
  Logger.log(`  ⚠️ Range exceeds 30 days, splitting into ${chunks.length} chunks`);
  
  let allData = [];
  chunks.forEach((chunk, index) => {
    Logger.log(`  Chunk ${index + 1}/${chunks.length}: ${chunk.start} to ${chunk.end}`);
    const chunkData = fetchProductCampaignDaily(chunk.start, chunk.end, campaignIds);
    allData = allData.concat(chunkData);
    
    if (index < chunks.length - 1) {
      Utilities.sleep(500);
    }
  });
  
  Logger.log(`  ✅ Total records: ${allData.length}`);
  return allData;
}

// ===== BASIC FETCH FUNCTIONS (unchanged) =====
function fetchAllCpcDaily(startDate, endDate) {
  Logger.log(`  Calling API with: start_date=${startDate}, end_date=${endDate}`);
  
  const data = callShopeeAPI(
    '/api/v2/ads/get_all_cpc_ads_daily_performance',
    { start_date: startDate, end_date: endDate }
  );
  
  const response = data.response || [];
  
  // Log first few records to debug date format
  if (response.length > 0) {
    Logger.log(`  📊 API returned ${response.length} records`);
    Logger.log(`  🔍 RAW DATE FORMATS FROM API:`);
    
    // Log first 5 dates
    for (let i = 0; i < Math.min(5, response.length); i++) {
      Logger.log(`    Record ${i + 1}: date="${response[i].date}" (type: ${typeof response[i].date})`);
    }
    
    // Log last date to see range
    if (response.length > 5) {
      Logger.log(`    ...`);
      Logger.log(`    Record ${response.length}: date="${response[response.length - 1].date}"`);
    }
  } else {
    Logger.log(`  ⚠️ API returned 0 records`);
  }
  
  return response;
}

function fetchAllCpcHourlyWithChunking(startDate, endDate) {
  const totalDays = getDaysDifference(startDate, endDate) + 1;
  Logger.log(`\n⏰ Fetching All CPC Hourly: ${startDate} to ${endDate} (${totalDays} days)`);
  
  if (totalDays === 1) {
    Logger.log('  Single day - one API call');
    return fetchAllCpcHourly(startDate);
  }
  
  // Split into individual days
  const days = splitDateRangeIntoDays(startDate, endDate);
  Logger.log(`  📅 Splitting into ${days.length} days (1 API call per day)`);
  
  // Check timeout risk
  if (days.length > 30) {
    Logger.log(`  ⚠️ WARNING: ${days.length} days may risk timeout. Consider smaller range.`);
  }
  
  let allData = [];
  let processedDays = 0;
  
  days.forEach((day, index) => {
    Logger.log(`  Day ${index + 1}/${days.length}: ${day}`);
    
    try {
      const dayData = fetchAllCpcHourly(day);
      allData = allData.concat(dayData);
      processedDays++;
      
      // Progress logging every 5 days
      if ((index + 1) % 5 === 0) {
        Logger.log(`    ✅ Progress: ${index + 1}/${days.length} days (${allData.length} records so far)`);
      }
      
      // Rate limiting between calls
      if (index < days.length - 1) {
        Utilities.sleep(300);
      }
      
    } catch (error) {
      Logger.log(`    ❌ Error fetching day ${day}: ${error.message}`);
      // Continue with other days
    }
  });
  
  Logger.log(`  ✅ Completed: ${processedDays}/${days.length} days, ${allData.length} total records`);
  return allData;
}

function fetchAllCpcHourly(performanceDate) {
  Logger.log(`    Calling API for: ${performanceDate}`);
  
  const data = callShopeeAPI(
    '/api/v2/ads/get_all_cpc_ads_hourly_performance',
    { performance_date: performanceDate }
  );
  
  const response = data.response || [];
  Logger.log(`    API returned ${response.length} hourly records`);
  
  return response;
}

function fetchProductCampaignList(adType) {
  Logger.log(`\n📋 Fetching Campaign List (ad_type: ${adType})`);
  
  let allCampaigns = [];
  let offset = 0;
  const limit = 5000;
  let hasMore = true;
  let page = 0;
  
  while (hasMore) {
    page++;
    Logger.log(`  Page ${page}: offset=${offset}`);
    
    const data = callShopeeAPI(
      '/api/v2/ads/get_product_level_campaign_id_list',
      { ad_type: adType, offset: offset, limit: limit }
    );
    
    if (!data.response) break;
    
    const resp = data.response;
    const shopId = resp.shop_id || '';
    const region = resp.region || '';
    const campaignList = resp.campaign_list || [];
    
    campaignList.forEach(c => {
      allCampaigns.push({
        shop_id: shopId,
        region: region,
        ad_type: c.ad_type || '',
        campaign_id: c.campaign_id || ''
      });
    });
    
    hasMore = !!resp.has_next_page;
    offset += limit;
    
    if (hasMore) {
      Utilities.sleep(500);
    }
  }
  
  Logger.log(`  ✅ Fetched ${allCampaigns.length} campaigns`);
  return allCampaigns;
}

function fetchProductCampaignDaily(startDate, endDate, campaignIds) {
  Logger.log(`    Total campaigns to process: ${campaignIds.length}`);
  
  const chunks = chunkArray(campaignIds, 100);
  let allData = [];
  let totalRecords = 0;
  
  chunks.forEach((chunk, index) => {
    Logger.log(`    Campaign chunk ${index + 1}/${chunks.length}: ${chunk.length} campaigns`);
    Logger.log(`    IDs in chunk: ${chunk.slice(0, 3).join(', ')}${chunk.length > 3 ? '...' : ''}`);
    
    const campaignIdList = chunk.join(',');
    
    try {
      const data = callShopeeAPI(
        '/api/v2/ads/get_product_campaign_daily_performance',
        { 
          start_date: startDate, 
          end_date: endDate,
          campaign_id_list: campaignIdList
        }
      );

      Logger.log(`    API Response: ${JSON.stringify(data).substring(0, 200)}...`);

      if (!data.response) {
        Logger.log(`    ⚠️ No response data for chunk ${index + 1}`);
      } else {
        // Handle both array (multiple shops) and object (single shop) responses
        const responseData = Array.isArray(data.response) ? data.response : [data.response];
        Logger.log(`    Processing ${responseData.length} shop(s)`);

        responseData.forEach((shopData, shopIndex) => {
          const parsed = parseProductCampaignResponse(shopData);
          Logger.log(`      Shop ${shopIndex + 1}: Parsed ${parsed.length} records`);
          allData = allData.concat(parsed);
          totalRecords += parsed.length;
        });
      }

    } catch (error) {
      Logger.log(`    ❌ Error in chunk ${index + 1}: ${error.message}`);
      Logger.log(`    Stack: ${error.stack}`);
      // Continue with other chunks
    }
    
    if (index < chunks.length - 1) {
      Utilities.sleep(500);
    }
  });
  
  Logger.log(`    ✅ Total records collected: ${totalRecords}`);
  return allData;
}

function fetchProductCampaignHourly(performanceDate, campaignIds) {
  Logger.log(`\n⏰ Fetching Campaign Hourly: ${performanceDate}`);
  Logger.log(`  Total campaigns to process: ${campaignIds.length}`);
  
  const chunks = chunkArray(campaignIds, 100);
  let allData = [];
  let totalRecords = 0;
  
  chunks.forEach((chunk, index) => {
    Logger.log(`  Chunk ${index + 1}/${chunks.length}: ${chunk.length} campaigns`);
    Logger.log(`  IDs in chunk: ${chunk.slice(0, 3).join(', ')}${chunk.length > 3 ? '...' : ''}`);
    
    const campaignIdList = chunk.join(',');
    
    try {
      const data = callShopeeAPI(
        '/api/v2/ads/get_product_campaign_hourly_performance',
        { 
          performance_date: performanceDate,
          campaign_id_list: campaignIdList
        }
      );
      
      Logger.log(`  API Response: ${JSON.stringify(data).substring(0, 200)}...`);
      
      if (!data.response) {
        Logger.log(`  ⚠️ No response data for chunk ${index + 1}`);
      } else {
        // Handle both array (multiple shops) and object (single shop) responses
        const responseData = Array.isArray(data.response) ? data.response : [data.response];
        Logger.log(`  Processing ${responseData.length} shop(s)`);
        
        responseData.forEach((shopData, shopIndex) => {
          const parsed = parseProductCampaignResponse(shopData);
          Logger.log(`    Shop ${shopIndex + 1}: Parsed ${parsed.length} records`);
          allData = allData.concat(parsed);
          totalRecords += parsed.length;
        });
      }
      
    } catch (error) {
      Logger.log(`  ❌ Error in chunk ${index + 1}: ${error.message}`);
      Logger.log(`  Stack: ${error.stack}`);
      // Continue with other chunks
    }
    
    if (index < chunks.length - 1) {
      Utilities.sleep(500);
    }
  });
  
  Logger.log(`  ✅ Total records collected: ${totalRecords}`);
  return allData;
}

function fetchProductCampaignHourlyWithChunking(startDate, endDate, campaignIds) {
  const totalDays = getDaysDifference(startDate, endDate) + 1;
  Logger.log(`\n⏰ Fetching Campaign Hourly: ${startDate} to ${endDate} (${totalDays} days)`);
  Logger.log(`  Campaigns: ${campaignIds.length}`);
  
  if (totalDays === 1) {
    Logger.log('  Single day - direct call');
    return fetchProductCampaignHourly(startDate, campaignIds);
  }
  
  // Split into individual days
  const days = splitDateRangeIntoDays(startDate, endDate);
  Logger.log(`  📅 Splitting into ${days.length} days (1 API call per day)`);
  
  // Check timeout risk
  if (days.length > 20) {
    Logger.log(`  ⚠️ WARNING: ${days.length} days with ${campaignIds.length} campaigns may risk timeout.`);
  }
  
  let allData = [];
  let processedDays = 0;
  
  days.forEach((day, index) => {
    Logger.log(`  Day ${index + 1}/${days.length}: ${day}`);
    
    try {
      const dayData = fetchProductCampaignHourly(day, campaignIds);
      allData = allData.concat(dayData);
      processedDays++;
      
      // Progress logging
      if ((index + 1) % 3 === 0) {
        Logger.log(`    ✅ Progress: ${index + 1}/${days.length} days (${allData.length} records)`);
      }
      
      // Rate limiting
      if (index < days.length - 1) {
        Utilities.sleep(500);
      }
      
    } catch (error) {
      Logger.log(`    ❌ Error fetching day ${day}: ${error.message}`);
      // Continue with other days
    }
  });
  
  Logger.log(`  ✅ Completed: ${processedDays}/${days.length} days, ${allData.length} total records`);
  return allData;
}

function fetchProductCampaignSettings(campaignIds, infoTypeList) {
  Logger.log(`\n⚙️ Fetching Campaign Settings`);
  Logger.log(`  Campaigns: ${campaignIds.length}`);
  
  const chunks = chunkArray(campaignIds, 100);
  let allData = [];
  
  chunks.forEach((chunk, index) => {
    Logger.log(`  Chunk ${index + 1}/${chunks.length}: ${chunk.length} campaigns`);
    
    const campaignIdList = chunk.join(',');
    const data = callShopeeAPI(
      '/api/v2/ads/get_product_level_campaign_setting_info',
      { 
        info_type_list: infoTypeList,
        campaign_id_list: campaignIdList
      }
    );
    
    if (data.response) {
      const parsed = parseCampaignSettingsResponse(data.response);
      allData = allData.concat(parsed);
    }
    
    if (index < chunks.length - 1) {
      Utilities.sleep(500);
    }
  });
  
  Logger.log(`  ✅ Total records: ${allData.length}`);
  return allData;
}

// ===== AUTO-FILL CAMPAIGN IDS =====
function getCampaignIdsForDateRange() {
  Logger.log(`  Finding campaigns...`);
  
  try {
    const allCampaigns = fetchProductCampaignList('all');
    
    if (allCampaigns.length === 0) {
      Logger.log('  ⚠️ No campaigns found');
      return [];
    }
    
    const campaignIds = [...new Set(allCampaigns.map(c => c.campaign_id))].filter(id => id && id !== '0');
    
    Logger.log(`  ✅ Found ${campaignIds.length} unique campaigns`);
    DATA_CACHE.campaignIds = campaignIds;
    
    return campaignIds;
    
  } catch (error) {
    Logger.log(`  ❌ Error: ${error.toString()}`);
    return [];
  }
}

// ===== PARSER FUNCTIONS =====
function parseProductCampaignResponse(shopData) {
  const rows = [];
  const shopId = shopData.shop_id || '';
  const region = shopData.region || '';
  const campaignList = shopData.campaign_list || [];
  
  campaignList.forEach(campaign => {
    const campaignId = campaign.campaign_id || '';
    const adType = campaign.ad_type || '';
    const campaignPlacement = campaign.campaign_placement || '';
    const adName = campaign.ad_name || '';
    const metricsList = campaign.metrics_list || [];
    
    metricsList.forEach(m => {
  // Check if this is a valid record with actual data
  const hasData = m.impression > 0 || m.clicks > 0 || m.expense > 0 || 
                  m.broad_gmv > 0 || m.direct_gmv > 0 || m.broad_order > 0 || m.direct_order > 0;
  
  // Skip rows with numeric-only ad_name (like "1", "2") that have no data
  const isNumericPlaceholder = /^\d+$/.test(String(adName).trim());
  
  // Only push rows that have actual data OR have a proper campaign name
  if (hasData || !isNumericPlaceholder) {
    rows.push({
      shop_id: shopId,
      region: region,
      campaign_id: campaignId,
      ad_type: adType,
      campaign_placement: campaignPlacement,
      ad_name: adName,
      date: m.date || '',
      hour: m.hour !== undefined ? m.hour : null,
      impression: m.impression || 0,
      clicks: m.clicks || 0,
      ctr: m.ctr || 0,
      expense: m.expense || 0,
      broad_gmv: m.broad_gmv || 0,
      broad_order: m.broad_order || 0,
      broad_order_amount: m.broad_order_amount || 0,
      broad_roi: m.broad_roi || 0,
      broad_cir: m.broad_cir || 0,
      cr: m.cr || 0,
      cpc: m.cpc || 0,
      direct_order: m.direct_order || 0,
      direct_order_amount: m.direct_order_amount || 0,
      direct_gmv: m.direct_gmv || 0,
      direct_roi: m.direct_roi || 0,
      direct_cir: m.direct_cir || 0,
      direct_cr: m.direct_cr || 0,
      cpdc: m.cpdc || 0
    });
  }
});
  });
  
  return rows;
}

function parseCampaignSettingsResponse(response) {
  const rows = [];
  const shopId = response.shop_id || '';
  const region = response.region || '';
  const campaignList = response.campaign_list || [];
  
  campaignList.forEach(camp => {
    const campaignId = camp.campaign_id || '';
    const common = camp.common_info || {};
    const manual = camp.manual_bidding_info || {};
    const autoInfo = camp.auto_bidding_info || {};
    const autoProducts = camp.auto_product_ads_info || [];
    
    const duration = common.campaign_duration || {};
    const itemIdListArr = common.item_id_list || [];
    
    const selectedKeywords = manual.selected_keywords || [];
    const keywordsStr = selectedKeywords.map(kw => {
      return [
        kw.keyword || '',
        kw.status || '',
        kw.match_type || '',
        (kw.bid_price_per_click || 0)
      ].join('|');
    }).join(';');
    
    const discoveryLocations = manual.discovery_ads_locations || [];
    const discoveryStr = discoveryLocations.map(loc => {
      return [
        loc.location || '',
        loc.status || '',
        (loc.bid_price || 0)
      ].join('|');
    }).join(';');
    
    if (autoProducts.length === 0) {
      rows.push({
        shop_id: shopId,
        region: region,
        campaign_id: campaignId,
        ad_type: common.ad_type || '',
        ad_name: common.ad_name || '',
        campaign_status: common.campaign_status || '',
        bidding_method: common.bidding_method || '',
        campaign_placement: common.campaign_placement || '',
        campaign_budget: common.campaign_budget || 0,
        campaign_start_time: duration.start_time || 0,
        campaign_end_time: duration.end_time || 0,
        item_id_list: itemIdListArr.join(','),
        manual_enhanced_cpc: manual.enhanced_cpc !== undefined ? manual.enhanced_cpc : '',
        manual_selected_keywords: keywordsStr,
        manual_discovery_locations: discoveryStr,
        auto_roas_target: autoInfo.roas_target || 0,
        product_name: '',
        product_status: '',
        item_id: ''
      });
    } else {
      autoProducts.forEach(p => {
        rows.push({
          shop_id: shopId,
          region: region,
          campaign_id: campaignId,
          ad_type: common.ad_type || '',
          ad_name: common.ad_name || '',
          campaign_status: common.campaign_status || '',
          bidding_method: common.bidding_method || '',
          campaign_placement: common.campaign_placement || '',
          campaign_budget: common.campaign_budget || 0,
          campaign_start_time: duration.start_time || 0,
          campaign_end_time: duration.end_time || 0,
          item_id_list: itemIdListArr.join(','),
          manual_enhanced_cpc: manual.enhanced_cpc !== undefined ? manual.enhanced_cpc : '',
          manual_selected_keywords: keywordsStr,
          manual_discovery_locations: discoveryStr,
          auto_roas_target: autoInfo.roas_target || 0,
          product_name: p.product_name || '',
          product_status: p.status || '',
          item_id: p.item_id || ''
        });
      });
    }
  });
  
  return rows;
}

// ===== WRITE DATA WITH SELECTED METRICS =====
function writeDataToSheetWithMetrics(sheet, data, config, selectedMetrics) {
  Logger.log(`\n📝 Writing ${data.length} records with ${selectedMetrics.length} metrics`);
  
  if (data.length === 0) {
    Logger.log('  ⚠️ No data to write');
    
    // Write headers anyway
    const metricsToWrite = config.availableMetrics.filter(m => 
      m.required || selectedMetrics.includes(m.key)
    );
    const headers = metricsToWrite.map(m => m.label);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // Add notice in cell A2
    sheet.getRange(2, 1).setValue('⚠️ No data returned from API for selected criteria');
    sheet.getRange(2, 1).setFontColor('#d93025').setFontWeight('bold');
    
    return;
  }
  
  // Filter metrics to selected ones
  const metricsToWrite = config.availableMetrics.filter(m => 
    m.required || selectedMetrics.includes(m.key)
  );
  
  const headers = metricsToWrite.map(m => m.label);

  // ⚡ Smart clear: Only clear fetch columns, preserve other columns
  const numColumns = headers.length;
  const maxRow = sheet.getMaxRows();

  if (sheet.getLastRow() > 0) {
    // Clear only fetch columns (preserve columns beyond fetch range)
    sheet.getRange(1, 1, maxRow, numColumns).clearContent().clearFormat();
    Logger.log(`  🧹 Cleared columns 1-${numColumns} (fetch range only)`);
  }
  // ✅ No else: Preserve formulas in other columns even when sheet is empty

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  
  // ✅ STEP 1: Identify date columns FIRST
  const dateColumnIndices = [];
  metricsToWrite.forEach((field, idx) => {
    if (field.key === 'date' || field.label.toLowerCase().includes('date')) {
      dateColumnIndices.push(idx);
    }
  });
  
  Logger.log(`  📅 Date columns at indices: ${dateColumnIndices.join(', ')}`);
  
  // ✅ STEP 2: Prepare data rows with proper Date objects
  const rows = data.map(item => {
    return metricsToWrite.map((field, fieldIdx) => {
      const value = item[field.key];
      
      if (value === undefined || value === null) {
        return '';
      }
      
      if (field.type === 'metric') {
        const num = parseFloat(value);
        return isNaN(num) ? 0 : num;
      }
      
      // ✅ Convert date strings to Date objects
      if (dateColumnIndices.includes(fieldIdx)) {
        if (!value || value === '') return '';
        
        const cleanVal = String(value).trim();
        
        // Parse DD-MM-YYYY format from Shopee API
        if (cleanVal.includes('-')) {
          const parts = cleanVal.split('-');
          if (parts.length === 3) {
            const day = parseInt(parts[0], 10);
            const month = parseInt(parts[1], 10);
            const year = parseInt(parts[2], 10);
            
            if (day >= 1 && day <= 31 && month >= 1 && month <= 12 && year >= 2020) {
              return new Date(year, month - 1, day);  // ✅ Return Date object
            }
          }
        }
        
        return cleanVal;  // Fallback to string if parsing fails
      }
      
      return value;
    });
  });
  
  // ✅ STEP 3: Write data
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    
    // ✅ STEP 4: Format date columns AFTER writing
    if (dateColumnIndices.length > 0) {
      dateColumnIndices.forEach(colIdx => {
        const col = colIdx + 1;  // 1-indexed
        const range = sheet.getRange(2, col, rows.length, 1);
        range.setNumberFormat('dd-mm-yyyy');
      });
      Logger.log(`  📅 Formatted ${dateColumnIndices.length} date column(s)`);
    }
  }
  
  Logger.log(`  ✅ Wrote ${rows.length} rows × ${headers.length} columns`);
}

// ===== CORE API CALLER =====
function callShopeeAPI(apiPath, additionalParams) {
  // ✅ Get latest access token dynamically
  const accessToken = getLatestAccessToken();
  
  const timestamp = Math.floor(Date.now() / 1000);
  const baseString = CONFIG.PARTNER_ID + apiPath + timestamp + accessToken + CONFIG.SHOP_ID;
  const signatureBytes = Utilities.computeHmacSha256Signature(baseString, CONFIG.PARTNER_KEY);
  const sign = signatureBytes.map(function(b) {
    const v = (b < 0) ? b + 256 : b;
    return ('0' + v.toString(16)).slice(-2);
  }).join('');
  
  const params = {
    partner_id: CONFIG.PARTNER_ID,
    timestamp: timestamp,
    access_token: accessToken, // ✅ Use dynamic token
    shop_id: CONFIG.SHOP_ID,
    sign: sign,
    ...additionalParams
  };
  
  const query = Object.keys(params)
    .map(k => encodeURIComponent(k) + '=' + encodeURIComponent(params[k]))
    .join('&');
  
  const url = CONFIG.SHOPEE_BASE_URL + apiPath + '?' + query;
  
  for (let attempt = 1; attempt <= CONFIG.MAX_RETRIES; attempt++) {
    try {
      const options = {
        method: 'get',
        muteHttpExceptions: true,
        contentType: 'application/json'
      };
      
      const response = UrlFetchApp.fetch(url, options);
      const code = response.getResponseCode();
      const body = response.getContentText();
      
      if (code !== 200) {
        if (attempt < CONFIG.MAX_RETRIES) {
          Logger.log(`  🔄 Retry ${attempt}/${CONFIG.MAX_RETRIES}...`);
          Utilities.sleep(CONFIG.RETRY_DELAY * attempt);
          continue;
        }
        throw new Error('HTTP ' + code + ': ' + body);
      }
      
      const json = JSON.parse(body);
      
      if (json.error && json.error !== '-') {
        throw new Error('API error: ' + json.error + ' - ' + (json.message || ''));
      }
      
      return json;
      
    } catch (error) {
      if (attempt === CONFIG.MAX_RETRIES) {
        throw error;
      }
      Utilities.sleep(CONFIG.RETRY_DELAY * attempt);
    }
  }
}

// ===== UTILITY FUNCTIONS =====
function getDaysDifference(startDateStr, endDateStr) {
  const start = parseDateDDMMYYYY(startDateStr);
  const end = parseDateDDMMYYYY(endDateStr);
  return Math.floor((end - start) / (1000 * 60 * 60 * 24));
}

function parseDateDDMMYYYY(dateStr) {
  const parts = dateStr.split('-');
  return new Date(parts[2], parts[1] - 1, parts[0]);
}

function formatDateDDMMYYYY(date) {
  const day = String(date.getDate()).padStart(2, '0');
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const year = date.getFullYear();
  return `${day}-${month}-${year}`;
}

function chunkArray(array, size) {
  const chunks = [];
  for (let i = 0; i < array.length; i += size) {
    chunks.push(array.slice(i, i + size));
  }
  return chunks;
}

function formatSheet(sheet, config) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  if (lastRow < 1 || lastCol < 1) return;
  
  Logger.log('✨ Formatting sheet...');
  
  const headerRange = sheet.getRange(1, 1, 1, lastCol);
  headerRange
    .setBackground('#FF5722')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  
  if (lastCol <= 20) {
    for (let i = 1; i <= lastCol; i++) {
      sheet.autoResizeColumn(i);
    }
  } else {
    sheet.setColumnWidths(1, lastCol, 120);
  }
  
  sheet.setFrozenRows(1);
  
  if (lastRow > 1) {
    const existingFilter = sheet.getFilter();
    if (existingFilter) {
      existingFilter.remove();
    }
    sheet.getRange(1, 1, lastRow, lastCol).createFilter();
  }
  
  // Format date columns
  formatDateColumns(sheet, config);

  Logger.log('  ✅ Formatting complete');
}

// ===== FORMAT DATE COLUMNS =====
function formatDateColumns(sheet, config) {
  // Date formatting is now handled in writeDataToSheetWithMetrics
  // This function is kept for compatibility but does nothing
  Logger.log('📅 Date formatting already handled during write');
}

function logError(error, params) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let errorSheet = ss.getSheetByName('Error_Logs');
    
    if (!errorSheet) {
      errorSheet = ss.insertSheet('Error_Logs');
      errorSheet.getRange(1, 1, 1, 5).setValues([
        ['Timestamp', 'Report Type', 'Sheet Name', 'Error Message', 'Parameters']
      ]);
      errorSheet.getRange(1, 1, 1, 5)
        .setBackground('#d93025')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
    }
    
    const timestamp = new Date();
    const reportType = params.reportType || 'Unknown';
    const sheetName = params.sheetName || 'Unknown';
    const errorMsg = error.message || error.toString();
    const paramsStr = JSON.stringify(params);
    
    errorSheet.appendRow([timestamp, reportType, sheetName, errorMsg, paramsStr]);
    
  } catch (logError) {
    Logger.log('Failed to log error: ' + logError.toString());
  }
}

// ===== SIDEBAR & MENU =====
function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('shopee-panel')
    .setTitle('Shopee Ads Reports')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

function getReportConfigs() {
  return REPORT_CONFIGS;
}

// ===== VIEW CURRENT ACCESS TOKEN =====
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
    
    var maskedToken = accessToken.substring(0, 10) + '...' + accessToken.substring(accessToken.length - 10);
    
    ui.alert(
      '🔑 Current Shopee Ads Access Token',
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

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Shopee Ads')
    .addItem('📊 Open Report Panel', 'showSidebar')
    .addSeparator()
    .addItem('⚙️ Schedule Auto Refresh', 'setupShopeeAutoSync')
    .addItem('📋 View Active Schedules', 'viewShopeeAutoSyncSchedules')
    .addItem('🗑️ Clear All Schedules', 'clearAllShopeeAutoSync')
    .addSeparator()
    .addItem('🧪 Test Auto Refresh', 'testShopeeAutoRefreshManual')  // ✅ NEW TEST MENU
    .addItem('🔑 View Access Token', 'viewCurrentAccessToken')
    .addSeparator()
    .addItem('📄 View Error Logs', 'showErrorLogs')
    .addToUi();
}

function showErrorLogs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const errorSheet = ss.getSheetByName('Error_Logs');
  
  if (errorSheet) {
    ss.setActiveSheet(errorSheet);
    SpreadsheetApp.getUi().alert('Error logs sheet is now active');
  } else {
    SpreadsheetApp.getUi().alert('No errors logged yet');
  }
}

// ===== AUTO SYNC FEATURES =====

// Setup triggers for auto-refresh
function setupShopeeAutoSync() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const props = PropertiesService.getUserProperties();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const actualSheets = ss.getSheets().map(sheet => sheet.getName());
    
    // Get all sheets that have saved configs
    const allKeys = props.getKeys();
    const availableSheets = [];
    
    allKeys.forEach(key => {
      if (key.startsWith('shopee_last_import_config_')) {
        const sheetName = key.replace('shopee_last_import_config_', '');
        if (actualSheets.includes(sheetName)) {
          availableSheets.push(sheetName);
        }
      }
    });
    
    if (availableSheets.length === 0) {
      ui.alert('No sheets found',
        'Please import data to at least one sheet first before setting up auto-refresh.\n\n' +
        'After fetching data once, you can enable auto-refresh for that sheet.',
        ui.ButtonSet.OK);
      return;
    }
    
    // Show sheet selection
    let sheetListText = 'Available sheets:\n\n';
    availableSheets.forEach((name, index) => {
      sheetListText += `${index + 1}. ${name}\n`;
    });
    sheetListText += `\nEnter sheet number (1-${availableSheets.length}):`;
    
    const sheetResponse = ui.prompt(
      'Select Sheet for Auto Refresh',
      sheetListText,
      ui.ButtonSet.OK_CANCEL
    );
    
    if (sheetResponse.getSelectedButton() !== ui.Button.OK) return;
    
    const sheetIndex = parseInt(sheetResponse.getResponseText()) - 1;
    if (isNaN(sheetIndex) || sheetIndex < 0 || sheetIndex >= availableSheets.length) {
      ui.alert('Invalid selection');
      return;
    }
    
    const selectedSheet = availableSheets[sheetIndex];
    
    // Frequency selection
    const frequencyResponse = ui.prompt(
      'Schedule Auto Refresh for: ' + selectedSheet,
      'Enter refresh frequency:\n1 = Hourly\n2 = Daily (6 AM)\n3 = Weekly (Monday 6 AM)',
      ui.ButtonSet.OK_CANCEL
    );
    
    if (frequencyResponse.getSelectedButton() !== ui.Button.OK) return;
    
    const frequency = frequencyResponse.getResponseText();
    
    // Clear existing triggers for this sheet
    clearShopeeTriggersForSheet(selectedSheet);
    
    let trigger;
    let scheduleText = '';
    
    switch (frequency) {
      case '1':
        trigger = ScriptApp.newTrigger('shopeeAutoRefreshData')
          .timeBased()
          .everyHours(1)
          .create();
        scheduleText = 'Hourly';
        break;
      case '2':
        trigger = ScriptApp.newTrigger('shopeeAutoRefreshData')
          .timeBased()
          .everyDays(1)
          .atHour(6)
          .create();
        scheduleText = 'Daily at 6 AM';
        break;
      case '3':
        trigger = ScriptApp.newTrigger('shopeeAutoRefreshData')
          .timeBased()
          .everyWeeks(1)
          .onWeekDay(ScriptApp.WeekDay.MONDAY)
          .atHour(6)
          .create();
        scheduleText = 'Weekly (Monday 6 AM)';
        break;
      default:
        ui.alert('Invalid option');
        return;
    }
    
    const triggerId = trigger.getUniqueId();
    props.setProperty('shopee_trigger_' + triggerId, selectedSheet);
    
    ui.alert('✅ Auto-refresh enabled',
      `Sheet: ${selectedSheet}\nSchedule: ${scheduleText}\n\n` +
      `✅ Will refresh last 90 days of data automatically\n` +
      `💡 Old data (>90 days) will be preserved`,
      ui.ButtonSet.OK);
    
  } catch (e) {
    ui.alert('Error', e.message, ui.ButtonSet.OK);
    Logger.log('Setup trigger error: ' + e.toString());
  }
}

// Auto refresh function with Rolling 90-Day Window
function shopeeAutoRefreshData(e) {
  try {
    const props = PropertiesService.getUserProperties();
    
    // Get sheet name from trigger mapping
    let sheetName = null;
    if (e && e.triggerUid) {
      sheetName = props.getProperty('shopee_trigger_' + e.triggerUid);
    }
    
    if (!sheetName) {
      Logger.log('No sheet name found for trigger');
      return;
    }
    
    Logger.log(`\n🤖 SHOPEE AUTO REFRESH: ${sheetName}`);
    
    // Get last import config
    const configKey = 'shopee_last_import_config_' + sheetName;
    const savedConfigJson = props.getProperty(configKey);
    
    if (!savedConfigJson) {
      Logger.log(`No saved config found for ${sheetName}`);
      return;
    }
    
    const savedConfig = JSON.parse(savedConfigJson);
    
    // ⚡ ROLLING 90-DAY WINDOW (with 6-month validation)
    const today = new Date();
    const ninetyDaysAgo = new Date(today);
    ninetyDaysAgo.setDate(today.getDate() - 90);
    
    // ✅ Ensure not older than 6 months (Shopee API limit)
    const sixMonthsAgo = new Date(today);
    sixMonthsAgo.setMonth(today.getMonth() - CONFIG.MAX_MONTHS_BACK);
    
    const effectiveStart = ninetyDaysAgo > sixMonthsAgo ? ninetyDaysAgo : sixMonthsAgo;
    
    const newDateStart = formatDateDDMMYYYY(effectiveStart);
    const newDateEnd = formatDateDDMMYYYY(today);
    
    if (effectiveStart > ninetyDaysAgo) {
      Logger.log(`⚠️ Adjusted start date to ${newDateStart} (Shopee 6-month limit)`);
    }
    
    Logger.log(`📅 Rolling 90-day window: ${newDateStart} → ${newDateEnd}`);
    Logger.log(`   Original range was: ${savedConfig.startDate} → ${savedConfig.endDate}`);
    
    // Build refresh params
    const refreshParams = {
      reportType: savedConfig.reportType,
      startDate: newDateStart,
      endDate: newDateEnd,
      selectedMetrics: savedConfig.selectedMetrics,
      sheetName: sheetName,
      campaignIds: savedConfig.campaignIds || [],
      adType: savedConfig.adType || 'all',
      infoTypeList: savedConfig.infoTypeList || '1,2,3,4',
      updateMode: 'rolling_90'  // ⚡ Special mode
    };
    
    Logger.log('Starting auto refresh...');
    const result = fetchShopeeDataFromSidebar(refreshParams);
    
    if (result.success) {
      Logger.log(`✅ Auto refresh completed: ${result.message}`);
    } else {
      Logger.log(`❌ Auto refresh failed: ${result.message}`);
    }
    
  } catch (error) {
    Logger.log(`❌ Auto refresh error: ${error.toString()}`);
    Logger.log('Stack: ' + error.stack);
  }
}

// View active triggers
function viewShopeeAutoSyncSchedules() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  const shopeeTriggers = triggers.filter(t => 
    t.getHandlerFunction() === 'shopeeAutoRefreshData'
  );
  
  if (shopeeTriggers.length === 0) {
    ui.alert('No active schedules', 
      'No Shopee auto-refresh schedules are currently active.',
      ui.ButtonSet.OK);
    return;
  }
  
  let message = '📋 Active Shopee Auto-Refresh Schedules:\n\n';
  
  shopeeTriggers.forEach((trigger, index) => {
    const triggerId = trigger.getUniqueId();
    const sheetName = props.getProperty('shopee_trigger_' + triggerId) || 'Unknown';
    
    message += `${index + 1}. Sheet: ${sheetName}\n`;
    
    // Determine schedule type
    const triggerSource = trigger.getTriggerSource();
    if (triggerSource === ScriptApp.TriggerSource.CLOCK) {
      message += `   Schedule: Time-based trigger\n`;
    }
    
    message += `   Trigger ID: ${triggerId.substring(0, 8)}...\n\n`;
  });
  
  message += '\n✅ All schedules use Rolling 90-Day Window\n';
  message += '(Only fetches last 90 days to save API quota)';
  
  ui.alert('Active Schedules', message, ui.ButtonSet.OK);
}

// Clear all Shopee triggers
function clearAllShopeeAutoSync() {
  const ui = SpreadsheetApp.getUi();
  const result = ui.alert(
    'Clear All Schedules',
    'Are you sure you want to clear all Shopee auto-refresh schedules?',
    ui.ButtonSet.YES_NO
  );
  
  if (result !== ui.Button.YES) return;
  
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  let count = 0;
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'shopeeAutoRefreshData') {
      const triggerId = trigger.getUniqueId();
      props.deleteProperty('shopee_trigger_' + triggerId);
      ScriptApp.deleteTrigger(trigger);
      count++;
    }
  });
  
  ui.alert(`✅ Cleared ${count} Shopee auto-refresh schedule(s)`);
}

// Clear triggers for specific sheet
function clearShopeeTriggersForSheet(sheetName) {
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'shopeeAutoRefreshData') {
      const triggerId = trigger.getUniqueId();
      const mappedSheet = props.getProperty('shopee_trigger_' + triggerId);
      
      if (mappedSheet === sheetName) {
        ScriptApp.deleteTrigger(trigger);
        props.deleteProperty('shopee_trigger_' + triggerId);
      }
    }
  });
}

// ✅ Handle Rolling 90-Day update with DYNAMIC window
// Logic: Keep data older than (today - 90 days), remove & refresh last 90 days
function handleShopeeRolling90DayUpdate(sheet, newData, config, selectedMetrics) {
  Logger.log(`\n🔄 SHOPEE ROLLING 90-DAY UPDATE`);
  
  const metricsToWrite = config.availableMetrics.filter(m => 
    m.required || selectedMetrics.includes(m.key)
  );
  
  const headers = metricsToWrite.map(m => m.label);
  
// ✅ FIXED: Calculate dynamic 90-day window (not from savedConfig)
  const today = new Date();
  today.setHours(0, 0, 0, 0); // Reset to start of day for accurate comparison
  
  const windowStart = new Date(today);
  windowStart.setDate(today.getDate() - 90);
  
  const windowEnd = new Date(today);
  
  const windowStartStr = formatDateDDMMYYYY(windowStart);
  const windowEndStr = formatDateDDMMYYYY(windowEnd);
  
  Logger.log(`   ✅ Dynamic Rolling Window: ${windowStartStr} → ${windowEndStr} (last 90 days)`);
  Logger.log(`   📌 Keep data OLDER than ${windowStartStr}, remove & refresh last 90 days`);
  
  // Check if sheet is empty
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    Logger.log('   Sheet is empty, doing initial write');
    writeDataToSheetWithMetrics(sheet, newData, config, selectedMetrics);
    Logger.log(`   ✅ Initial write: ${newData.length} rows`);
    return;
  }
  
  // ✅ FIXED: Only read data columns (headers.length), NOT formula columns
  const numDataColumns = headers.length;
  const existingData = sheet.getRange(2, 1, lastRow - 1, numDataColumns).getValues();
  
  Logger.log(`   📊 Reading existing data: ${lastRow - 1} rows × ${numDataColumns} columns (preserving formula columns beyond col ${numDataColumns})`);
  
  // Find date column
  const dateColumnIndex = headers.findIndex(h => 
    h.toLowerCase().includes('date')
  );
  
  if (dateColumnIndex === -1) {
    Logger.log('   ⚠️ No date column found, falling back to full replace');
    writeDataToSheetWithMetrics(sheet, newData, config, selectedMetrics);
    return;
  }
  
  // Filter data: KEEP old data (outside 90-day window)
  const dataToKeep = [];
  
  existingData.forEach((rowArray, index) => {
    const dateValue = rowArray[dateColumnIndex];
    let rowDate;
    
    try {
      if (dateValue instanceof Date) {
        rowDate = dateValue;
      } else if (typeof dateValue === 'string') {
        // Parse DD-MM-YYYY format
        rowDate = parseDateDDMMYYYY(dateValue);
      } else {
        Logger.log(`   ⚠️ Invalid date at row ${index + 2}: ${dateValue}`);
        return;
      }
      
      // Keep if OLDER than 90-day window
      if (rowDate < windowStart) {
        dataToKeep.push(rowArray);
      }
    } catch (e) {
      Logger.log(`   ⚠️ Error parsing date at row ${index + 2}: ${e.toString()}`);
    }
  });
  
  Logger.log(`   📊 Data analysis:`);
  Logger.log(`      Total existing: ${existingData.length} rows`);
  Logger.log(`      ✅ KEEP (older than ${windowStartStr}): ${dataToKeep.length} rows`);
  Logger.log(`      🗑️ REMOVE (within last 90 days): ${existingData.length - dataToKeep.length} rows`);
  Logger.log(`      ⬇️ NEW (refreshing last 90 days): ${newData.length} rows`);

  // ✅ EXTRA SAFETY: Ensure dataToKeep matches headers.length
  if (dataToKeep.length > 0 && dataToKeep[0].length !== headers.length) {
    Logger.log(`   ⚠️ Data mismatch detected: dataToKeep has ${dataToKeep[0].length} columns, but headers has ${headers.length} columns`);
    Logger.log(`   🔧 Trimming dataToKeep to match headers.length...`);
    
    dataToKeep = dataToKeep.map(row => row.slice(0, headers.length));
    
    Logger.log(`   ✅ Trimmed dataToKeep to ${headers.length} columns`);
  }
  
// ✅ FIXED: Convert new data to rows with Date objects
  // NOTE: dateColumnIndex is already declared above (line ~1530)
  
  const newRows = newData.map(item => {
    return metricsToWrite.map((field, fieldIdx) => {
      const value = item[field.key];
      
      if (value === undefined || value === null) {
        return '';
      }
      
      if (field.type === 'metric') {
        const num = parseFloat(value);
        return isNaN(num) ? 0 : num;
      }
      
      // ✅ Convert date strings to Date objects (reuse existing dateColumnIndex)
      if (fieldIdx === dateColumnIndex && value) {
        const cleanVal = String(value).trim();
        
        // Parse DD-MM-YYYY format
        if (cleanVal.includes('-')) {
          const parts = cleanVal.split('-');
          if (parts.length === 3) {
            const day = parseInt(parts[0], 10);
            const month = parseInt(parts[1], 10);
            const year = parseInt(parts[2], 10);
            
            if (day >= 1 && day <= 31 && month >= 1 && month <= 12 && year >= 2020) {
              return new Date(year, month - 1, day);  // ✅ Return Date object
            }
          }
        }
        
        return cleanVal;  // Fallback
      }
      
      return value;
    });
  });
  
  // ⚡ Smart clear: Only clear fetch columns, preserve other columns
  const numColumns = headers.length;
  const maxRow = sheet.getMaxRows();
  
  if (sheet.getLastRow() > 0) {
    sheet.getRange(1, 1, maxRow, numColumns).clearContent().clearFormat();
    Logger.log(`   🧹 Cleared columns 1-${numColumns} (fetch range only)`);
  }
  // ✅ No else: Preserve formulas in other columns even when sheet is empty
  
  // Write headers
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  
  // Write OLD data (outside 90-day window)
  if (dataToKeep.length > 0) {
    sheet.getRange(2, 1, dataToKeep.length, headers.length).setValues(dataToKeep);
    Logger.log(`   ✅ Wrote ${dataToKeep.length} preserved rows`);
  }
  
// Write NEW data (90-day window)
  if (newRows.length > 0) {
    const startRow = 2 + dataToKeep.length;
    sheet.getRange(startRow, 1, newRows.length, headers.length).setValues(newRows);
    
    // ✅ Format date column AFTER writing (reuse existing dateColumnIndex)
    if (dateColumnIndex !== -1) {
      const col = dateColumnIndex + 1;  // 1-indexed
      const totalRows = dataToKeep.length + newRows.length;
      sheet.getRange(2, col, totalRows, 1).setNumberFormat('dd-mm-yyyy');
      Logger.log(`   📅 Formatted date column ${col}`);
    }
    
    Logger.log(`   ✅ Wrote ${newRows.length} refreshed rows`);
  }
  
  Logger.log(`   📊 Final sheet: ${dataToKeep.length + newRows.length} total rows`);
  Logger.log(`   ✅ Rolling 90-day update complete!`);
}

// Chạy function này để test
function testShopeeAutoRefresh() {
  shopeeAutoRefreshData();
  Logger.log('✅ Test thành công!');
}

/**
 * ✅ Function đặc biệt để trigger re-authorization với tất cả scopes
 * Chạy function này SAU KHI xóa authorization cũ
 */
function forceReauthorization() {
  try {
    // Force sử dụng tất cả scopes trong manifest
    
    // 1. Spreadsheets scope
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    Logger.log('✅ Spreadsheet access: OK');
    
    // 2. Script.scriptapp scope (BẮT BUỘC cho triggers)
    var triggers = ScriptApp.getProjectTriggers();
    Logger.log('✅ Script triggers access: OK (' + triggers.length + ' triggers)');
    
    // 3. External request scope
    var testUrl = 'https://www.google.com';
    var response = UrlFetchApp.fetch(testUrl);
    Logger.log('✅ External request access: OK');
    
    // 4. User email scope (optional nhưng tốt nên có)
    var userEmail = Session.getEffectiveUser().getEmail();
    Logger.log('✅ User email: ' + userEmail);
    
    Logger.log('\n🎉 RE-AUTHORIZATION SUCCESSFUL!');
    Logger.log('All scopes are now properly authorized.');
    Logger.log('You can now run Schedule Auto Refresh.');
    
    return {
      success: true,
      message: 'Re-authorization completed successfully'
    };
    
  } catch (error) {
    Logger.log('\n❌ RE-AUTHORIZATION FAILED!');
    Logger.log('Error: ' + error.message);
    Logger.log('Stack: ' + error.stack);
    
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * ✅ Test function - Run this manually to test auto refresh
 * Simulates what the trigger does
 */
function testShopeeAutoRefreshManual() {
  try {
    Logger.clear();
    Logger.log('🧪 MANUAL TEST: Shopee Auto Refresh\n');
    
    // Get all saved configs
    const props = PropertiesService.getUserProperties();
    const allKeys = props.getKeys();
    
    // Find sheets with saved configs
    const configSheets = [];
    allKeys.forEach(key => {
      if (key.startsWith('shopee_last_import_config_')) {
        const sheetName = key.replace('shopee_last_import_config_', '');
        configSheets.push(sheetName);
      }
    });
    
    if (configSheets.length === 0) {
      Logger.log('❌ No sheets found with saved configs');
      Logger.log('Please import data to at least one sheet first');
      return;
    }
    
    Logger.log(`📋 Found ${configSheets.length} sheet(s) with saved configs:`);
    configSheets.forEach((name, i) => {
      Logger.log(`   ${i + 1}. ${name}`);
    });
    
    // Test first sheet (or change index to test different sheet)
    const testSheet = configSheets[0];
    Logger.log(`\n🎯 Testing auto refresh for: ${testSheet}\n`);
    
    // Simulate trigger event
    const fakeEvent = {
      triggerUid: 'manual_test'
    };
    
    // Store sheet name temporarily for test
    props.setProperty('shopee_trigger_manual_test', testSheet);
    
    // Run auto refresh
    shopeeAutoRefreshData(fakeEvent);
    
    // Cleanup
    props.deleteProperty('shopee_trigger_manual_test');
    
    Logger.log('\n✅ TEST COMPLETED - Check logs above for results');
    
  } catch (error) {
    Logger.log('\n❌ TEST FAILED');
    Logger.log('Error: ' + error.message);
    Logger.log('Stack: ' + error.stack);
  }
}
