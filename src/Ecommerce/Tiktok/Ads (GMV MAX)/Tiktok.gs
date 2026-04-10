// ===== CẤU HÌNH =====
const CONFIG = {
  API_URL: 'https://business-api.tiktok.com/open_api/v1.3/gmv_max/report/get/',
  ADVERTISER_ID: '7530124033887846416',
  STORE_ID: '7494727475325798834',
  ACCESS_TOKEN: '261214723f50d6e26e550fd2e0c2e53d8ae0ed71',
  PAGE_SIZE: 1000,
  BATCH_WRITE_SIZE: 5000,
  MAX_SYNC_CHUNKS: 10
};

// ✅ TIMEOUT PROTECTION
const MAX_EXECUTION_TIME = 5 * 60 * 1000; // 5 minutes (leave 1 min buffer)
const CHECKPOINT_INTERVAL = 50; // Save progress every 50 API calls

// ===== ĐỊNH NGHĨA CẤU TRÚC REPORT TYPES =====
const REPORT_CONFIGS = {
  'all_campaigns': {
    name: 'For all GMV Max Campaigns',
    dimensions: [
      { value: '["advertiser_id"]', label: 'Advertiser ID only' },
      { value: '["advertiser_id","stat_time_day"]', label: 'Advertiser ID + Day' },
      { value: '["advertiser_id","stat_time_hour"]', label: 'Advertiser ID + Hour' }
    ],
    filters: {
      gmv_max_promotion_types: {
        required: false,
        options: ['PRODUCT', 'LIVE'],
        description: 'Type of GMV Max Campaign'
      }
    },
    metrics: [
      { value: 'cost', description: 'Total amount spent on ads' },
      { value: 'orders', description: 'Number of SKU orders' },
      { value: 'cost_per_order', description: 'Average cost per order' },
      { value: 'gross_revenue', description: 'Total gross revenue' },
      { value: 'roi', description: 'Return on investment' },
      { value: 'net_cost', description: 'Cost excluding credits/coupons' }
    ]
  },
  'product_campaign': {
    name: 'Product Campaign-level',
    requiresFilter: false,
    dimensions: [
      { value: '["campaign_id"]', label: 'Campaign ID only' },
      { value: '["campaign_id","stat_time_day"]', label: 'Campaign ID + Day' },
      { value: '["campaign_id","stat_time_hour"]', label: 'Campaign ID + Hour' }
    ],
    filters: {
      gmv_max_promotion_types: {
        required: true,
        fixed: ['PRODUCT'],
        description: 'Must be PRODUCT for this report'
      },
      campaign_ids: {
        required: false,
        maxSize: 100,
        description: 'Specific campaign IDs (optional)'
      },
      campaign_name: {
        required: false,
        description: 'Filter by campaign name'
      },
      campaign_statuses: {
        required: false,
        options: ['STATUS_DELIVERY_OK', 'STATUS_DISABLE', 'STATUS_DELETE'],
        description: 'Campaign status filter'
      }
    },
    metrics: [
      { value: 'campaign_id', description: 'Campaign ID' },
      { value: 'operation_status', description: 'On/off status (ENABLE/DISABLE)' },
      { value: 'campaign_name', description: 'Campaign name' },
      { value: 'schedule_type', description: 'Schedule type' },
      { value: 'schedule_start_time', description: 'Start time (UTC+0)' },
      { value: 'schedule_end_time', description: 'End time (UTC+0)' },
      { value: 'target_roi_budget', description: 'Target ROI budget' },
      { value: 'bid_type', description: 'Optimization mode' },
      { value: 'max_delivery_budget', description: 'Max delivery budget' },
      { value: 'roas_bid', description: 'Target ROI' },
      { value: 'cost', description: 'Total cost' },
      { value: 'net_cost', description: 'Net cost' },
      { value: 'orders', description: 'Orders (SKU)' },
      { value: 'cost_per_order', description: 'Cost per order' },
      { value: 'gross_revenue', description: 'Gross revenue' },
      { value: 'roi', description: 'ROI' }
    ]
  },
  'product_product': {
    name: 'Product-level (Product GMV Max)',
    requiresFilter: 'campaign_ids',
    autoCampaignIds: true, // TỰ ĐỘNG LẤY CAMPAIGN IDS
    dimensions: [
      { value: '["item_group_id"]', label: 'Product SPU only' },
      { value: '["item_group_id","stat_time_day"]', label: 'Product SPU + Day' },
      { value: '["item_group_id","stat_time_hour"]', label: 'Product SPU + Hour' },
      { value: '["campaign_id","item_group_id"]', label: 'Campaign + Product' },
      { value: '["campaign_id","item_group_id","stat_time_day"]', label: 'Campaign + Product + Day' },
      { value: '["campaign_id","item_group_id","stat_time_hour"]', label: 'Campaign + Product + Hour' }
    ],
    filters: {
      campaign_ids: {
        required: true,
        maxSize: 100,
        auto: true, // ĐÁNH DẤU LÀ TỰ ĐỘNG
        description: 'Campaign IDs (auto-filled from Campaign-level)'
      }
    },
    metrics: [
      { value: 'product_name', description: 'Product name' },
      { value: 'item_group_id', description: 'Product SPU ID' },
      { value: 'product_image_url', description: 'Product image URL' },
      { value: 'product_status', description: 'Product status (available/unavailable)' },
      { value: 'bid_type', description: 'Optimization mode' },
      { value: 'cost', description: 'Total cost for this product' },
      { value: 'orders', description: 'Orders (SKU)' },
      { value: 'cost_per_order', description: 'Cost per order' },
      { value: 'gross_revenue', description: 'Gross revenue' },
      { value: 'roi', description: 'Product ROI' }
    ]
  },
  'product_creative': {
    name: 'Creative-level (Product GMV Max)',
    requiresFilter: ['campaign_ids', 'item_group_ids'],
    autoCampaignIds: true,
    autoItemGroupIds: true,
    dimensions: [
      { value: '["campaign_id","item_group_id","item_id"]', label: 'Campaign + Product + Creative' },
      { value: '["campaign_id","item_group_id","item_id","stat_time_day_virtual"]', label: 'Campaign + Product + Creative + Day (Virtual ⚡)' },
      { value: '["item_id"]', label: 'Creative (item_id) only' },
      // ✅ NEW: Added new dimension with Virtual Daily
      { value: '["item_id","stat_time_day_virtual"]', label: 'Creative (item_id) only + Day (Virtual ⚡)' }
    ],
    filters: {
      campaign_ids: {
        required: true,
        maxSize: 100,
        auto: true,
        description: 'Campaign IDs (auto-filled)'
      },
      item_group_ids: {
        required: true,
        maxSize: 100,
        auto: true,
        description: 'Product SPU IDs (auto-filled)'
      },
      creative_delivery_statuses: {
        required: false,
        options: ['IN_QUEUE', 'LEARNING', 'DELIVERING', 'NOT_DELIVERYING', 'AUTHORIZATION_NEEDED', 'EXCLUDED', 'UNAVAILABLE', 'REJECTED', 'NOT_ACTIVE'],
        description: 'Creative delivery status'
      },
      creative_types: {
        required: false,
        options: ['ADS_AND_ORGANIC', 'ORGANIC', 'REMOVED'],
        description: 'Creative types (to-be-deprecated)'
      },
      search_word: {
        required: false,
        description: 'Search keyword'
      }
    },
    metrics: [
      { value: 'title', description: 'Creative name' },
      { value: 'item_id', description: 'TikTok post ID' },
      { value: 'tt_account_name', description: 'TikTok account name' },
      { value: 'tt_account_profile_image_url', description: 'TikTok account profile image URL' },
      { value: 'tt_account_authorization_type', description: 'Authorization type' },
      { value: 'shop_content_type', description: 'Shop content type' },
      { value: 'creative_delivery_status', description: 'Status' },
      { value: 'cost', description: 'Total cost' },
      { value: 'orders', description: 'Orders (SKU)' },
      { value: 'cost_per_order', description: 'Cost per order' },
      { value: 'gross_revenue', description: 'Gross revenue' },
      { value: 'roi', description: 'ROI' },
      { value: 'product_impressions', description: 'Product ad impressions' },
      { value: 'product_clicks', description: 'Product ad clicks' },
      { value: 'product_click_rate', description: 'Product click rate' },
      { value: 'ad_click_rate', description: 'Ad click rate' },
      { value: 'ad_conversion_rate', description: 'Ad conversion rate' },
      { value: 'ad_video_view_rate_2s', description: '2-second view rate' },
      { value: 'ad_video_view_rate_6s', description: '6-second view rate' },
      { value: 'ad_video_view_rate_p25', description: '25% view rate' },
      { value: 'ad_video_view_rate_p50', description: '50% view rate' },
      { value: 'ad_video_view_rate_p75', description: '75% view rate' },
      { value: 'ad_video_view_rate_p100', description: '100% view rate' },
      { value: 'currency', description: 'Currency code' }
    ]
  },
  'live_campaign': {
    name: 'LIVE Campaign-level',
    dimensions: [
      { value: '["campaign_id"]', label: 'Campaign ID only' },
      { value: '["campaign_id","stat_time_day"]', label: 'Campaign ID + Day' },
      { value: '["campaign_id","stat_time_hour"]', label: 'Campaign ID + Hour' }
    ],
    filters: {
      gmv_max_promotion_types: {
        required: true,
        fixed: ['LIVE'],
        description: 'Must be LIVE for this report'
      },
      campaign_ids: {
        required: false,
        maxSize: 100,
        description: 'Specific campaign IDs (optional)'
      },
      campaign_name: {
        required: false,
        description: 'Filter by campaign name'
      },
      campaign_statuses: {
        required: false,
        options: ['STATUS_DELIVERY_OK', 'STATUS_DISABLE', 'STATUS_DELETE'],
        description: 'Campaign status filter'
      }
    },
    metrics: [
      { value: 'campaign_id', description: 'Campaign ID' },
      { value: 'operation_status', description: 'On/off status' },
      { value: 'campaign_name', description: 'Campaign name' },
      { value: 'tt_account_name', description: 'TikTok account name' },
      { value: 'tt_account_profile_image_url', description: 'Profile image URL' },
      { value: 'identity_id', description: 'Identity ID (TikTok account ID)' },
      { value: 'bid_type', description: 'Optimization mode' },
      { value: 'schedule_type', description: 'Schedule type' },
      { value: 'schedule_start_time', description: 'Start time (UTC+0)' },
      { value: 'schedule_end_time', description: 'End time (UTC+0)' },
      { value: 'target_roi_budget', description: 'Target ROI budget' },
      { value: 'max_delivery_budget', description: 'Max delivery budget' },
      { value: 'roas_bid', description: 'Target ROI' },
      { value: 'cost', description: 'Total cost' },
      { value: 'net_cost', description: 'Net cost' },
      { value: 'cost_per_order', description: 'Cost per order (Current shop)' },
      { value: 'orders', description: 'Orders (Current shop)' },
      { value: 'gross_revenue', description: 'Gross revenue (Current shop)' },
      { value: 'roi', description: 'ROI (Current shop)' },
      { value: 'all_shops_cost_per_order', description: 'Cost per order (All shops)' },
      { value: 'all_shops_orders', description: 'Orders (All shops)' },
      { value: 'all_shops_gross_revenue', description: 'Gross revenue (All shops)' },
      { value: 'all_shops_roi', description: 'ROI (All shops)' },
      { value: 'live_views', description: 'LIVE views' },
      { value: 'cost_per_live_view', description: 'Cost per LIVE view' },
      { value: '10_second_live_views', description: '10-second LIVE views' },
      { value: 'cost_per_10_second_live_view', description: 'Cost per 10-second view' },
      { value: 'live_follows', description: 'LIVE follows' }
    ]
  },
  'live_livestream': {
    name: 'Livestream-level (LIVE GMV Max)',
    requiresFilter: 'campaign_ids',
    autoCampaignIds: true,
    dimensions: [
      { value: '["room_id"]', label: 'Room ID only' },
      { value: '["room_id","stat_time_day"]', label: 'Room ID + Day' },
      { value: '["room_id","stat_time_hour"]', label: 'Room ID + Hour' },
      { value: '["campaign_id","room_id"]', label: 'Campaign + Room' },
      { value: '["campaign_id","room_id","stat_time_day"]', label: 'Campaign + Room + Day' },
      { value: '["campaign_id","room_id","stat_time_hour"]', label: 'Campaign + Room + Hour' }
    ],
    filters: {
      campaign_ids: {
        required: true,
        maxSize: 100,
        auto: true,
        description: 'Campaign IDs (auto-filled from LIVE Campaign-level)'
      }
    },
    metrics: [
      { value: 'live_name', description: 'LIVE name' },
      { value: 'live_status', description: 'Livestream status (ONGOING/END)' },
      { value: 'live_launched_time', description: 'Livestream launched time' },
      { value: 'live_duration', description: 'Livestream duration' },
      { value: 'cost', description: 'Total cost' },
      { value: 'net_cost', description: 'Net cost' },
      { value: 'cost_per_order', description: 'Cost per order (Current shop)' },
      { value: 'orders', description: 'Orders (Current shop)' },
      { value: 'gross_revenue', description: 'Gross revenue (Current shop)' },
      { value: 'roi', description: 'ROI (Current shop)' },
      { value: 'all_shops_cost_per_order', description: 'Cost per order (All shops)' },
      { value: 'all_shops_orders', description: 'Orders (All shops)' },
      { value: 'all_shops_gross_revenue', description: 'Gross revenue (All shops)' },
      { value: 'all_shops_roi', description: 'ROI (All shops)' },
      { value: 'live_views', description: 'LIVE views' },
      { value: 'cost_per_live_view', description: 'Cost per LIVE view' },
      { value: '10_second_live_views', description: '10-second LIVE views' },
      { value: 'cost_per_10_second_live_view', description: 'Cost per 10-second view' },
      { value: 'live_follows', description: 'LIVE follows' }
    ]
  }
};

// ===== CACHE ĐỂ LƯU CAMPAIGN IDS, ITEM GROUP IDS, ROOM IDS =====
const DATA_CACHE = {
  campaignIds: [],
  itemGroupIds: [],
  roomIds: []
};

// ===== HÀM MỞ SIDEBAR =====
function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('tiktok-panel')
    .setTitle('TikTok GMV Max Reports')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

// ===== HÀM LẤY REPORT CONFIGS CHO SIDEBAR =====
function getReportConfigs() {
  return REPORT_CONFIGS;
}

// ===== HÀM CHÍNH - GỌI TỪ SIDEBAR =====
function fetchTikTokDataFromSidebar(params) {
  try {
    Logger.clear();
    Logger.log('Received params: ' + JSON.stringify(params));
    // ✅ TIMEOUT PROTECTION: Track execution start time
    const executionStartTime = Date.now();
    const { reportType, startDate, endDate, dimension, filters, metrics, sheetName } = params;
    const updateMode = params.updateMode || 'normal';
    let adjustedDimension = dimension; // Use mutable variable for dimension adjustments
    
    // ✅ VALIDATE SHEET NAME
    if (!sheetName || sheetName.trim() === '') {
      throw new Error('Sheet name is required');
    }
    
    const config = REPORT_CONFIGS[reportType];
    
    if (!config) {
      throw new Error('Invalid report type: ' + reportType);
    }
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // ✅ USE CUSTOM SHEET NAME
    let sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      Logger.log(`✅ Created new sheet: ${sheetName}`);
    } else {
      Logger.log(`✅ Using existing sheet: ${sheetName}`);
      // ⚠️ Clear logic moved to write functions to preserve formulas
    }
    
    // Tính số ngày và chunks
    const totalDays = getDaysDifference(startDate, endDate);
    const dateChunks = splitDateRange(startDate, endDate, dimension);
    
    Logger.log(`Date range: ${startDate} to ${endDate} (${totalDays + 1} days)`);
    Logger.log(`Will make ${dateChunks.length} API calls`);
    
    // SMART CHUNKING STRATEGY
    const isLargeRequest = dateChunks.length > CONFIG.MAX_SYNC_CHUNKS;
    
    if (isLargeRequest) {
      Logger.log(`Large request detected (${dateChunks.length} chunks)`);
      Logger.log(`Strategy: Using optimized batch processing with intelligent chunking`);
      Logger.log(`This may take longer but will complete successfully`);
    }
    
    // AUTO-FILL CAMPAIGN_IDS NẾU CẦN
    let finalFilters = { ...filters };
    
    if (config.autoCampaignIds && (!finalFilters.campaign_ids || finalFilters.campaign_ids.length === 0)) {
      Logger.log('\nAUTO-FILLING CAMPAIGN IDS');
      
      const campaignIds = getCampaignIds(startDate, endDate, reportType);
      
      if (campaignIds.length > 0) {
        finalFilters.campaign_ids = campaignIds;
        DATA_CACHE.campaignIds = campaignIds;
        Logger.log(`Auto-filled ${campaignIds.length} campaign IDs`);
        Logger.log(`Campaign IDs: ${campaignIds.slice(0, 5).join(', ')}${campaignIds.length > 5 ? '...' : ''}`);
      } else {
        const errorMsg = `No campaign IDs found in date range ${startDate} to ${endDate}.\n\n` +
          `Possible reasons:\n` +
          `1. No ${reportType.includes('live') ? 'LIVE' : 'Product'} campaigns exist in this date range\n` +
          `2. Campaigns exist but had no activity (zero cost/impressions)\n` +
          `3. API access token lacks permission\n\n` +
          `Try:\n` +
          `• Run "${reportType.includes('live') ? 'LIVE' : 'Product'} Campaign-level" report first to verify campaigns exist\n` +
          `• Check View → Logs for detailed debugging info\n` +
          `• Expand the date range to include more data`;
        
        throw new Error(errorMsg);
      }
    }
    
    // AUTO-FILL ITEM_GROUP_IDS NẾU CẦN
    if (config.autoItemGroupIds && (!finalFilters.item_group_ids || finalFilters.item_group_ids.length === 0)) {
      Logger.log('\nAUTO-FILLING ITEM GROUP IDS');
      
      const itemGroupIds = getItemGroupIds(startDate, endDate, finalFilters.campaign_ids);
      
      if (itemGroupIds.length > 0) {
        finalFilters.item_group_ids = itemGroupIds;
        DATA_CACHE.itemGroupIds = itemGroupIds;
        Logger.log(`Auto-filled ${itemGroupIds.length} item group IDs`);
        Logger.log(`Item Group IDs: ${itemGroupIds.slice(0, 5).join(', ')}${itemGroupIds.length > 5 ? '...' : ''}`);
      } else {
        throw new Error('No product IDs found. Please run Product-level report first.');
      }
    }
    
    // AUTO-FILL ROOM_IDS NẾU CẦN
    if (config.autoRoomIds && (!finalFilters.room_ids || finalFilters.room_ids.length === 0)) {
      Logger.log('\nAUTO-FILLING ROOM IDS');
      
      const roomIds = getRoomIds(startDate, endDate, finalFilters.campaign_ids);
      
      if (roomIds.length > 0) {
        finalFilters.room_ids = roomIds;
        DATA_CACHE.roomIds = roomIds;
        Logger.log(`Auto-filled ${roomIds.length} room IDs`);
        Logger.log(`Room IDs: ${roomIds.slice(0, 5).join(', ')}${roomIds.length > 5 ? '...' : ''}`);
      } else {
        throw new Error('No room IDs found. Please run Livestream-level report first.');
      }
    }
    
    // Lấy dữ liệu từ tất cả các chunks
    Logger.log(`\nStarting data fetch...`);
    Logger.log(`Estimated time: ${Math.ceil(dateChunks.length * 2 / 60)} - ${Math.ceil(dateChunks.length * 5 / 60)} minutes`);
    
    const fetchStartTime = new Date();
    let allData = [];

    // NEW: Detect virtual daily dimension for creative-level
    // This handles the case where TikTok API does not support stat_time_day for product_creative
    // We use a "virtual" dimension flag to trigger per-day fetching without including stat_time_day in API calls
    const isCreativeWithVirtualDaily = reportType === 'product_creative' && 
      dimension === '["campaign_id","item_group_id","item_id","stat_time_day_virtual"]';

    // ✅ FIXED: Detect virtual daily for item_id only with NESTED LOOP
    const isItemIdWithVirtualDaily = reportType === 'product_creative' &&
      dimension === '["item_id","stat_time_day_virtual"]';
    if (isItemIdWithVirtualDaily) {
      Logger.log('\n📄 VIRTUAL DAILY MODE for Creative (item_id) only');
      Logger.log(`   Will fetch each day separately from ${startDate} to ${endDate}`);
      Logger.log(`   Using NESTED LOOP: ${finalFilters.campaign_ids.length} campaigns × ${finalFilters.item_group_ids.length} products per day`);
      
      const dailyDates = generateDateArray(startDate, endDate);

      // ✅ RESUME FROM SAVED PROGRESS (if exists)
      const resumeFrom = params.resumeFrom || { dayIndex: 0, campIndex: 0, itemIndex: 0 };
      Logger.log(`   Starting from: Day ${resumeFrom.dayIndex}, Campaign ${resumeFrom.campIndex}, Product ${resumeFrom.itemIndex}`);
      
      // Restore saved data if resuming
      if (resumeFrom.dayIndex > 0 || resumeFrom.campIndex > 0 || resumeFrom.itemIndex > 0) {
        const props = PropertiesService.getUserProperties();
        const savedData = props.getProperty('TIKTOK_PROGRESS_allData');
        if (savedData) {
          allData = JSON.parse(savedData);
          Logger.log(`   ✅ Restored ${allData.length} records from previous run`);
        }
      }
      Logger.log(`   Total days to fetch: ${dailyDates.length}`);
      Logger.log(`   Total API calls: ${dailyDates.length} days × ${finalFilters.campaign_ids.length} × ${finalFilters.item_group_ids.length} = ${dailyDates.length * finalFilters.campaign_ids.length * finalFilters.item_group_ids.length}`);
      
      const realDimension = '["item_id"]';
      
      // ✅ FIXED: Use traditional for loop to allow early exit
      for (let dayIndex = 0; dayIndex < dailyDates.length; dayIndex++) {
        // ✅ Skip days already processed
        if (dayIndex < resumeFrom.dayIndex) continue;
        
        const date = dailyDates[dayIndex];
        
        Logger.log(`\n📅 Day ${dayIndex + 1}/${dailyDates.length}: ${date}`);
        
        const singleDayChunks = [{start: date, end: date}];
        let dayRecords = 0;
        
        // ✅ FIXED: Use traditional for loops to allow break on timeout
        for (let campIndex = 0; campIndex < finalFilters.campaign_ids.length; campIndex++) {
          // ✅ Skip campaigns already processed (only on resume day)
          if (dayIndex === resumeFrom.dayIndex && campIndex < resumeFrom.campIndex) continue;
          
          const campaignId = finalFilters.campaign_ids[campIndex];
          
          for (let itemIndex = 0; itemIndex < finalFilters.item_group_ids.length; itemIndex++) {
            // ✅ Skip products already processed (only on resume day+campaign)
            if (dayIndex === resumeFrom.dayIndex && campIndex === resumeFrom.campIndex && itemIndex < resumeFrom.itemIndex) continue;
            
            const itemGroupId = finalFilters.item_group_ids[itemIndex];
            
            Logger.log(`   Campaign ${campIndex + 1}/${finalFilters.campaign_ids.length}, Product ${itemIndex + 1}/${finalFilters.item_group_ids.length}: ${campaignId} + ${itemGroupId}`);
            
            // ✅ TIMEOUT PROTECTION: Check execution time (INSIDE the loop)
            const elapsed = Date.now() - executionStartTime;
            if (elapsed > MAX_EXECUTION_TIME) {
              Logger.log('⏱️ Approaching timeout limit, saving progress and will resume...');
              
              // Save current progress
              const props = PropertiesService.getUserProperties();
              props.setProperty('TIKTOK_PROGRESS_dayIndex', String(dayIndex));
              props.setProperty('TIKTOK_PROGRESS_campIndex', String(campIndex));
              props.setProperty('TIKTOK_PROGRESS_itemIndex', String(itemIndex));
              props.setProperty('TIKTOK_PROGRESS_allData', JSON.stringify(allData));
              props.setProperty('TIKTOK_PROGRESS_sheetName', sheetName);
              props.setProperty('TIKTOK_PROGRESS_params', JSON.stringify(params));
              
              // Create trigger to resume in 30 seconds
              ScriptApp.newTrigger('resumeTikTokFetch')
                .timeBased()
                .after(30 * 1000)
                .create();
              
              // ✅ Return immediately from main function
              return {
                success: false,
                message: 'Execution paused due to timeout protection. Will resume automatically in 30 seconds.',
                partial: true,
                recordsSoFar: allData.length
              };
            }
// Create single filter for this combination
            const singleFilter = {
              ...finalFilters,
              campaign_ids: [campaignId],
              item_group_ids: [itemGroupId]
            };
            
            // Fetch data for this specific combination
            const comboData = fetchDataInChunks(singleDayChunks, realDimension, singleFilter, metrics);

            // ✅ FIXED: Proper filter logic
            const validData = comboData.filter(record => {
              // Filter out invalid item_ids
              if (!record.dimensions || !record.dimensions.item_id || 
                  record.dimensions.item_id === '' || 
                  record.dimensions.item_id === '0') {  // ✅ Also filter out "0"
                return false;
              }
              
              // ✅ KEY CHANGE: Keep ALL records with valid item_id
              // Don't require metrics > 0 (inactive creatives are still valid)
              return true;
            });
            
            // Add stat_time_day to valid records only
            validData.forEach(record => {
              record.dimensions.stat_time_day = date;
            });
            
            allData = allData.concat(validData);
            dayRecords += validData.length;
            
            // ✅ Log filtering stats
            if (comboData.length > validData.length) {
              Logger.log(`    → ${comboData.length} records (${comboData.length - validData.length} empty filtered out, ${validData.length} valid)`);
            } else {
              Logger.log(`    → ${validData.length} records`);
            }
            
            Logger.log(`    → ${comboData.length} records (Day total: ${dayRecords}, Grand total: ${allData.length})`);
            
            // Rate limiting
            Utilities.sleep(300);
          } // ✅ Close item_group_ids for loop
        } // ✅ Close campaign_ids for loop
        
      Logger.log(`   ✅ Day ${date} complete: ${dayRecords} records`);
      } // ✅ Close dailyDates for loop
      
      Logger.log(`\n✅ Virtual daily fetch complete: ${allData.length} total records from ${dailyDates.length} days`);
      adjustedDimension = '["item_id","stat_time_day"]';
     
    } else if (isCreativeWithVirtualDaily) {
      Logger.log('\n🔄 VIRTUAL DAILY MODE for Creative-level report');
      Logger.log(`   Will fetch each day separately from ${startDate} to ${endDate}`);
      
      // Generate array of dates in the range
      const dailyDates = generateDateArray(startDate, endDate);
      Logger.log(`   Total days to fetch: ${dailyDates.length}`);
      
      // Use the REAL dimension for API calls (without the virtual part)
      const realDimension = '["campaign_id","item_group_id","item_id"]';
      
      // Fetch each day separately
      dailyDates.forEach((date, index) => {
        Logger.log(`\nFetching day ${index + 1}/${dailyDates.length}: ${date}`);
        
        // Create single-day date chunks
        const singleDayChunks = [{start: date, end: date}];
        
        // Fetch data for this specific day
        const dayData = fetchDataInChunks(singleDayChunks, realDimension, finalFilters, metrics);
        
        // ✅ FIXED: Consistent filter logic
        const validData = dayData.filter(record => {
          // Filter out invalid item_ids
          if (!record.dimensions || !record.dimensions.item_id || 
              record.dimensions.item_id === '' || 
              record.dimensions.item_id === '0') {  // ✅ Also filter out "0"
            return false;
          }
          
          // ✅ Keep all records with valid item_id (even if metrics = 0)
          return true;
        });
        
        // Add virtual stat_time_day to valid records only
        validData.forEach(record => {
          record.dimensions.stat_time_day = date;
        });
        
        allData = allData.concat(validData);
        
        if (dayData.length > validData.length) {
          Logger.log(`   Day ${date}: ${dayData.length} records (${dayData.length - validData.length} empty filtered out, ${validData.length} valid) Total: ${allData.length}`);
        } else {
          Logger.log(`   Day ${date}: ${validData.length} records (Total so far: ${allData.length})`);
        }
        
        // Add delay between days to avoid rate limiting
        if (index < dailyDates.length - 1) {
          Utilities.sleep(500);
        }
      });
      
      Logger.log(`\n✅ Virtual daily fetch complete: ${allData.length} total records`);

      // Adjust dimension for writing to sheet (use real stat_time_day for headers)
      adjustedDimension = '["campaign_id","item_group_id","item_id","stat_time_day"]';
      
    } else {
      // Normal logic for other reports or non-virtual dimensions
      // FIX for product_product attribute metrics with multiple campaigns
      const attributeMetrics = ['product_name', 'item_group_id', 'product_image_url', 'product_status', 'bid_type'];
      const hasAttributes = metrics.some(m => attributeMetrics.includes(m));
      
      // ===== FIX for Creative dimension ["item_id"] =====
      if (reportType === 'product_creative' && dimension === '["item_id"]' &&
          finalFilters.campaign_ids && finalFilters.campaign_ids.length > 0 &&
          finalFilters.item_group_ids && finalFilters.item_group_ids.length > 0) {
        
        Logger.log(`\n🚀 OPTIMIZED FETCH: Creative ["item_id"] with Aggregation`);
        Logger.log(`   Dimensions: ${dimension}`);
        Logger.log(`   Date Range: ${startDate} to ${endDate} (No chunking)`);
        
        // 1. Disable Date Chunking for this specific report to save API calls
        // Use a single "chunk" covering the entire range
        const fullRangeChunk = [{ start: startDate, end: endDate }];
        
        Logger.log(`   Will make ${finalFilters.campaign_ids.length} x ${finalFilters.item_group_ids.length} = ${finalFilters.campaign_ids.length * finalFilters.item_group_ids.length} API calls (instead of x7 chunks)`);
        
        // Map to aggregate data by item_id
        const aggregatedDataMap = new Map();
        let totalApiRecords = 0;
        
        // NESTED LOOP: Campaign × Item Group
        finalFilters.campaign_ids.forEach((campaignId, campIndex) => {
          finalFilters.item_group_ids.forEach((itemGroupId, itemIndex) => {
            
            // Log progress every 10 items or for the first few
            if (itemIndex % 10 === 0 || campIndex === 0) {
               Logger.log(`Processing Campaign ${campIndex + 1}/${finalFilters.campaign_ids.length}, Item ${itemIndex + 1}/${finalFilters.item_group_ids.length}`);
            }
          
            const singleFilter = {
              ...finalFilters,
              campaign_ids: [campaignId], // ← 1 campaign
              item_group_ids: [itemGroupId] // ← 1 item_group
            };
          
            // Fetch with FULL DATE RANGE (No chunking)
            const data = fetchDataInChunks(fullRangeChunk, dimension, singleFilter, metrics);
            totalApiRecords += data.length;
            
            // AGGREGATION LOGIC
            data.forEach(record => {
              const itemId = record.dimensions.item_id;
              if (!itemId) return;
              
              if (aggregatedDataMap.has(itemId)) {
                // Existing record -> Aggregate metrics
                const existingRecord = aggregatedDataMap.get(itemId);
                
                // Summable metrics
                const summableMetrics = ['cost', 'orders', 'gross_revenue', 'product_impressions', 'product_clicks', 'real_time_app_install', 'real_time_app_activation'];
                
                summableMetrics.forEach(m => {
                  if (record.metrics[m] && existingRecord.metrics[m]) {
                    existingRecord.metrics[m] = (parseFloat(existingRecord.metrics[m]) || 0) + (parseFloat(record.metrics[m]) || 0);
                  } else if (record.metrics[m]) {
                    existingRecord.metrics[m] = parseFloat(record.metrics[m]) || 0;
                  }
                });
                
                // Keep the "latest" or "first" for attributes (title, image) - usually they are the same
                // We don't overwrite attributes to save processing
                
              } else {
                // New record -> Add to map
                // Ensure metrics are numbers for aggregation
                const cleanRecord = JSON.parse(JSON.stringify(record)); // Deep copy
                aggregatedDataMap.set(itemId, cleanRecord);
              }
            });
           
            // Rate limiting (slightly reduced since we are doing fewer calls overall)
            Utilities.sleep(200);
          });
        });
        
        // Convert Map back to Array
        allData = Array.from(aggregatedDataMap.values());
        
        // RE-CALCULATE DERIVED METRICS (CTR, CVR, ROI, CPA)
        allData.forEach(item => {
          const m = item.metrics;
          
          // Cost per Order (CPA)
          if (m.orders > 0) {
            m.cost_per_order = m.cost / m.orders;
          } else {
            m.cost_per_order = 0;
          }
          
          // ROI
          if (m.cost > 0) {
            m.roi = m.gross_revenue / m.cost;
          } else {
            m.roi = 0;
          }
          
          // Product Click Rate (CTR)
          if (m.product_impressions > 0) {
            m.product_click_rate = m.product_clicks / m.product_impressions;
          } else {
            m.product_click_rate = 0;
          }
          
          // Conversion Rate (CVR - approx)
          if (m.product_clicks > 0) {
            m.ad_conversion_rate = m.orders / m.product_clicks; // Approximation based on available metrics
          }
        });
        
        Logger.log(`\n✅ Aggregation Complete:`);
        Logger.log(`   Raw API Records: ${totalApiRecords}`);
        Logger.log(`   Aggregated Unique Creatives: ${allData.length}`);
        
      } else if (reportType === 'product_product' && hasAttributes && finalFilters.campaign_ids && finalFilters.campaign_ids.length > 1) {
        Logger.log(`Fetching separately for each campaign to support attribute metrics (this may take longer)`);
        
        finalFilters.campaign_ids.forEach((campaignId, index) => {
          Logger.log(`Processing campaign ${index + 1}/${finalFilters.campaign_ids.length}: ${campaignId}`);
          const singleFilter = { ...finalFilters, campaign_ids: [campaignId] };
          const data = fetchDataInChunks(dateChunks, dimension, singleFilter, metrics);
          allData = allData.concat(data);
          Utilities.sleep(500);
        });
      } else {
        // Normal fetch for other dimensions
        allData = fetchDataInChunks(dateChunks, dimension, finalFilters, metrics);
      }
    }
    
    const fetchTime = (new Date() - fetchStartTime) / 1000;
    Logger.log(`Fetch completed in ${fetchTime} seconds`);
    Logger.log(`Total records fetched: ${allData.length}`);
    
    
    // Adjust dimension for writing if virtual
    const dimensionForWriting = adjustedDimension || dimension;
    
    // ✅ SAVE CONFIG for auto-refresh (only on manual import, not on rolling_90)
    if (updateMode === 'normal') {  // ← CRITICAL: Don't overwrite config on auto-refresh!
    const props = PropertiesService.getUserProperties();
    const configKey = 'last_import_config_' + sheetName;

    const configData = {
      reportType: reportType,
      startDate: startDate,
      endDate: endDate,
      dimension: dimensionForWriting,
      filters: finalFilters,
      metrics: metrics,
      sheetName: sheetName,  // ← Keep sheet name in config
      timestamp: new Date().toISOString()  // ← Track when config was saved
    };

    props.setProperty(configKey, JSON.stringify(configData));

    Logger.log(`✅ Saved config for auto-refresh: ${sheetName}`);
    
    // ✅ UPDATE CONFIG SHEET (Primary Source)
    updateConfigSheet(configData);
    }
    
    // Write data
    const writeStartTime = new Date();
    
    if (updateMode === 'rolling_90') {
      handleRolling90DayUpdate(sheet, allData, dimensionForWriting, metrics, config);
    } else {
      writeDataToSheet(sheet, allData, dimensionForWriting, metrics, config);
    }
    
    const writeTime = (new Date() - writeStartTime) / 1000;
    
    // Format sheet
    formatSheet(sheet);
    
    // Stats for response
    const stats = {
      records: allData.length,
      chunks: dateChunks.length,
      fetchTime: Math.round(fetchTime),
      writeTime: Math.round(writeTime),
      totalTime: Math.round((new Date() - fetchStartTime) / 1000),
      autoCampaignIds: DATA_CACHE.campaignIds.length || null,
      autoItemGroupIds: DATA_CACHE.itemGroupIds.length || null,
      autoRoomIds: DATA_CACHE.roomIds.length || null
    };
    
    return {
      success: true,
      message: `Data fetched successfully! ${allData.length} records.`,
      sheetName,
      stats
    };
    
  } catch (error) {
    Logger.log(`Error: ${error.toString()}`);
    Logger.log(`Stack: ${error.stack}`);
    
    return {
      success: false,
      message: error.message || 'Unknown error occurred. Check logs for details.'
    };
  }
}

// ===== GENERATE ARRAY OF DATES BETWEEN TWO DATES =====
function generateDateArray(startDateStr, endDateStr) {
  const dates = [];
  const currentDate = new Date(startDateStr + 'T00:00:00');
  const endDate = new Date(endDateStr + 'T00:00:00');
  
  while (currentDate <= endDate) {
    dates.push(formatDate(currentDate));
    currentDate.setDate(currentDate.getDate() + 1);
  }
  
  return dates;
}

// ===== LẤY CAMPAIGN IDS TỰ ĐỘNG (FIXED) =====
function getCampaignIds(startDate, endDate, reportType) {
  try {
    Logger.log('FETCHING CAMPAIGN IDS');
    
    const config = REPORT_CONFIGS[reportType.includes('live') ? 'live_campaign' : 'product_campaign'];
    const dimension = '["campaign_id"]';
    
    const filters = {
      gmv_max_promotion_types: [reportType.includes('live') ? 'LIVE' : 'PRODUCT']
    };
    
    const metrics = ['cost']; // ✅ Use performance metric instead of campaign_id
    
    Logger.log(`Using dimension: ${dimension}`);
    
    const dateChunks = splitDateRange(startDate, endDate, dimension);
    Logger.log(`Will fetch ${dateChunks.length} chunks`);
    
    const allData = fetchDataInChunks(dateChunks, dimension, filters, metrics);
    
    Logger.log(`\nTotal records fetched: ${allData.length}`);
    
    // ✅ Extract campaign_id from dimensions
    const campaignIds = [...new Set(
      allData
        .map(item => item.dimensions?.campaign_id)
        .filter(id => id && id !== '' && id !== '0' && id !== '-1')
    )];
    
    Logger.log(`Found ${campaignIds.length} unique campaign IDs`);
    
    if (campaignIds.length === 0) {
      Logger.log('WARNING: No campaign IDs found!');
      
      // Debug: Log first item structure
      if (allData.length > 0) {
        Logger.log('\nDEBUG: First item structure:');
        Logger.log(' Dimensions: ' + JSON.stringify(allData[0].dimensions));
        Logger.log(' Metrics: ' + JSON.stringify(allData[0].metrics));
      }
    }
    
    DATA_CACHE.campaignIds = campaignIds;
    
    Logger.log(`\nSample Campaign IDs (first 10):`);
    campaignIds.slice(0, 10).forEach((id, index) => {
      Logger.log(` ${index + 1}. ${id}`);
    });
    if (campaignIds.length > 10) {
      Logger.log(` ... and ${campaignIds.length - 10} more`);
    }
    
    return campaignIds;
    
  } catch (error) {
    Logger.log('ERROR in getCampaignIds: ' + error.toString());
    return [];
  }
}

// ===== LẤY ITEM GROUP IDS TỰ ĐỘNG (FIXED) =====
function getItemGroupIds(startDate, endDate, campaignIds) {
  try {
    Logger.log('FETCHING ITEM GROUP IDS');
    
    const config = REPORT_CONFIGS['product_product'];
    const dimension = config.dimensions[0].value; // ["item_group_id"]
    
    Logger.log(`Using ${campaignIds.length} campaign IDs as filter`);
    
    // ✅ FIX: Explicitly map parameter to filter property
    const filters = {
      campaign_ids: campaignIds  // ← FIXED: Was { campaign_ids } which caused ReferenceError
    };
    
    const metrics = ['cost']; // ✅ Use performance metric to avoid invalid metric error
    
    Logger.log(`Using dimension: ${dimension}`);
    
    const dateChunks = splitDateRange(startDate, endDate, dimension);
    Logger.log(`Will fetch ${dateChunks.length} chunks`);
    
    const allData = fetchDataInChunks(dateChunks, dimension, filters, metrics);
    
    Logger.log(`\nTotal records fetched: ${allData.length}`);
    
    // ✅ Extract from dimensions since item_group_id may be invalid as metric
    const itemGroupIds = [...new Set(
      allData
        .map(item => item.dimensions?.item_group_id)
        .filter(id => id && id !== '' && id !== '0' && id !== '-1')
    )];
    
    Logger.log(`Found ${itemGroupIds.length} unique item group IDs`);
    
    if (itemGroupIds.length === 0) {
      Logger.log('WARNING: No item group IDs found!');
      
      // Debug: Log first item structure
      if (allData.length > 0) {
        Logger.log('\nDEBUG: First item structure:');
        Logger.log(' Dimensions: ' + JSON.stringify(allData[0].dimensions));
        Logger.log(' Metrics: ' + JSON.stringify(allData[0].metrics));
      }
    }
    
    DATA_CACHE.itemGroupIds = itemGroupIds;
    
    Logger.log(`\nSample Item Group IDs (first 10):`);
    itemGroupIds.slice(0, 10).forEach((id, index) => {
      Logger.log(` ${index + 1}. ${id}`);
    });
    if (itemGroupIds.length > 10) {
      Logger.log(` ... and ${itemGroupIds.length - 10} more`);
    }
    
    return itemGroupIds;
    
  } catch (error) {
    Logger.log('ERROR in getItemGroupIds: ' + error.toString());
    return [];
  }
}

// ===== LẤY ROOM IDS TỰ ĐỘNG (FIXED) =====
function getRoomIds(startDate, endDate, campaignIds) {
  try {
    Logger.log('FETCHING ROOM IDS');
    
    const config = REPORT_CONFIGS['live_livestream'];
    const dimension = config.dimensions[0].value; // ["room_id"]
    
    Logger.log(`Using ${campaignIds.length} campaign IDs as filter`);
    
    // ✅ FIX: Explicitly map parameter to filter property
    const filters = {
      campaign_ids: campaignIds  // ← FIXED: Was { campaign_ids } which caused ReferenceError
    };
    
    const metrics = ['cost']; // ✅ Use performance metric
    
    Logger.log(`Using dimension: ${dimension}`);
    
    const dateChunks = splitDateRange(startDate, endDate, dimension);
    Logger.log(`Will fetch ${dateChunks.length} chunks`);
    
    const allData = fetchDataInChunks(dateChunks, dimension, filters, metrics);
    
    Logger.log(`\nTotal records fetched: ${allData.length}`);
    
    // ✅ Room ID thường nằm trong dimensions
    const roomIds = [...new Set(
      allData
        .map(item => item.dimensions?.room_id)
        .filter(id => id && id !== '' && id !== '0' && id !== '-1')
    )];
    
    Logger.log(`Found ${roomIds.length} unique room IDs`);
    
    if (roomIds.length === 0) {
      Logger.log('WARNING: No room IDs found!');
      
      // Debug: Log first item structure
      if (allData.length > 0) {
        Logger.log('\nDEBUG: First item structure:');
        Logger.log(' Dimensions: ' + JSON.stringify(allData[0].dimensions));
        Logger.log(' Metrics: ' + JSON.stringify(allData[0].metrics));
      }
    }
    
    DATA_CACHE.roomIds = roomIds;
    
    Logger.log(`\nSample Room IDs (first 10):`);
    roomIds.slice(0, 10).forEach((id, index) => {
      Logger.log(` ${index + 1}. ${id}`);
    });
    if (roomIds.length > 10) {
      Logger.log(` ... and ${roomIds.length - 10} more`);
    }
    
    return roomIds;
    
  } catch (error) {
    Logger.log('ERROR in getRoomIds: ' + error.toString());
    return [];
  }
}

// ===== TÍNH SỐ NGÀY GIỮA 2 NGÀY =====
function getDaysDifference(start, end) {
  const startDate = new Date(start);
  const endDate = new Date(end);
  return Math.floor((endDate - startDate) / (1000 * 60 * 60 * 24));
}

// ===== CHIA DATE RANGE THÀNH CHUNKS =====
function splitDateRange(startDate, endDate, dimension) {
  const chunks = [];
  let currentStart = new Date(startDate);
  const finalEnd = new Date(endDate);
  
  const chunkSize = dimension.includes('stat_time_hour') ? 1 : 30;
  
  while (currentStart <= finalEnd) {
    const currentEnd = new Date(currentStart);
    currentEnd.setDate(currentEnd.getDate() + chunkSize - 1);
    
    if (currentEnd > finalEnd) {
      currentEnd.setTime(finalEnd.getTime());
    }
    
    chunks.push({
      start: formatDate(currentStart),
      end: formatDate(currentEnd)
    });
    
    currentStart.setDate(currentStart.getDate() + chunkSize);
  }
  
  return chunks;
}

// ===== FORMAT DATE YYYY-MM-DD (Fixed timezone issue) =====
function formatDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

// ===== CONVERT UTC+0 → UTC+7 (Vietnam) =====
function convertUTCtoVietnam(utcDatetimeStr) {
  if (!utcDatetimeStr || typeof utcDatetimeStr !== 'string') return utcDatetimeStr;
  
  const datetimeRegex = /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/;
  if (!datetimeRegex.test(utcDatetimeStr)) return utcDatetimeStr;
  
  const utcDate = new Date(utcDatetimeStr.replace(' ', 'T') + 'Z');
  utcDate.setHours(utcDate.getHours() + 7);
  
  const yyyy = utcDate.getUTCFullYear();
  const mm   = String(utcDate.getUTCMonth() + 1).padStart(2, '0');
  const dd   = String(utcDate.getUTCDate()).padStart(2, '0');
  const hh   = String(utcDate.getUTCHours()).padStart(2, '0');
  const min  = String(utcDate.getUTCMinutes()).padStart(2, '0');
  const ss   = String(utcDate.getUTCSeconds()).padStart(2, '0');
  
  return `${yyyy}-${mm}-${dd} ${hh}:${min}:${ss}`;
}

// ===== CLEAR CHỈ N CỘT ĐẦU TIÊN TRONG SHEET =====
function clearSheetColumns(sheet, numColumns) {
  if (numColumns <= 0) return;
  
  var lastRow = sheet.getMaxRows();
  
  if (lastRow > 0) {
    Logger.log(`   Clearing columns 1-${numColumns} (keeping other columns intact)`);
    sheet.getRange(1, 1, lastRow, numColumns).clearContent();
  }
}

// ===== FETCH DATA TRONG CÁC CHUNKS =====
function fetchDataInChunks(dateChunks, dimension, filters, metrics) {
  let allData = [];
  let page = 1;
  
  dateChunks.forEach((chunk, index) => {
    Logger.log(`Chunk ${index + 1}/${dateChunks.length}: ${chunk.start} → ${chunk.end}`);
    
    let hasMore = true;
    page = 1;
    
    while (hasMore) {
      const response = fetchTikTokData(chunk.start, chunk.end, dimension, filters, metrics, page);
      
      if (!response) break;
      
      const data = response.data || {};
      const list = data.list || [];
      
      allData = allData.concat(list);
      
      const pageInfo = data.page_info || {};
      hasMore = page < pageInfo.total_page;
      page++;
      
      if (hasMore) Utilities.sleep(300);
    }
  });
  
  return allData;
}

// ===== CALL TIKTOK API =====
function fetchTikTokData(startDate, endDate, dimensionStr, filters, metrics, page) {
  const storeIds = JSON.stringify([CONFIG.STORE_ID]);
  const dimensionEncoded = encodeURIComponent(dimensionStr);
  const metricsStr = JSON.stringify(metrics);
  
  let filteringObj = { ...filters };
  
  if (filters.gmv_max_promotion_types) {
    filteringObj.gmv_max_promotion_types = filters.gmv_max_promotion_types;
  }
  if (filters.campaign_ids) {
    filteringObj.campaign_ids = filters.campaign_ids;
  }
  if (filters.item_group_ids) {
    filteringObj.item_group_ids = filters.item_group_ids;
  }
  if (filters.room_ids) {
    filteringObj.room_ids = filters.room_ids;
  }
  if (filters.campaign_name) {
    filteringObj.campaign_name = filters.campaign_name;
  }
  if (filters.campaign_statuses && filters.campaign_statuses.length > 0) {
    filteringObj.campaign_statuses = filters.campaign_statuses;
  }
  if (filters.creative_delivery_statuses && filters.creative_delivery_statuses.length > 0) {
    filteringObj.creative_delivery_statuses = filters.creative_delivery_statuses;
  }
  if (filters.creative_types && filters.creative_types.length > 0) {
    filteringObj.creative_types = filters.creative_types;
  }
  if (filters.search_word) {
    filteringObj.search_word = filters.search_word;
  }
  
  const filteringStr = JSON.stringify(filteringObj);
  
  const url = CONFIG.API_URL +
    '?advertiser_id=' + CONFIG.ADVERTISER_ID +
    '&store_ids=' + encodeURIComponent(storeIds) +
    '&start_date=' + startDate +
    '&end_date=' + endDate +
    '&dimensions=' + dimensionEncoded +
    '&metrics=' + encodeURIComponent(metricsStr) +
    '&filtering=' + encodeURIComponent(filteringStr) +
    '&page=' + page +
    '&page_size=' + CONFIG.PAGE_SIZE;
  
  if (page === 1) {
    Logger.log(` API URL: ${url.substring(0, 200)}...`);
    Logger.log(` Filters: ${filteringStr}`);
    Logger.log(` Metrics: ${metricsStr}`);
  }
  
  const options = {
    method: 'get',
    headers: {
      'Access-Token': CONFIG.ACCESS_TOKEN
    },
    muteHttpExceptions: true
  };
  
  try {
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    
    if (responseCode !== 200) {
      Logger.log(`HTTP ${responseCode}: ${response.getContentText()}`);
      return null;
    }
    
    return JSON.parse(response.getContentText());
    
  } catch (error) {
    Logger.log('API Error: ' + error.toString());
    return null;
  }
}

// ===== GHI DỮ LIỆU VÀO SHEET (TỐI ƯU HÓA) =====
function writeDataToSheet(sheet, data, dimension, metrics, reportConfig) {
  Logger.log(`\nWriting ${data.length} records to sheet`);
  
  const dimensionFields = JSON.parse(dimension);
  
  // Build headers
  const headers = [];
  dimensionFields.forEach(field => {
    headers.push(formatHeaderName(field));
  });
  metrics.forEach(metric => {
    const metricInfo = reportConfig.metrics.find(m => m.value === metric);
    headers.push(metricInfo ? metricInfo.value : metric);
  });
  
  // ✅ SELECTIVE CLEAR: Only clear columns for new data
  clearSheetColumns(sheet, headers.length);
  
  // Write headers to row 1
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  
  // ✅ ID fields that need TEXT format (to prevent scientific notation)
  const idFields = ['campaign_id', 'item_group_id', 'item_id', 'room_id', 'identity_id', 'advertiser_id'];
  
  // ✅ Datetime fields cần convert UTC+0 → UTC+7
  const datetimeFields = ['live_launched_time', 'schedule_start_time', 'schedule_end_time'];
  
  const rows = data.map(item => {
    const row = [];
    
    // Add dimensions
    dimensionFields.forEach(field => {
      const value = item.dimensions[field] || '';
      if (idFields.includes(field) && value) {
        row.push("'" + value);
      } else {
        row.push(value);
      }
    });
    
    // Add metrics
    metrics.forEach(metric => {
      let value = item.metrics[metric];
      // ✅ Convert datetime fields UTC+0 → UTC+7
      if (datetimeFields.includes(metric)) {
        value = convertUTCtoVietnam(value);
      }
      if (idFields.includes(metric) && value) {
        row.push("'" + value);
      } else {
        row.push(value || '');
      }
    });
    
    return row;
  });
  
  // ✅ SORT DATA ASC BY "STAT TIME DAY" OR "DATE START"
  const dateColumnIndex = headers.findIndex(h => 
    h.toLowerCase().includes('date start') || 
    h.toLowerCase().includes('stat time day') ||
    h.toLowerCase().includes('stat time hour')
  );
  
  if (dateColumnIndex !== -1 && rows.length > 0) {
    rows.sort((a, b) => {
      let valA = a[dateColumnIndex];
      let valB = b[dateColumnIndex];
      
      let timeA = (valA instanceof Date) ? valA.getTime() : new Date(valA).getTime();
      let timeB = (valB instanceof Date) ? valB.getTime() : new Date(valB).getTime();
      
      if (isNaN(timeA)) return 1;
      if (isNaN(timeB)) return -1;
      
      return timeA - timeB;
    });
    Logger.log(`   ✅ Sorted ${rows.length} rows ascending by date column (index: ${dateColumnIndex})`);
  }
  
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    
    // ✅ Set number format for ID columns to TEXT
    formatIDColumns(sheet, headers, dimensionFields, metrics);
  }
}

// ===== FORMAT ID COLUMNS AS TEXT TO PREVENT SCIENTIFIC NOTATION =====
function formatIDColumns(sheet, headers, dimensionFields, metrics) {
  const idFields = ['campaign_id', 'item_group_id', 'item_id', 'room_id', 'identity_id', 'advertiser_id'];
  const lastRow = sheet.getLastRow();
  
  if (lastRow < 2) return; // No data rows
  
  // Check dimension columns
  dimensionFields.forEach((field, index) => {
    if (idFields.includes(field)) {
      const colIndex = index + 1;
      try {
        sheet.getRange(2, colIndex, lastRow - 1, 1).setNumberFormat('@');
      } catch (e) {
        Logger.log(`   ⚠️ Could not format column ${colIndex} (${field}): ${e.toString()}`);
      }
    }
  });
  
  // Check metric columns
  metrics.forEach((metric, index) => {
    if (idFields.includes(metric)) {
      const colIndex = dimensionFields.length + index + 1;
      try {
        sheet.getRange(2, colIndex, lastRow - 1, 1).setNumberFormat('@');
      } catch (e) {
        Logger.log(`   ⚠️ Could not format column ${colIndex} (${metric}): ${e.toString()}`);
      }
    }
  });
  
  Logger.log('   ✅ ID columns formatted as TEXT');
}

// ===== FORMAT HEADER NAME =====
function formatHeaderName(field) {
  return field
    .replace(/_/g, ' ')
    .split(' ')
    .map(word => word.charAt(0).toUpperCase() + word.slice(1))
    .join(' ');
}

// ===== FORMAT SHEET (TỐI ƯU HÓA) =====
function formatSheet(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  if (lastRow < 1) return;
  
  Logger.log(`Formatting sheet...`);
  
  const headerRange = sheet.getRange(1, 1, 1, lastCol);
  headerRange.setBackground('#4285f4')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  
  if (lastCol <= 15) {
    Logger.log(`   Resizing ${lastCol} columns...`);
    for (let i = 1; i <= lastCol; i++) {
      sheet.autoResizeColumn(i);
    }
  } else {
    Logger.log(`   Skipping auto-resize (too many columns: ${lastCol})`);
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
  
  Logger.log(`Sheet formatted successfully`);
}

// ✅ NEW: Resume function for timeout protection
function resumeTikTokFetch() {
  try {
    const props = PropertiesService.getUserProperties();
    
    // Check if there's saved progress
    const savedParams = props.getProperty('TIKTOK_PROGRESS_params');
    if (!savedParams) {
      Logger.log('No saved progress found');
      return;
    }
    
    Logger.log('🔄 RESUMING from saved progress...');
    
    const params = JSON.parse(savedParams);
    const dayIndex = parseInt(props.getProperty('TIKTOK_PROGRESS_dayIndex') || '0');
    const campIndex = parseInt(props.getProperty('TIKTOK_PROGRESS_campIndex') || '0');
    const itemIndex = parseInt(props.getProperty('TIKTOK_PROGRESS_itemIndex') || '0');
    
    // Set resume point in params
    params.resumeFrom = {
      dayIndex: dayIndex,
      campIndex: campIndex,
      itemIndex: itemIndex
    };
    
    // Resume execution
    const result = fetchTikTokDataFromSidebar(params);
    
    // Clean up saved progress if completed
    if (result.success) {
      props.deleteProperty('TIKTOK_PROGRESS_dayIndex');
      props.deleteProperty('TIKTOK_PROGRESS_campIndex');
      props.deleteProperty('TIKTOK_PROGRESS_itemIndex');
      props.deleteProperty('TIKTOK_PROGRESS_allData');
      props.deleteProperty('TIKTOK_PROGRESS_sheetName');
      props.deleteProperty('TIKTOK_PROGRESS_params');
      
      Logger.log('✅ Fetch completed and progress cleared');
    }
    
    // Delete the resume trigger
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(function(trigger) {
      if (trigger.getHandlerFunction() === 'resumeTikTokFetch') {
        ScriptApp.deleteTrigger(trigger);
      }
    });
    
  } catch (error) {
    Logger.log('❌ Resume error: ' + error.toString());
  }
}

// ===== TẠO MENU =====
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('TikTok GMV Max')
    .addItem('Open Report Panel', 'showSidebar')
    .addSeparator()
    .addItem('⚙️ Schedule Auto Refresh', 'setupTriggers')
    .addItem('📋 View Active Schedules', 'viewActiveTriggers')
    .addItem('🗑️ Clear All Schedules', 'clearAllTriggers')
    .addSeparator()
    .addItem('📊 Migrate to Config Sheet', 'runConfigMigration')  // ← NEW: Migration menu
    .addItem('🔍 Check UserProperties', 'showUserProperties')   // ← NEW: View properties
    .addSeparator()
    .addItem('🧪 Test Auto Refresh', 'testAutoRefresh')
    .addItem('Test Date Chunking', 'testDateChunking')
    .addItem('Settings', 'showConfig')
    .addToUi();
}

// ===== SHOW USER PROPERTIES =====
function showUserProperties() {
  const props = PropertiesService.getUserProperties().getProperties();
  
  if (Object.keys(props).length === 0) {
    SpreadsheetApp.getUi().alert('UserProperties is empty!');
    return;
  }
  
  let html = '<h3>🔍 Current UserProperties</h3><table style="border-collapse: collapse; width: 100%;">';
  html += '<tr style="background-color: #f2f2f2;"><th style="border: 1px solid #ddd; padding: 8px;">Key</th><th style="border: 1px solid #ddd; padding: 8px;">Value (Preview)</th></tr>';
  
  for (const key in props) {
    let value = props[key];
    // Truncate long values
    if (value.length > 100) value = value.substring(0, 100) + '...';
    
    html += `<tr><td style="border: 1px solid #ddd; padding: 8px;"><b>${key}</b></td><td style="border: 1px solid #ddd; padding: 8px; font-family: monospace;">${value}</td></tr>`;
  }
  html += '</table>';
  
  const userInterface = HtmlService.createHtmlOutput(html)
    .setWidth(800)
    .setHeight(600);
    
  SpreadsheetApp.getUi().showModalDialog(userInterface, 'User Properties Viewer');
}

// ===== TEST DATE CHUNKING =====
function testDateChunking() {
  Logger.clear();
  Logger.log('Testing Date Chunking Logic...\n');
  
  const testCases = [
    { start: '2025-10-01', end: '2025-10-30', dimension: '["advertiser_id","stat_time_day"]', expected: 1 },
    { start: '2025-10-01', end: '2025-10-31', dimension: '["advertiser_id","stat_time_day"]', expected: 2 },
    { start: '2025-10-01', end: '2025-11-30', dimension: '["advertiser_id","stat_time_day"]', expected: 3 },
    { start: '2025-10-01', end: '2025-10-30', dimension: '["advertiser_id","stat_time_hour"]', expected: 30 },
    { start: '2025-10-01', end: '2025-10-05', dimension: '["advertiser_id","stat_time_hour"]', expected: 5 },
    { start: '2025-11-30', end: '2025-11-30', dimension: '["advertiser_id","stat_time_hour"]', expected: 1 },
  ];
  
  let allPassed = true;
  
  testCases.forEach((testCase, index) => {
    Logger.log(`Test Case ${index + 1}: ${testCase.start} → ${testCase.end} [${testCase.dimension.includes('hour') ? 'HOURLY' : 'DAILY'}]`);
    
    const totalDays = getDaysDifference(testCase.start, testCase.end) + 1;
    Logger.log(`   Total days: ${totalDays}`);
    Logger.log(`   Expected chunks: ${testCase.expected}`);
    
    const chunks = splitDateRange(testCase.start, testCase.end, testCase.dimension);
    Logger.log(`   Actual chunks: ${chunks.length}`);
    
    if (chunks.length !== testCase.expected) {
      Logger.log(`   FAILED: Expected ${testCase.expected} chunks but got ${chunks.length}`);
      allPassed = false;
    } else {
      Logger.log(`   PASSED`);
    }
    
    Logger.log(`\n   Chunk details:`);
    chunks.forEach((chunk, i) => {
      const chunkDays = getDaysDifference(chunk.start, chunk.end) + 1;
      Logger.log(`   ${i + 1}. ${chunk.start} → ${chunk.end} (${chunkDays} days)`);
      
      const maxDays = testCase.dimension.includes('hour') ? 1 : 30;
      if (chunkDays > maxDays) {
        Logger.log(`      WARNING: Chunk exceeds ${maxDays} days for ${testCase.dimension.includes('hour') ? 'hourly' : 'daily'} dimension!`);
        allPassed = false;
      }
    });
    
    const firstChunk = chunks[0];
    const lastChunk = chunks[chunks.length - 1];
    if (firstChunk.start !== testCase.start) {
      Logger.log(`   FAILED: First chunk doesn't start at ${testCase.start}`);
      allPassed = false;
    }
    if (lastChunk.end !== testCase.end) {
      Logger.log(`   FAILED: Last chunk doesn't end at ${testCase.end}`);
      allPassed = false;
    }
    
    Logger.log('');
  });
  
  if (allPassed) {
    Logger.log('ALL TESTS PASSED!');
    SpreadsheetApp.getUi().alert('All tests passed!\n\nCheck View → Logs for details.');
  } else {
    Logger.log('SOME TESTS FAILED!');
    SpreadsheetApp.getUi().alert('Some tests failed!\n\nCheck View → Logs for details.');
  }
}

// ===== HIỂN THỊ CẤU HÌNH =====
function showConfig() {
  const ui = SpreadsheetApp.getUi();
  const message = `
Cấu hình hiện tại:
━━━━━━━━━━━━━━━━━━━━━━
Advertiser ID: ${CONFIG.ADVERTISER_ID}
Store ID: ${CONFIG.STORE_ID}
Page Size: ${CONFIG.PAGE_SIZE} (TikTok API limit)
Batch Write Size: ${CONFIG.BATCH_WRITE_SIZE}
Max Sync Chunks: ${CONFIG.MAX_SYNC_CHUNKS}
    (Vượt quá sẽ dùng Batch Processing - không giới hạn!)
Access Token: ${CONFIG.ACCESS_TOKEN.substring(0, 10)}...

Bây giờ bạn có thể kéo data với date range BẤT KỲ!
   Với hourly dimension và date range lớn, hệ thống sẽ
   tự động chuyển sang chế độ Batch Processing để tránh timeout.
   
NEW FEATURE: Auto-fill Campaign IDs
   - Product-level reports tự động lấy campaign_ids
   - Creative-level tự động lấy campaign_ids + item_group_ids
   - LIVE reports cũng có auto-fill tương tự
  `;
  
  ui.alert('TikTok GMV Max Settings', message, ui.ButtonSet.OK);
}

// ===== NEW: Setup triggers - only show existing sheets =====
function setupTriggers() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const props = PropertiesService.getUserProperties();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const actualSheets = ss.getSheets().map(sheet => sheet.getName());
    
    // ✅ Get all sheets that have saved configs (dynamic sheet names)
    const allKeys = props.getKeys();
    const availableSheets = [];
    
    allKeys.forEach(key => {
      if (key.startsWith('last_import_config_')) {
        const sheetName = key.replace('last_import_config_', '');
        // Only include if sheet still exists
        if (actualSheets.includes(sheetName)) {
          availableSheets.push(sheetName);
        }
      }
    });
    
    if (availableSheets.length === 0) {
      ui.alert('No sheets found',
        'Please import data to at least one sheet first before setting up auto-refresh.',
        ui.ButtonSet.OK);
      return;
    }
    
    // Show sheet selection dialog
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
        return;
    }
    
    const triggerId = trigger.getUniqueId();
    props.setProperty('trigger_' + triggerId, selectedSheet);
    
    ui.alert('Auto-refresh enabled',
      `Sheet: ${selectedSheet}\nSchedule: ${scheduleText}\n\n✅ Will refresh last 30 days of data automatically`,
      ui.ButtonSet.OK);
    
  } catch (e) {
    ui.alert('Error', e.message, ui.ButtonSet.OK);
    Logger.log('Setup trigger error: ' + e.toString());
  }
}

// ===== NEW: Auto refresh with Rolling 90-Day Window =====
function autoRefreshData(e) {
  try {
    const props = PropertiesService.getUserProperties();
    
    // Get sheet name from trigger mapping
    let sheetName = null;
    if (e && e.triggerUid) {
      sheetName = props.getProperty('trigger_' + e.triggerUid);
    }
    
    if (!sheetName) {
      Logger.log('No sheet name found for trigger');
      return;
    }
    
    Logger.log(`\n🤖 AUTO REFRESH: ${sheetName}`);
    
    // ✅ GET CONFIG FROM CONFIG SHEET (Primary Source) with fallback to UserProperties
    const savedConfig = getConfigWithFallback(sheetName);
    
    if (!savedConfig) {
      Logger.log(`❌ No config found for ${sheetName} - cannot auto-refresh`);
      return;
    }
    
    Logger.log(`✅ Loaded config for ${sheetName}`);
    
    // ⚡ ROLLING 30-DAY WINDOW CALCULATION (Default)
    const today = new Date();
    const thirtyDaysAgo = new Date(today);
    thirtyDaysAgo.setDate(today.getDate() - 30);
    
    let newDateStart = formatDate(thirtyDaysAgo);
    let newDateEnd = formatDate(today);
    let updateMode = 'rolling_90';
    
    // ===== EXCEPTION FOR CREATIVE ["item_id"] =======
    // Logic: Always fetch from ORIGINAL Start Date -> Today (Accumulate all-time)
    const isCreativeItemReport = savedConfig.reportType === 'product_creative' && savedConfig.dimension === '["item_id"]';
    
    if (isCreativeItemReport) {
       Logger.log(`🔥 DETECTED CREATIVE ["item_id"] REPORT`);
       Logger.log(`   👉 Switching to ACCUMULATIVE SYNC (Start Date -> Today)`);
       
       // Use the ORIGINAL saved start date
       newDateStart = savedConfig.startDate;
       // End date is always Today
       newDateEnd = formatDate(today);
       // Mode is REPLACE because we are refetching the WHOLE dataset newly aggregated
       updateMode = 'replace'; 
       
       Logger.log(`   📅 Full Range: ${newDateStart} → ${newDateEnd}`);
    } else {
       Logger.log(`📅 Rolling 30-day window: ${newDateStart} → ${newDateEnd}`);
    }
    
    Logger.log(`   Original range was: ${savedConfig.startDate} → ${savedConfig.endDate}`);
    
    // Build refresh config
    const refreshConfig = {
      reportType: savedConfig.reportType,
      startDate: newDateStart,
      endDate: newDateEnd,
      dimension: savedConfig.dimension,
      filters: savedConfig.filters || {},
      metrics: savedConfig.metrics,
      sheetName: sheetName,
      updateMode: updateMode
    };
    
    // Execute fetch
    Logger.log('Starting auto refresh...');
    const result = fetchTikTokDataFromSidebar(refreshConfig);
    
    if (result.success) {
      Logger.log(`✅ Auto refresh completed: ${result.message}`);
      
      // ✅ UPDATE CONFIG SHEET after successful auto-refresh
      try {
        updateConfigSheet({
          reportType: savedConfig.reportType,
          startDate: savedConfig.startDate,  // Keep original start date
          endDate: newDateEnd,               // Update to latest end date
          dimension: savedConfig.dimension,
          filters: savedConfig.filters,
          metrics: savedConfig.metrics,
          sheetName: sheetName
        });
        Logger.log(`✅ Config sheet updated after auto-refresh`);
      } catch (configError) {
        Logger.log(`⚠️ Failed to update config sheet: ${configError.toString()}`);
      }
    } else {
      Logger.log(`❌ Auto refresh failed: ${result.message}`);
    }
    
  } catch (error) {
    Logger.log(`❌ Auto refresh error: ${error.toString()}`);
    Logger.log('Stack: ' + error.stack);
  }
}

// ===== ✅ Handle Rolling 30-Day Update with DYNAMIC window =====
// Logic: Keep data older than (today - 30 days), remove & refresh last 30 days
function handleRolling90DayUpdate(sheet, newData, dimension, metrics, reportConfig) {
  Logger.log(`\n🔄 ROLLING 30-DAY UPDATE`);
  
  const dimensionFields = JSON.parse(dimension);
  
  // Build headers
  const headers = [];
  dimensionFields.forEach(field => {
    headers.push(formatHeaderName(field));
  });
  metrics.forEach(metric => {
    const metricInfo = reportConfig.metrics.find(m => m.value === metric);
    headers.push(metricInfo ? metricInfo.value : metric);
  });
  
  // ✅ FIXED: Calculate dynamic 90-day window (not from savedConfig)
  const today = new Date();
  today.setHours(0, 0, 0, 0); // Reset to start of day for accurate comparison
  
  const windowStart = new Date(today);
  windowStart.setDate(today.getDate() - 30);
  
  const windowEnd = new Date(today);
  
  const windowStartStr = formatDate(windowStart);
  const windowEndStr = formatDate(windowEnd);
  
  Logger.log(`   ✅ Dynamic Rolling Window: ${windowStartStr} → ${windowEndStr} (last 30 days)`);
  Logger.log(`   📌 Keep data OLDER than ${windowStartStr}, remove & refresh last 30 days`);
  
  // ⚡ If sheet is empty or has only headers, do initial write
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    Logger.log('   Sheet is empty, doing initial write');
    
    // ✅ SELECTIVE CLEAR: Only clear columns for new data
    clearSheetColumns(sheet, headers.length);
    
    // Write headers
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    const idFields = ['campaign_id', 'item_group_id', 'item_id', 'room_id', 'identity_id', 'advertiser_id'];
    const datetimeFields = ['live_launched_time', 'schedule_start_time', 'schedule_end_time'];
    
    const rows = newData.map(item => {
      const row = [];
      dimensionFields.forEach(field => {
        const value = item.dimensions[field] || '';
        if (idFields.includes(field) && value) {
          row.push("'" + value);
        } else {
          row.push(value);
        }
      });
      metrics.forEach(metric => {
        let value = item.metrics[metric];
        // ✅ Convert datetime fields UTC+0 → UTC+7
        if (datetimeFields.includes(metric)) {
          value = convertUTCtoVietnam(value);
        }
        if (idFields.includes(metric) && value) {
          row.push("'" + value);
        } else {
          row.push(value || '');
        }
      });
      return row;
    });
    
    if (rows.length > 0) {
      sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
      formatIDColumns(sheet, headers, dimensionFields, metrics);
    }
    
    Logger.log(`   ✅ Initial write: ${rows.length} rows`);
    return;
  }
  
  // ⚡ Read existing data (only read data columns, not formula columns)
  const lastCol = sheet.getLastColumn();
  const dataColumns = Math.min(lastCol, headers.length); // Only read data columns
  Logger.log(`   📊 Sheet has ${lastCol} columns, reading first ${dataColumns} data columns`);
  const existingData = sheet.getRange(2, 1, lastRow - 1, dataColumns).getValues();
  
  // Find date column (usually "Date Start" or "Stat Time Day")
  const dateColumnIndex = headers.findIndex(h => 
    h.toLowerCase().includes('date start') || 
    h.toLowerCase().includes('stat time day')
  );
  
  if (dateColumnIndex === -1) {
    Logger.log('   ⚠️ No date column found, falling back to full replace');
    // Fallback: just replace all data
    // ✅ SELECTIVE CLEAR
    clearSheetColumns(sheet, headers.length);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    const idFields = ['campaign_id', 'item_group_id', 'item_id', 'room_id', 'identity_id', 'advertiser_id'];
    const datetimeFields = ['live_launched_time', 'schedule_start_time', 'schedule_end_time']; // ← THÊM DÒNG NÀY
    const rows = newData.map(item => {
      const row = [];
      dimensionFields.forEach(field => {
        const value = item.dimensions[field] || '';
        if (idFields.includes(field) && value) {
          row.push("'" + value);
        } else {
          row.push(value);
        }
      });
      metrics.forEach(metric => {
      let value = item.metrics[metric];
      // ✅ Convert datetime fields UTC+0 → UTC+7
      if (datetimeFields.includes(metric)) {
        value = convertUTCtoVietnam(value);
      }
      if (idFields.includes(metric) && value) {
        row.push("'" + value);
      } else {
        row.push(value || '');
      }
    });
      return row;
    });
    if (rows.length > 0) {
      sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
      formatIDColumns(sheet, headers, dimensionFields, metrics);
    }
    return;
  }
  
  // ⚡ Filter data: KEEP old data (outside 90-day window)
  const dataToKeep = [];
  const dataToRemove = [];
  
  existingData.forEach((rowArray, index) => {
    const dateValue = rowArray[dateColumnIndex];
    let rowDate;
    
    // Handle different date formats
    if (dateValue instanceof Date) {
      rowDate = dateValue;
    } else if (typeof dateValue === 'string') {
      rowDate = new Date(dateValue);
    } else {
      Logger.log(`   ⚠️ Invalid date at row ${index + 2}: ${dateValue}`);
      return;
    }
    
    // ⚡ Keep if OLDER than 90-day window
    if (rowDate < windowStart) {
      dataToKeep.push(rowArray);
    } else {
      dataToRemove.push({ rowIndex: index + 2, date: dateValue });
    }
  });
  
  Logger.log(`   📊 Data analysis:`);
  Logger.log(`      Total existing: ${existingData.length} rows`);
  Logger.log(`      ✅ KEEP (older than ${windowStartStr}): ${dataToKeep.length} rows`);
  Logger.log(`      🗑️ REMOVE (within last 90 days): ${dataToRemove.length} rows`);
  // ⚡ Safety: Trim dataToKeep to match headers length (in case of any column mismatch)
  const trimmedDataToKeep = dataToKeep.map(row => row.slice(0, headers.length));
  
  // ⚡ Convert new data to rows
  const idFields = ['item_group_id', 'campaign_id', 'room_id', 'item_id', 'identity_id', 'advertiser_id'];
  const datetimeFields = ['live_launched_time', 'schedule_start_time', 'schedule_end_time'];
  // ✅ Fields là string, không được parseFloat
  const stringFields = ['live_duration', 'live_name', 'live_status', 'campaign_name',
                        'operation_status', 'bid_type', 'schedule_type', 'product_name',
                        'product_status', 'title', 'shop_content_type',
                        'creative_delivery_status', 'tt_account_name',
                        'tt_account_authorization_type', 'currency'];
  
  const newRows = newData.map(item => {
    const row = [];
    
    // Add dimensions with ID field handling
    dimensionFields.forEach(field => {
      const value = item.dimensions[field] || '';
      if (idFields.includes(field) && value) {
        row.push("'" + value);
      } else {
        row.push(value);
      }
    });
    
    // Add metrics with ID field handling
    metrics.forEach(metric => {
      let value = item.metrics[metric];
      // ✅ Convert datetime fields UTC+0 → UTC+7
      if (datetimeFields.includes(metric)) {
        value = convertUTCtoVietnam(value);
      }
      if (idFields.includes(metric) && value) {
        row.push("'" + value);
      } else if (datetimeFields.includes(metric) || stringFields.includes(metric)) {
        // ✅ String/datetime fields: push thẳng, KHÔNG parseFloat
        row.push(value || '');
      } else if (value !== undefined && value !== null) {
        // Numeric fields: vẫn dùng parseFloat bình thường
        const numValue = parseFloat(value);
        row.push(isNaN(numValue) ? value : numValue);
      } else {
        row.push('');
      }
    });
    
    return row;
  });

  Logger.log(`      ⬇️ NEW (refreshing last 30 days): ${newRows.length} rows`);
  
  // ⚡ CLEAR and REWRITE sheet (selective clear)
  clearSheetColumns(sheet, headers.length);
  
  // Write headers
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  
  // Combine OLD and NEW data
  let allRows = [];
  if (trimmedDataToKeep.length > 0) allRows = allRows.concat(trimmedDataToKeep);
  if (newRows.length > 0) allRows = allRows.concat(newRows);
  
  // ✅ SORT DATA ASC BY "STAT TIME DAY" OR "DATE START"
  if (dateColumnIndex !== -1 && allRows.length > 0) {
    allRows.sort((a, b) => {
      let valA = a[dateColumnIndex];
      let valB = b[dateColumnIndex];
      
      let timeA = (valA instanceof Date) ? valA.getTime() : new Date(valA).getTime();
      let timeB = (valB instanceof Date) ? valB.getTime() : new Date(valB).getTime();
      
      if (isNaN(timeA)) return 1;
      if (isNaN(timeB)) return -1;
      
      return timeA - timeB;
    });
    Logger.log(`   ✅ Sorted ${allRows.length} total rows ascending by date column (index: ${dateColumnIndex})`);
  }
  
  // Write Combined & Sorted data
  if (allRows.length > 0) {
    sheet.getRange(2, 1, allRows.length, headers.length).setValues(allRows);
    Logger.log(`   ✅ Wrote ${allRows.length} combined & sorted rows`);
    
    // ✅ Format ID columns after writing
    formatIDColumns(sheet, headers, dimensionFields, metrics);
  }
  
  Logger.log(`   📊 Final sheet: ${dataToKeep.length + newRows.length} total rows`);
  Logger.log(`   ✅ Rolling 30-day update complete!`);
}

// ===== NEW: Clear triggers for specific sheet =====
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

// ===== NEW: Clear all triggers =====
function clearAllTriggers() {
  const ui = SpreadsheetApp.getUi();
  const result = ui.alert(
    'Clear All Schedules',
    'Are you sure you want to clear all auto-refresh schedules?',
    ui.ButtonSet.YES_NO
  );
  
  if (result !== ui.Button.YES) return;
  
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  triggers.forEach(trigger => {
    const triggerId = trigger.getUniqueId();
    props.deleteProperty('trigger_' + triggerId);
    ScriptApp.deleteTrigger(trigger);
  });
  
  ui.alert('All auto-refresh schedules cleared');
}

// ===== NEW: View all active triggers =====
function viewActiveTriggers() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  if (triggers.length === 0) {
    ui.alert('No active schedules', 'No auto-refresh schedules are currently active.', ui.ButtonSet.OK);
    return;
  }
  
  let message = '📋 Active Auto-Refresh Schedules:\n\n';
  
  triggers.forEach((trigger, index) => {
    const triggerId = trigger.getUniqueId();
    const sheetName = props.getProperty('trigger_' + triggerId) || 'Unknown';
    
    message += `${index + 1}. Sheet: ${sheetName}\n`;
    message += `   Schedule: ${trigger.getHandlerFunction()}\n`;
    message += `   Trigger ID: ${triggerId}\n\n`;
  });
  
  message += '\n✅ All schedules use Rolling 30-Day Window\n';
  message += '(Only fetches last 30 days to save API quota)';
  
  ui.alert('Active Schedules', message, ui.ButtonSet.OK);
}

// ===== NEW: Get available sheets for sidebar =====
function getAvailableSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const actualSheets = ss.getSheets().map(sheet => sheet.getName());
  
  const validSheetNames = Object.values(REPORT_CONFIGS).map(c => c.sheetName);
  return actualSheets.filter(name => validSheetNames.includes(name));
}

// ===== NEW: Setup triggers from sidebar =====
function setupTriggersFromSidebar(params) {
  const { sheetName, frequency } = params;
  const props = PropertiesService.getUserProperties();
  
  // Clear existing for this sheet
  clearTriggersForSheet(sheetName);
  
  let trigger;
  switch (frequency) {
    case '1':
      trigger = ScriptApp.newTrigger('autoRefreshData')
        .timeBased()
        .everyHours(1)
        .create();
      break;
    case '2':
      trigger = ScriptApp.newTrigger('autoRefreshData')
        .timeBased()
        .everyDays(1)
        .atHour(6)
        .create();
      break;
    case '3':
      trigger = ScriptApp.newTrigger('autoRefreshData')
        .timeBased()
        .everyWeeks(1)
        .onWeekDay(ScriptApp.WeekDay.MONDAY)
        .atHour(6)
        .create();
      break;
    default:
      return {success: false, message: 'Invalid frequency'};
  }
  
  const triggerId = trigger.getUniqueId();
  props.setProperty('trigger_' + triggerId, sheetName);
  
  return {success: true, message: 'Schedule setup successful!'};
}

// ===== NEW: View active triggers from sidebar =====
function viewActiveTriggersFromSidebar() {
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  if (triggers.length === 0) {
    return {success: true, message: 'No active schedules'};
  }
  
  let message = 'Active Schedules:<br><br>';
  triggers.forEach(trigger => {
    const triggerId = trigger.getUniqueId();
    const sheetName = props.getProperty('trigger_' + triggerId) || 'Unknown';
    message += `Sheet: ${sheetName} - Schedule: ${trigger.getHandlerFunction()}<br>`;
  });
  
  return {success: true, message: message};
}

// ===== NEW: Clear all triggers from sidebar =====
function clearAllTriggersFromSidebar() {
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  triggers.forEach(trigger => {
    const triggerId = trigger.getUniqueId();
    props.deleteProperty('trigger_' + triggerId);
    ScriptApp.deleteTrigger(trigger);
  });
  
  return {success: true, message: 'All schedules cleared!'};
}

// ===== 🧪 TEST AUTO REFRESH MANUALLY =====
function testAutoRefresh() {
  try {
    Logger.clear();
    Logger.log('🧪 MANUAL TEST: Auto Refresh\n');
    
    // Prompt user to select sheet
    const ui = SpreadsheetApp.getUi();
    const props = PropertiesService.getUserProperties();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const actualSheets = ss.getSheets().map(sheet => sheet.getName());
    
    // Get sheets with saved configs
    const allKeys = props.getKeys();
    const availableSheets = [];
    
    allKeys.forEach(key => {
      if (key.startsWith('last_import_config_')) {
        const sheetName = key.replace('last_import_config_', '');
        if (actualSheets.includes(sheetName)) {
          availableSheets.push(sheetName);
        }
      }
    });
    
    if (availableSheets.length === 0) {
      ui.alert('❌ No sheets found', 
        'Please import data to at least one sheet first.',
        ui.ButtonSet.OK);
      return;
    }
    
    // Show selection dialog
    let sheetListText = 'Select sheet to test auto-refresh:\n\n';
    availableSheets.forEach((name, index) => {
      sheetListText += `${index + 1}. ${name}\n`;
    });
    sheetListText += `\nEnter number (1-${availableSheets.length}):`;
    
    const response = ui.prompt(
      '🧪 Test Auto Refresh',
      sheetListText,
      ui.ButtonSet.OK_CANCEL
    );
    
    if (response.getSelectedButton() !== ui.Button.OK) {
      Logger.log('Test cancelled by user');
      return;
    }
    
    const sheetIndex = parseInt(response.getResponseText()) - 1;
    if (isNaN(sheetIndex) || sheetIndex < 0 || sheetIndex >= availableSheets.length) {
      ui.alert('❌ Invalid selection');
      return;
    }
    
    const selectedSheet = availableSheets[sheetIndex];
    
    Logger.log(`Testing auto-refresh for: ${selectedSheet}`);
    
    // Create mock event object
    const mockEvent = {
      triggerUid: 'manual_test_' + selectedSheet
    };
    
    // Temporarily save sheet mapping for test
    props.setProperty('trigger_' + mockEvent.triggerUid, selectedSheet);
    
    // Run auto refresh
    autoRefreshData(mockEvent);
    
    // Clean up test mapping
    props.deleteProperty('trigger_' + mockEvent.triggerUid);
    
    ui.alert('✅ Test Complete', 
      'Auto-refresh test completed!\n\nCheck:\n• View → Logs for details\n• Your sheet for updated data',
      ui.ButtonSet.OK);
    
  } catch (error) {
    Logger.log('❌ Test error: ' + error.toString());
    Logger.log('Stack: ' + error.stack);
    
    SpreadsheetApp.getUi().alert('❌ Test Failed',
      'Error: ' + error.message + '\n\nCheck View → Logs for details',
      SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

// ========================================
// 📊 CONFIG SHEET MANAGEMENT
// ========================================
// Purpose: Centralized metadata tracking for all report sheets
// Primary Source: Config Sheet (UserProperties as backup)

/**
 * Wrapper function for menu - runs migration with UI feedback
 */
function runConfigMigration() {
  const ui = SpreadsheetApp.getUi();
  
  const response = ui.alert(
    '📊 Config Sheet Migration',
    'This will:\n' +
    '1. Create a new "📊 Config" sheet\n' +
    '2. Import existing configurations from UserProperties\n' +
    '3. Make Config Sheet the primary data source\n\n' +
    'Continue?',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response !== ui.Button.OK) {
    return;
  }
  
  try {
    const result = migrateExistingConfigs();
    
    if (result.success) {
      ui.alert(
        '✅ Migration Complete',
        `Successfully migrated ${result.migrated} sheet(s).\n` +
        `Skipped ${result.skipped} sheet(s) (no config found).\n\n` +
        `Check the "📊 Config" sheet to view all configurations.`,
        ui.ButtonSet.OK
      );
    } else {
      ui.alert(
        '❌ Migration Failed',
        `Error: ${result.error}\n\nCheck View → Logs for details.`,
        ui.ButtonSet.OK
      );
    }
  } catch (error) {
    ui.alert(
      '❌ Migration Failed',
      `Error: ${error.message}\n\nCheck View → Logs for details.`,
      ui.ButtonSet.OK
    );
  }
}

/**
 * Initialize or verify Config Sheet exists with proper headers
 */
function initializeConfigSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let configSheet = ss.getSheetByName('📊 Config');
  
  if (!configSheet) {
    Logger.log('Creating new Config sheet...');
    configSheet = ss.insertSheet('📊 Config', 0); // Insert as first sheet
  }
  
  // Set headers (16 columns)
  const headers = [
    'Sheet Name', 'Report Type', 'Dimension',
    'Original Start Date', 'Original End Date',
    'Last Fetch Date', 'Last Fetch Range', 'Next Fetch Range',
    'Total Records', 'Auto Refresh', 'Schedule', 'Sync Mode', 'Next Run',
    'Filters', 'Metrics', 'Status'
  ];
  
  // Check if headers already exist
  const existingHeaders = configSheet.getRange(1, 1, 1, headers.length).getValues()[0];
  const headersMatch = headers.every((h, i) => h === existingHeaders[i]);
  
  if (!headersMatch) {
    Logger.log('Setting/updating Config sheet headers...');
    configSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // Format header row
    configSheet.getRange(1, 1, 1, headers.length)
      .setBackground('#4285F4')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    
    // Freeze header
    configSheet.setFrozenRows(1);
    
    // Auto-resize columns
    for (let i = 1; i <= headers.length; i++) {
      configSheet.autoResizeColumn(i);
    }
  }
  
  return configSheet;
}

/**
 * Read configuration from Config Sheet (Primary Source)
 * @param {string} sheetName - Name of the sheet to get config for
 * @returns {Object|null} Configuration object or null if not found
 */
function getConfigFromSheet(sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const configSheet = ss.getSheetByName('📊 Config');
    
    if (!configSheet) {
      Logger.log('⚠️ Config sheet not found');
      return null;
    }
    
    const data = configSheet.getDataRange().getValues();
    if (data.length <= 1) {
      Logger.log('⚠️ Config sheet is empty');
      return null;
    }
    
    // Find row for this sheet (Column A = Sheet Name)
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === sheetName) {
        const row = data[i];
        
        // ✅ Parse JSON fields (Filters & Metrics)
        let filters = {};
        let metrics = [];
        
        try {
          // Validate Filters
          if (row[13]) {
             if (typeof row[13] === 'string' && (row[13].trim().startsWith('{') || row[13].trim().startsWith('['))) {
               filters = JSON.parse(row[13]);
             } else if (typeof row[13] === 'object') {
               filters = row[13]; // Already object (if Google Sheet parsed it?) unlikely for cell values unless script set it directly
             } else {
               // Legacy format string (e.g. "2 campaigns") -> invalid
               throw new Error("Legacy filter format detected");
             }
          }
          
          // Validate Metrics
          if (row[14]) {
             if (typeof row[14] === 'string' && row[14].trim().startsWith('[')) {
               metrics = JSON.parse(row[14]);
             } else {
               // Legacy format string (e.g. "28 metrics") -> invalid
               throw new Error("Legacy metric format detected"); 
             }
          }
          
        } catch (e) {
          Logger.log(`⚠️ Invalid/Legacy JSON in Config Sheet for ${sheetName}: ${e.message}`);
          Logger.log('   👉 Falling back to UserProperties backup');
          return null; // Force fallback to UserProperties!
        }
        
        return {
          sheetName: row[0],
          reportType: row[1],
          dimension: row[2],
          startDate: row[3],           // Original Start Date (ANCHOR)
          endDate: row[4],             // Original End Date
          lastFetchDate: row[5],
          lastFetchRange: row[6],
          nextFetchRange: row[7],       // Preview only
          totalRecords: row[8],
          autoRefresh: row[9],
          schedule: row[10],
          syncMode: row[11],
          nextRun: row[12],
          filters: filters,     // Now verified JSON object
          metrics: metrics,     // Now verified JSON array
          status: row[15]
        };
      }
    }
    
    Logger.log(`⚠️ No config found in sheet for: ${sheetName}`);
    return null;
  } catch (error) {
    Logger.log(`❌ Error reading config from sheet: ${error.toString()}`);
    return null;
  }
}

/**
 * Read configuration with fallback to UserProperties
 * @param {string} sheetName - Name of the sheet to get config for
 * @returns {Object|null} Configuration object or null if not found anywhere
 */
function getConfigWithFallback(sheetName) {
  // Try Config Sheet first (PRIMARY SOURCE)
  let config = getConfigFromSheet(sheetName);
  
  if (config) {
    Logger.log('✅ Config loaded from Config Sheet (primary source)');
    return config;
  }
  
  // Fallback to UserProperties (BACKUP)
  Logger.log('⚠️ Config not in sheet, trying UserProperties fallback...');
  const props = PropertiesService.getUserProperties();
  const configKey = 'last_import_config_' + sheetName;
  const savedConfigJson = props.getProperty(configKey);
  
  if (savedConfigJson) {
    Logger.log('✅ Config loaded from UserProperties (backup)');
    return JSON.parse(savedConfigJson);
  }
  
  Logger.log('❌ No config found in Config Sheet or UserProperties');
  return null;
}

/**
 * Update Config Sheet after fetch/refresh
 * @param {Object} params - Fetch parameters
 */
function updateConfigSheet(params) {
  try {
    initializeConfigSheet(); // Ensure sheet exists
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const configSheet = ss.getSheetByName('📊 Config');
    const sheetName = params.sheetName;
    
    // Find existing row or create new
    const data = configSheet.getDataRange().getValues();
    let rowIndex = -1;
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === sheetName) {
        rowIndex = i + 1; // 1-indexed
        break;
      }
    }
    
    if (rowIndex === -1) {
      rowIndex = configSheet.getLastRow() + 1;
    }
    
    // Get auto-refresh info
    const props = PropertiesService.getUserProperties();
    const triggers = ScriptApp.getProjectTriggers();
    let autoRefreshEnabled = '❌ Disabled';
    let schedule = '-';
    let nextRun = '-';
    
    triggers.forEach(trigger => {
      const triggerId = trigger.getUniqueId();
      const mappedSheet = props.getProperty('trigger_' + triggerId);
      
      if (mappedSheet === sheetName) {
        autoRefreshEnabled = '✅ Enabled';
        
        // Try to determine schedule type from trigger
        const handlerFunction = trigger.getHandlerFunction();
        if (handlerFunction === 'autoRefreshData') {
          // Get time-based trigger info (approximate)
          schedule = 'Time-based'; // Could enhance this
        }
      }
    });
    
    // Determine sync mode
    let syncMode = 'Rolling 30-day';
    if (params.reportType === 'product_creative' && params.dimension === '["item_id"]') {
      syncMode = 'Full Range (Accumulative)';
    }
    
    // Calculate Next Fetch Range (Preview for next run)
    const tomorrow = new Date();
    tomorrow.setDate(tomorrow.getDate() + 1);
    const tomorrowStr = formatDate(tomorrow);
    
    let nextFetchRange = '-';
    if (autoRefreshEnabled === '✅ Enabled') {
      if (syncMode === 'Full Range (Accumulative)') {
        // Creative reports: Original Start → Tomorrow
        nextFetchRange = `${params.startDate} to ${tomorrowStr}`;
      } else {
        // Rolling 30-day: Tomorrow - 30 → Tomorrow
        const thirtyDaysBeforeTomorrow = new Date(tomorrow);
        thirtyDaysBeforeTomorrow.setDate(tomorrow.getDate() - 30);
        nextFetchRange = `${formatDate(thirtyDaysBeforeTomorrow)} to ${tomorrowStr}`;
      }
    }
    
    // Get record count
    const targetSheet = ss.getSheetByName(sheetName);
    const totalRecords = targetSheet ? (targetSheet.getLastRow() - 1) : 0;
    
    // ✅ SAVE JSON DATA (Fix for "metrics.some is not a function")
    const filtersJson = params.filters ? JSON.stringify(params.filters) : '{}';
    const metricsJson = params.metrics ? JSON.stringify(params.metrics) : '[]';
    
    const row = [
      sheetName,
      params.reportType,
      params.dimension,
      params.startDate,                           // Original Start Date (ANCHOR)
      params.endDate,                             // Original End Date
      new Date().toLocaleString('en-GB'),        // Last Fetch Date
      `${params.startDate} to ${params.endDate}`, // Last Fetch Range
      nextFetchRange,                             // Next Fetch Range (PREVIEW)
      totalRecords,
      autoRefreshEnabled,
      schedule,
      syncMode,
      nextRun,
      filtersJson,     // Stores actual JSON string
      metricsJson,     // Stores actual JSON string
      '✅ OK'
    ];
    
    configSheet.getRange(rowIndex, 1, 1, row.length).setValues([row]);
    Logger.log(`✅ Config sheet updated for: ${sheetName}`);
    
    // ✅ ALSO SAVE TO UserProperties AS BACKUP
    const configKey = 'last_import_config_' + sheetName;
    props.setProperty(configKey, JSON.stringify(params));
    
  } catch (error) {
    Logger.log(`❌ Error updating config sheet: ${error.toString()}`);
  }
}

/**
 * Migrate existing configs from UserProperties to Config Sheet
 */
function migrateExistingConfigs() {
  try {
    Logger.log('\n🔄 Starting Config Migration...');
    
    const props = PropertiesService.getUserProperties();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    initializeConfigSheet();
    
    // Get all sheets
    const sheets = ss.getSheets();
    const validSheetNames = Object.values(REPORT_CONFIGS).map(c => c.sheetName);
    
    let migratedCount = 0;
    let skippedCount = 0;
    
    sheets.forEach(sheet => {
      const sheetName = sheet.getName();
      
      if (validSheetNames.includes(sheetName)) {
        const configKey = 'last_import_config_' + sheetName;
        const savedConfigJson = props.getProperty(configKey);
        
        if (savedConfigJson) {
          try {
            const savedConfig = JSON.parse(savedConfigJson);
            
            // Update config sheet with migrated data
            updateConfigSheet({
              ...savedConfig,
              sheetName: sheetName
            });
            
            Logger.log(`  ✅ Migrated: ${sheetName}`);
            migratedCount++;
          } catch (e) {
            Logger.log(`  ❌ Failed to migrate ${sheetName}: ${e.toString()}`);
            skippedCount++;
          }
        } else {
          Logger.log(`  ⚠️ No saved config for: ${sheetName}`);
          skippedCount++;
        }
      }
    });
    
    Logger.log(`\n📊 Migration Summary:`);
    Logger.log(`   ✅ Migrated: ${migratedCount} sheets`);
    Logger.log(`   ⚠️ Skipped: ${skippedCount} sheets`);
    
    return {
      success: true,
      migrated: migratedCount,
      skipped: skippedCount
    };
    
  } catch (error) {
    Logger.log(`❌ Migration error: ${error.toString()}`);
    return {
      success: false,
      error: error.toString()
    };
  }
}
