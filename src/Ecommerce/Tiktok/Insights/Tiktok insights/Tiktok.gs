// ===== CẤU HÌNH =====
const CONFIG = {
  // TikTok Business API (Profile Insights & Post Data)
  PROFILE_API_URL: 'https://business-api.tiktok.com/open_api/v1.3/business/get/',
  POST_API_URL: 'https://business-api.tiktok.com/open_api/v1.3/business/video/list/',
  BENCHMARK_API_URL: 'https://business-api.tiktok.com/open_api/v1.3/business/benchmark/',
  BUSINESS_ID: 'I9AVEAAAAAAxeJYMGgK3EBpVJn0pG_XGdqSnhY3FA6vpLgmQ6hFEZA', // ✅ Set manually (Fallback)
  BUSINESS_ACCESS_TOKEN: '', // <--- Set if different from ACCESS_TOKEN
  ACCESS_TOKEN: '261214723f50d6e26e550fd2e0c2e53d8ae0ed71', // ✅ Fallback
  TOKEN_SHEET_NAME: 'Tiktok_Insight_Refresh_Access_Token (Link)',
  PAGE_SIZE: 1000,
  BATCH_WRITE_SIZE: 5000,
  PROFILE_MAX_DAYS: 60,
  PROFILE_ROLLING_DAYS: 10, // Rolling window for auto-refresh (10 days)
  POST_PAGE_SIZE: 20
};

// ✅ TIMEOUT PROTECTION
const MAX_EXECUTION_TIME = 5 * 60 * 1000; // 5 minutes (leave 1 min buffer)
const CHECKPOINT_INTERVAL = 50; // Save progress every 50 API calls

// ===== BUSINESS CATEGORIES LIST =====
const BUSINESS_CATEGORIES = [
  'ART_AND_CRAFTS',
  'AUTOMOTIVE_AND_TRANSPORTATION',
  'BABY',
  'BEAUTY',
  'CLOTHING_AND_ACCESSORIES',
  'EDUCATION_AND_TRAINING',
  'ELECTRONICS',
  'FINANCE_AND_INVESTING',
  'FOOD_AND_BEVERAGE',
  'GAMING',
  'HEALTH_AND_WELLNESS',
  'HOME_FURNITURE_AND_APPLIANCES',
  'MACHINERY_AND_EQUIPMENT',
  'MEDIA_AND_ENTERTAINMENT',
  'PERSONAL_BLOG',
  'PETS',
  'PROFESSIONAL_SERVICES',
  'PUBLIC_ADMINISTRATION',
  'REAL_ESTATE',
  'RESTAURANTS_AND_BARS',
  'SHOPPING_AND_RETAIL',
  'SOFTWARE_AND_APPS',
  'SPORTS_FITNESS_AND_OUTDOORS',
  'TRAVEL_AND_TOURISM',
  'OTHERS'
];

// ===== ĐỊNH NGHĨA CẤU TRÚC REPORT TYPES =====
const REPORT_CONFIGS = {
  // ===== NEW: PROFILE INSIGHTS (TikTok Business API) =====
  'profile_insights': {
    name: 'Profile Daily Insights',
    apiType: 'profile', // Flag for routing to Business API
    dimensions: [
      { value: 'daily', label: 'Daily metrics by date' }
    ],
    filters: {},
    metrics: [
      { value: 'followers_count', description: 'Total followers (snapshot per day)', required: true },
      { value: 'daily_total_followers', description: 'Net follower growth (new - lost)' },
      { value: 'profile_views', description: 'Profile visits' },
      { value: 'video_views', description: 'Total video views' },
      { value: 'unique_video_views', description: 'Unique viewers (reach)' },
      { value: 'likes', description: 'Daily likes received' },
      { value: 'shares', description: 'Daily shares' },
      { value: 'comments', description: 'Daily comments' },
      { value: 'engaged_audience', description: 'Unique engaged users' },
      { value: 'audience_activity', description: 'Hourly follower activity (JSON)' },
      { value: 'following_count', description: 'Total following' },
      { value: 'videos_count', description: 'Total videos' },
      { value: 'daily_new_followers', description: 'New followers today' },
      { value: 'daily_lost_followers', description: 'Lost followers today' },
      { value: 'audience_ages', description: 'Audience age distribution (JSON)' },
      { value: 'audience_genders', description: 'Audience gender distribution (JSON)' },
      { value: 'audience_countries', description: 'Audience country distribution (JSON)' },
      { value: 'audience_cities', description: 'Audience city distribution (JSON)' }
    ]
  },
  
  // ===== NEW: POST DATA (TikTok Business API) =====
  'post_data': {
    name: 'Post Performance (All Videos)',
    apiType: 'post', // Flag for routing to Business API
    noDateRange: true, // Post API returns lifetime data, no date filter
    dimensions: [
      { value: 'lifetime', label: 'Lifetime metrics per video' }
    ],
    filters: {},
    metrics: [
      { value: 'item_id', description: 'Video/Post ID', required: true },
      { value: 'caption', description: 'Video caption text' },
      { value: 'thumbnail_url', description: 'Thumbnail image URL' },
      { value: 'create_time', description: 'Publish time (will be converted to date)' },
      { value: 'video_views', description: 'Total lifetime views' },
      { value: 'reach', description: 'Unique reach (people)' },
      { value: 'total_time_watched', description: 'Total watch time (seconds)' },
      { value: 'full_video_watched_rate', description: 'Complete view rate (0-1)' },
      { value: 'likes', description: 'Total likes' },
      { value: 'comments', description: 'Total comments' },
      { value: 'shares', description: 'Total shares' },
      { value: 'media_type', description: 'Media type (VIDEO/IMAGE)' },
      { value: 'share_url', description: 'Shareable URL' },
      { value: 'embed_url', description: 'Embeddable URL' },
      { value: 'video_duration', description: 'Video duration (seconds)' },
      { value: 'favorites', description: 'Total favorites' },
      { value: 'average_time_watched', description: 'Avg watch time' },
      { value: 'new_followers', description: 'New followers from video' },
      { value: 'profile_views', description: 'Profile views from video' },
      { value: 'video_view_retention', description: 'Retention by second (JSON)' },
      { value: 'impression_sources', description: 'Impression source breakdown (JSON)' },
      { value: 'audience_genders', description: 'Audience gender breakdown (JSON)' },
      { value: 'audience_countries', description: 'Audience country breakdown (JSON)' },
      { value: 'audience_cities', description: 'Audience city breakdown (JSON)' },
      { value: 'audience_types', description: 'Audience type breakdown (JSON)' }
    ]
  },
  
  // ===== NEW: BENCHMARK DATA (TikTok Business API) =====
  'benchmark_data': {
    name: 'Business Category Benchmarks',
    apiType: 'benchmark', // Flag for routing to Business API
    noDateRange: true, // Benchmark API doesn't use date range
    dimensions: [
      { value: 'all_categories', label: 'All business categories' }
    ],
    filters: {},
    metrics: [
      { value: 'business_category', description: 'Business category name', required: true },
      { value: 'average_likes', description: 'Average likes per video' },
      { value: 'average_comments', description: 'Average comments per video' },
      { value: 'average_shares', description: 'Average shares per video' },
      { value: 'average_video_count', description: 'Average video count per account' },
      { value: 'average_follower_count', description: 'Average follower count' },
      { value: 'average_follower_growth', description: 'Average follower growth rate' },
      { value: 'average_engagement_rate', description: 'Average engagement rate' },
      { value: 'average_video_views', description: 'Average video views per video' }
    ]
  }
};


// ===== HÀM MỞ SIDEBAR =====
function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('tiktok-panel')
    .setTitle('TikTok Insights Reports')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

// ===== HÀM LẤY REPORT CONFIGS CHO SIDEBAR =====
function getReportConfigs() {
  return REPORT_CONFIGS;
}


// ===== UTILITIES =====

// ===== TÍNH SỐ NGÀY GIỮA 2 NGÀY =====
function getDaysDifference(start, end) {
  const startDate = new Date(start);
  const endDate = new Date(end);
  return Math.floor((endDate - startDate) / (1000 * 60 * 60 * 24));
}



// ===== FORMAT DATE YYYY-MM-DD (Fixed timezone issue) =====
function formatDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

/**
 * Get maximum allowed end_date for TikTok API (T-3)
 * TikTok has 24-48 hour data latency, so we limit queries to 3 days ago
 */
function getMaxAllowedEndDate() {
  const today = new Date();
  const maxDate = new Date(today);
  maxDate.setDate(today.getDate() - 3); // T-3
  return formatDate(maxDate);
}

/**
 * Get the latest date present in the sheet
 * @param {Sheet} sheet - The sheet to check
 * @param {Integer} dateColIndex - The 0-based index of the date column
 * @return {Date|null} The latest date found, or null if empty
 */
function getLastDateInSheet(sheet, dateColIndex = 0) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;
  
  // Read date column
  // Read in batches if too large, but for now reading whole col is likely fine for < 10k rows
  const values = sheet.getRange(2, dateColIndex + 1, lastRow - 1, 1).getValues();
  
  let maxDate = null;
  
  for (let i = 0; i < values.length; i++) {
    const val = values[i][0];
    if (val) {
      const d = new Date(val);
      if (!isNaN(d.getTime())) {
        if (!maxDate || d > maxDate) {
          maxDate = d;
        }
      }
    }
  }
  
  return maxDate;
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


/**
 * Lấy Access Token và Business ID (open_id) mới nhất từ sheet "Tiktok_Insight_Refresh_Access_Token (Link)"
 * Ưu tiên dòng có giá trị expires_in (Cột D) lớn nhất.
 */
function getLatestTokenFromSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.TOKEN_SHEET_NAME);
    
    if (!sheet) {
      Logger.log(`⚠️ Không tìm thấy sheet "${CONFIG.TOKEN_SHEET_NAME}". Sử dụng giá trị mặc định.`);
      return null;
    }
    
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      Logger.log(`⚠️ Sheet "${CONFIG.TOKEN_SHEET_NAME}" không có dữ liệu. Sử dụng giá trị mặc định.`);
      return null;
    }
    
    // Header mapping:
    // Cột C (index 2): access_token
    // Cột D (index 3): expires_in
    // Cột F (index 5): open_id (dùng làm business_id)
    
    let latestRow = null;
    let maxTimestamp = 0;
    
    // Bỏ qua dòng tiêu đề
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const timestampVN = row[0]; // Cột A: timestamp_vn
      const accessToken = row[2]; // Cột C: access_token
      
      // Chuyển timestamp sang số để so sánh (hỗ trợ cả Date object hoặc chuỗi regex-able)
      if (accessToken && timestampVN) {
        const timeVal = timestampVN instanceof Date ? timestampVN.getTime() : new Date(timestampVN).getTime();
        
        if (!isNaN(timeVal) && timeVal > maxTimestamp) {
          maxTimestamp = timeVal;
          latestRow = row;
        }
      }
    }
    
    if (latestRow) {
      Logger.log(`✅ Đã lấy token từ sheet: ...${latestRow[2].substring(latestRow[2].length - 5)} (Timestamp: ${latestRow[0]})`);
      return {
        accessToken: latestRow[2],
        businessId: latestRow[5]
      };
    }
  } catch (e) {
    Logger.log(`❌ Lỗi khi lấy token từ sheet: ${e.message}`);
  }
  
  return null;
}


// ===== CALL TIKTOK BUSINESS API =====
// (Business API functions are below)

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


// Menu items are handled in onOpen() below

// ===== TẠO MENU =====
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('📊 TikTok Insights')
    .addItem('🚀 Open Reports Panel', 'showSidebar')
    .addSeparator()
    .addItem('🔑 Set Business ID (open_id)', 'getBusinessId')
    .addToUi();
}


// =============================================================================
// ===== TIKTOK BUSINESS API - PROFILE INSIGHTS & POST DATA ===================
// =============================================================================

/**
 * Set business_id (open_id) via UI prompt
 * The open_id is returned during OAuth token exchange when you first obtained your access token
 * 
 * If you don't have your open_id, check:
 * 1. The response from TikTok when you exchanged auth code for access token
 * 2. Your TikTok for Developers app dashboard
 * 3. Or ask user to re-authorize and capture the response
 */
/**
 * Get or manually set business_id (open_id)
 */
function getBusinessId() {
  const ui = SpreadsheetApp.getUi();
  const currentId = getStoredBusinessId();
  
  const promptResponse = ui.prompt('TikTok Business ID',
    'Current ID: ' + (currentId || 'Not set') + '\n\n' +
    'If you need to update it, paste your new open_id below:',
    ui.ButtonSet.OK_CANCEL);
  
  if (promptResponse.getSelectedButton() === ui.Button.OK) {
    const newId = promptResponse.getResponseText().trim();
    if (newId) {
      PropertiesService.getScriptProperties().setProperty('TIKTOK_BUSINESS_ID', newId);
      ui.alert('✅ Business ID updated successfully!');
      return newId;
    }
  }
  
  return currentId;
}


/**
 * Get the business_id from Script Properties or CONFIG
 */
function getStoredBusinessId() {
  // First check Script Properties
  const props = PropertiesService.getScriptProperties();
  const storedId = props.getProperty('TIKTOK_BUSINESS_ID');
  
  if (storedId && storedId.length > 0) {
    return storedId;
  }
  
  // Fallback to CONFIG
  return CONFIG.BUSINESS_ID || null;
}

/**
 * Fetch Profile Insights from TikTok Business API
 * Returns daily metrics for the account
 */
function fetchProfileInsights(startDate, endDate, fields) {
  // Lấy thông tin từ sheet (nếu có)
  const sheetToken = getLatestTokenFromSheet();
  
  const accessToken = sheetToken ? sheetToken.accessToken : (CONFIG.BUSINESS_ACCESS_TOKEN || CONFIG.ACCESS_TOKEN);
  const businessId = (sheetToken && sheetToken.businessId) ? sheetToken.businessId : getStoredBusinessId();
  
  if (!businessId) {
    throw new Error('BUSINESS_ID not configured. Run getBusinessId() from menu to set it first.');
  }
  
  // Build fields array
  const fieldsParam = JSON.stringify(fields);
  
  const url = CONFIG.PROFILE_API_URL +
    '?business_id=' + encodeURIComponent(businessId) +
    '&start_date=' + startDate +
    '&end_date=' + endDate +
    '&fields=' + encodeURIComponent(fieldsParam);
  
  Logger.log('Profile Insights API URL: ' + url.substring(0, 200) + '...');
  Logger.log('Fields: ' + fieldsParam);
  
  const response = UrlFetchApp.fetch(url, {
    method: 'GET',
    headers: {
      'Access-Token': accessToken
    },
    muteHttpExceptions: true
  });
  
  const result = JSON.parse(response.getContentText());
  
  if (result.code !== 0) {
    Logger.log('❌ Profile API Error: ' + result.message);
    throw new Error('Profile API Error: ' + result.message);
  }
  
  Logger.log('✅ Profile data retrieved successfully');
  return result.data;
}
// ===================================================
// POST DATA CHECKPOINT/RESUME CONSTANTS
// ===================================================
const POST_FETCH_STATE_KEY = 'TIKTOK_POST_FETCH_STATE';
const POST_FETCH_CHUNK_TIMEOUT_MS = 4 * 60 * 1000; // 4 min per chunk (leaves 2 min buffer for GAS)
const POST_FETCH_RESUME_DELAY_MS  = 5000;           // 5 sec delay between executions

/**
 * Fetch all Post Data with pagination — one chunk per execution.
 * Returns object instead of array so checkpoint state can be tracked.
 * @param {string[]} fields
 * @param {string}  [targetDateStr]  - Start Date: stop when older video found (early exit)
 * @param {string}  [endDateStr]     - End Date: use as initial cursor (skip newer videos)
 * @param {number}  [resumeCursor]   - Raw cursor number to resume from (overrides endDateStr)
 * @param {number}  [prevTotal]      - Videos collected in previous executions (for logging)
 * @param {number}  [prevPages]      - Pages processed in previous executions (for logging)
 * @returns {{ videos, lastCursor, hasMore, pagesCollected, oldestDate, newestDate }}
 */
function fetchAllPostData(fields, targetDateStr, endDateStr, resumeCursor, prevTotal, prevPages) {
  const sheetToken = getLatestTokenFromSheet();
  const accessToken = sheetToken ? sheetToken.accessToken : (CONFIG.BUSINESS_ACCESS_TOKEN || CONFIG.ACCESS_TOKEN);
  const businessId = (sheetToken && sheetToken.businessId) ? sheetToken.businessId : getStoredBusinessId();

  if (!businessId) {
    throw new Error('BUSINESS_ID not configured. Run getBusinessId() from menu to set it first.');
  }

  let chunkVideos = [];
  let hasMore = true;
  let pageCount = 0;
  let consecutiveErrors = 0;
  const MAX_RETRIES = 3;
  const MAX_CONSECUTIVE_EMPTY = 20;
  let consecutiveEmpty = 0;
  const _startTime = new Date();
  const _prevTotal = prevTotal || 0;
  const _prevPages = prevPages || 0;

  // ===== Early Exit boundary (Start Date) =====
  let targetDate = null;
  if (targetDateStr) {
    targetDate = new Date(targetDateStr);
    targetDate.setHours(0, 0, 0, 0);
  }

  // ===== Starting Cursor: resumeCursor > endDateStr > null (current time) =====
  let cursor = null;
  if (resumeCursor) {
    cursor = resumeCursor; // Exact cursor from previous chunk
  } else if (endDateStr) {
    const endDateObj = new Date(endDateStr);
    endDateObj.setHours(23, 59, 59, 999);
    cursor = endDateObj.getTime();
  }

  if (!fields.includes('item_id')) {
    fields = ['item_id', ...fields];
  }
  const fieldsParam = JSON.stringify(fields);

  const isResume = !!resumeCursor;
  Logger.log('\n--- Fetching Post Data (Paginated) ---');
  if (isResume) {
    Logger.log(`▶️ RESUME from cursor ${cursor} | Previously: ${_prevTotal} videos / ${_prevPages} pages`);
  } else {
    Logger.log(`🚀 FRESH FETCH | Date Range: ${targetDateStr || 'ALL'} → ${endDateStr || 'NOW'}`);
  }
  if (targetDate) {
    Logger.log(`🛑 Early Exit threshold: ${targetDate.toISOString().split('T')[0]}`);
  }
  Logger.log('');

  while (hasMore) {
    // CHUNK TIMEOUT: Stop at 4 min to allow state save before GAS kills us
    const elapsed = new Date() - _startTime;
    if (elapsed > POST_FETCH_CHUNK_TIMEOUT_MS) {
      Logger.log(`⏸️ CHECKPOINT: Elapsed ${Math.round(elapsed/1000)}s ≥ ${POST_FETCH_CHUNK_TIMEOUT_MS/1000}s chunk limit.`);
      Logger.log(`   This chunk: ${chunkVideos.length} videos / ${pageCount} pages. Saving state for next execution...`);
      // hasMore stays true — caller will save cursor and chain next execution
      break;
    }

    pageCount++;
    let url = CONFIG.POST_API_URL +
      '?business_id=' + encodeURIComponent(businessId) +
      '&fields=' + encodeURIComponent(fieldsParam) +
      '&max_count=' + CONFIG.POST_PAGE_SIZE;
    if (cursor) url += '&cursor=' + cursor;

    if (pageCount === 1) {
      Logger.log('🔗 Page 1 URL: ' + url.substring(0, 250) + '...');
    }

    let result = null;
    let retryCount = 0;
    while (retryCount <= MAX_RETRIES) {
      try {
        const response = UrlFetchApp.fetch(url, {
          method: 'GET',
          headers: { 'Access-Token': accessToken },
          muteHttpExceptions: true
        });
        result = JSON.parse(response.getContentText());
        if (result.code === 0) { consecutiveErrors = 0; break; }
        retryCount++; consecutiveErrors++;
        Logger.log(`⚠️ API Error (attempt ${retryCount}/${MAX_RETRIES}): ${result.message}`);
        if (retryCount <= MAX_RETRIES) Utilities.sleep(1000 * Math.pow(2, retryCount));
      } catch (e) {
        retryCount++; consecutiveErrors++;
        Logger.log(`⚠️ Network Error (attempt ${retryCount}/${MAX_RETRIES}): ${e.message}`);
        if (retryCount <= MAX_RETRIES) Utilities.sleep(1000 * Math.pow(2, retryCount));
      }
    }

    if (!result || result.code !== 0) {
      if (chunkVideos.length > 0) {
        Logger.log(`⚠️ API failed after retries. Stopping with ${chunkVideos.length} videos this chunk.`);
        hasMore = false; break;
      } else {
        throw new Error('Post API Error: ' + (result ? result.message : 'Network error after retries'));
      }
    }

    const data = result.data || {};
    const videos = data.videos || [];
    const nextCursor = data.cursor;

    // Page summary log
    let oldestOnPage = null, newestOnPage = null;
    if (videos.length > 0) {
      const times = videos.filter(v => v.create_time).map(v => parseInt(v.create_time) * 1000);
      if (times.length) {
        oldestOnPage = new Date(Math.min(...times)).toISOString().split('T')[0];
        newestOnPage = new Date(Math.max(...times)).toISOString().split('T')[0];
      }
    }
    const dateRangeStr = (oldestOnPage && newestOnPage) ? `[${oldestOnPage} → ${newestOnPage}]` : '[no dates]';
    const globalTotal = _prevTotal + chunkVideos.length + videos.length;
    const globalPage  = _prevPages + pageCount;
    Logger.log(`  📄 Page ${globalPage} (chunk#${pageCount}): ${videos.length} videos ${dateRangeStr} | Total: ${globalTotal} | ${Math.round(elapsed/1000)}s`);

    // Early exit check
    let shouldExit = false;
    if (targetDate && videos.length > 0) {
      for (const v of videos) {
        if (v.create_time) {
          const d = new Date(parseInt(v.create_time) * 1000);
          d.setHours(0,0,0,0);
          if (d < targetDate) {
            Logger.log(`  🛑 EARLY EXIT: Video ${d.toISOString().split('T')[0]} < threshold ${targetDate.toISOString().split('T')[0]}`);
            shouldExit = true; break;
          }
        }
      }
    }

    chunkVideos = chunkVideos.concat(videos);
    cursor = nextCursor;

    if (shouldExit) { hasMore = false; }
    else { hasMore = data.has_more === true; }

    if (videos.length === 0) {
      consecutiveEmpty++;
      if (consecutiveEmpty >= MAX_CONSECUTIVE_EMPTY) {
        Logger.log(`⚠️ ${MAX_CONSECUTIVE_EMPTY} consecutive empty pages. Stopping.`);
        hasMore = false; break;
      }
    } else {
      consecutiveEmpty = 0;
    }

    if (hasMore) Utilities.sleep(200); // Reduced from 500ms
  }

  // Build date span summary for this chunk
  let oldestDate = null, newestDate = null;
  if (chunkVideos.length > 0) {
    const allTimes = chunkVideos.filter(v => v.create_time).map(v => parseInt(v.create_time) * 1000);
    if (allTimes.length) {
      oldestDate = new Date(Math.min(...allTimes)).toISOString().split('T')[0];
      newestDate = new Date(Math.max(...allTimes)).toISOString().split('T')[0];
    }
  }

  const totalElapsed = Math.round((new Date() - _startTime) / 1000);
  Logger.log('');
  Logger.log(`📊 Chunk complete: ${chunkVideos.length} videos / ${pageCount} pages / ${totalElapsed}s | hasMore=${hasMore}`);
  if (oldestDate) Logger.log(`📅 Chunk date span: ${oldestDate} → ${newestDate}`);
  Logger.log(`📅 Last cursor: ${cursor}`);
  Logger.log('');

  return { videos: chunkVideos, lastCursor: cursor, hasMore, pagesCollected: pageCount, oldestDate, newestDate };
}

// ===================================================
// CHECKPOINT/RESUME WORKER FOR POST DATA
// ===================================================

/**
 * Continuation worker: resumes a multi-chunk Post Data fetch.
 * Triggered by schedulePostFetchContinuation_() via one-shot trigger.
 */
function continuePostDataFetch_() {
  const props = PropertiesService.getScriptProperties();

  // Cleanup this trigger first
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'continuePostDataFetch_') ScriptApp.deleteTrigger(t);
  });

  const stateJson = props.getProperty(POST_FETCH_STATE_KEY);
  if (!stateJson) {
    Logger.log('[PostFetch Worker] No state found. Aborting.');
    return;
  }

  let state;
  try { state = JSON.parse(stateJson); }
  catch (e) {
    Logger.log(`[PostFetch Worker] ❌ Invalid state JSON: ${e.message}`);
    props.deleteProperty(POST_FETCH_STATE_KEY);
    return;
  }

  // Stale protection: abort if state is older than 2 hours
  if (Date.now() - (state.startedAt || 0) > 2 * 60 * 60 * 1000) {
    Logger.log('[PostFetch Worker] ⚠️ State is stale (> 2h). Aborting.');
    props.deleteProperty(POST_FETCH_STATE_KEY);
    return;
  }

  const { sheetName, metrics, updateMode, targetDateStr, resumeCursor, totalVideos, totalPages, oldestSeen } = state;
  Logger.log(`[PostFetch Worker] ▶️ Resuming post fetch for "${sheetName}"`);
  Logger.log(`[PostFetch Worker] Progress: ${totalVideos} videos collected, ${totalPages} pages, cursor=${resumeCursor}`);

  // Fetch next chunk
  let fetchResult;
  try {
    fetchResult = fetchAllPostData(metrics, targetDateStr, null, resumeCursor, totalVideos, totalPages);
  } catch (e) {
    Logger.log(`[PostFetch Worker] ❌ Fetch error: ${e.message}`);
    props.deleteProperty(POST_FETCH_STATE_KEY);
    return;
  }

  const { videos, lastCursor, hasMore, pagesCollected, oldestDate, newestDate } = fetchResult;

  // Get or create sheet, then APPEND new rows
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    Logger.log(`[PostFetch Worker] ❌ Sheet "${sheetName}" not found.`);
    props.deleteProperty(POST_FETCH_STATE_KEY);
    return;
  }

  if (videos.length > 0) {
    const processedChunk = processPostData(videos, metrics);
    const syncMode = state.syncMode || 'full'; // 'rolling' or 'full'

    if (syncMode === 'rolling') {
      // MODE A (rolling): Upsert — remove rows in fetched date range, then append new
      const chunkTimes = videos.filter(v => v.create_time).map(v => parseInt(v.create_time) * 1000);
      if (chunkTimes.length > 0) {
        const minDate = new Date(Math.min(...chunkTimes));
        const maxDate = new Date(Math.max(...chunkTimes));
        upsertPostDataByRange_(sheet, processedChunk, metrics, minDate, maxDate);

        // Also upsert sub-sheets
        const complexMetrics = ['audience_genders','audience_countries','audience_cities','video_view_retention','impression_sources','audience_types'];
        const toExpand = complexMetrics.filter(m => metrics.includes(m));
        if (toExpand.length > 0) {
          upsertPostSubSheetsByRange_(sheetName, toExpand, processedChunk, videos, minDate, maxDate);
        }
      }
      Logger.log(`[PostFetch Worker] 🔄 Rolling upsert: ${processedChunk.length} rows for chunk`);
    } else {
      // MODE B (full): Plain append — simple sequential write
      const lastCol = sheet.getLastColumn();
      const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String);

      const newRows = processedChunk.map(item =>
        headers.map(h => {
          const v = item[h];
          if (h === 'item_id' && v) return "'" + v;
          return v ?? '';
        })
      );

      const appendStart = sheet.getLastRow() + 1;
      sheet.getRange(appendStart, 1, newRows.length, headers.length).setValues(newRows);
      Logger.log(`[PostFetch Worker] ➕ Appended ${newRows.length} rows starting at row ${appendStart}`);
    } // end else (full mode)
  } // end if (videos.length > 0)

  const newTotalVideos = totalVideos + videos.length;

  const newTotalPages  = totalPages  + pagesCollected;
  const newOldest = (oldestDate && (!oldestSeen || oldestDate < oldestSeen)) ? oldestDate : (oldestSeen || newestDate);

  Logger.log(`[PostFetch Worker] 📊 Running total: ${newTotalVideos} videos | ${newTotalPages} pages`);

  if (hasMore && lastCursor) {
    // Save updated state and schedule next chunk
    const newState = { ...state, resumeCursor: lastCursor, totalVideos: newTotalVideos, totalPages: newTotalPages, oldestSeen: newOldest };
    props.setProperty(POST_FETCH_STATE_KEY, JSON.stringify(newState));
    Logger.log(`[PostFetch Worker] ⏸️ Checkpoint saved. Scheduling next chunk in ${POST_FETCH_RESUME_DELAY_MS}ms...`);

    ScriptApp.newTrigger('continuePostDataFetch_').timeBased().after(POST_FETCH_RESUME_DELAY_MS).create();

  } else {
    // All done — finalize
    Logger.log(`[PostFetch Worker] ✅ COMPLETE! Total: ${newTotalVideos} videos | ${newTotalPages} pages`);
    Logger.log(`[PostFetch Worker] 📅 Overall date span: ${newOldest} → ${state.newestStart}`);

    props.deleteProperty(POST_FETCH_STATE_KEY);

    // Final sort of the whole sheet by create_time
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const lastCol = sheet.getLastColumn();
      const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
      const createTimeIdx = headers.indexOf('create_time') + 1;
      if (createTimeIdx > 0) {
        sheet.getRange(2, 1, lastRow - 1, lastCol).sort([{ column: createTimeIdx, ascending: true }]);
        Logger.log(`[PostFetch Worker] 🔄 Sheet sorted by create_time (ASC)`);
      }
    }

    // Schedule sub-sheet expansion
    const complexMetrics = ['audience_genders','audience_countries','audience_cities','video_view_retention','impression_sources','audience_types'];
    const toExpand = complexMetrics.filter(m => metrics.includes(m));
    if (toExpand.length > 0) {
      scheduleSubSheetExpansion_(sheetName, 'post_data', toExpand, updateMode === 'auto_refresh');
    }

    // Write final execution log
    try {
      writeTikTokExecutionLog({
        timestamp: new Date(),
        status: 'Success',
        report_type: 'post_data',
        action_type: updateMode === 'auto_refresh' ? 'Auto-Sync' : 'Manual',
        sheet_name: sheetName,
        date_range_start: newOldest || 'N/A',
        date_range_end: state.newestStart || 'N/A',
        records_fetched: newTotalVideos,
        execution_time_seconds: Math.round((Date.now() - state.startedAt) / 1000),
        errors_count: 0,
        error_details: `Completed in ${newTotalPages} pages across multiple executions`,
        execution_id: state.executionId
      });
    } catch (e) {
      Logger.log(`[PostFetch Worker] ⚠️ Could not write execution log: ${e.message}`);
    }
  }
}

/**
 * Schedule a one-shot trigger to continue a post data fetch.
 */
function schedulePostFetchContinuation_(state) {
  // Clean up any stale continuation triggers
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'continuePostDataFetch_') ScriptApp.deleteTrigger(t);
  });

  PropertiesService.getScriptProperties().setProperty(POST_FETCH_STATE_KEY, JSON.stringify(state));

  ScriptApp.newTrigger('continuePostDataFetch_')
    .timeBased()
    .after(POST_FETCH_RESUME_DELAY_MS)
    .create();

  Logger.log(`⏸️ CHECKPOINT SAVED: ${state.totalVideos} videos, cursor=${state.resumeCursor}. Next chunk in ${POST_FETCH_RESUME_DELAY_MS}ms.`);
}




/**
 * Fetch Benchmark Data for all business categories
 * Returns array of benchmark data for each category
 */
function fetchAllBenchmarkData() {
  // Lấy thông tin từ sheet (nếu có)
  const sheetToken = getLatestTokenFromSheet();
  
  const accessToken = sheetToken ? sheetToken.accessToken : (CONFIG.BUSINESS_ACCESS_TOKEN || CONFIG.ACCESS_TOKEN);
  const businessId = (sheetToken && sheetToken.businessId) ? sheetToken.businessId : getStoredBusinessId();
  
  if (!businessId) {
    throw new Error('BUSINESS_ID not configured. Run getBusinessId() from menu to set it first.');
  }
  
  const allBenchmarks = [];
  const totalCategories = BUSINESS_CATEGORIES.length;
  
  Logger.log(`Fetching benchmark data for ${totalCategories} categories...`);
  
  BUSINESS_CATEGORIES.forEach((category, index) => {
    try {
      const url = CONFIG.BENCHMARK_API_URL +
        '?business_id=' + encodeURIComponent(businessId) +
        '&business_category=' + encodeURIComponent(category);
      
      if (index === 0) {
        Logger.log('Benchmark API URL: ' + url.substring(0, 200) + '...');
      }
      
      const response = UrlFetchApp.fetch(url, {
        method: 'GET',
        headers: {
          'Access-Token': accessToken
        },
        muteHttpExceptions: true
      });
      
      const result = JSON.parse(response.getContentText());
      
      if (result.code !== 0) {
        Logger.log(`⚠️ Benchmark API Error for ${category}: ${result.message}`);
        // Continue with next category instead of throwing
        return;
      }
      
      if (result.data) {
        allBenchmarks.push(result.data);
        Logger.log(`  Category ${index + 1}/${totalCategories}: ${category} - ✅`);
      }
      
      // Rate limiting - wait 200ms between requests
      if (index < totalCategories - 1) {
        Utilities.sleep(200);
      }
      
    } catch (error) {
      Logger.log(`❌ Error fetching benchmark for ${category}: ${error.message}`);
      // Continue with next category
    }
  });
  
  Logger.log(`✅ Fetched benchmark data for ${allBenchmarks.length}/${totalCategories} categories`);
  return allBenchmarks;
}

/**
 * Process Benchmark Data into rows for sheet
 */
function processBenchmarkData(benchmarkDataArray, requestedMetrics) {
  return benchmarkDataArray.map(benchmark => {
    const row = {};
    
    requestedMetrics.forEach(metric => {
      row[metric] = benchmark[metric] ?? '';
    });
    
    return row;
  });
}

/**
 * Process Profile Insights data into rows for sheet
 */
function processProfileData(profileData, requestedMetrics) {
  const rows = [];
  
  // Get daily metrics from metrics[] array
  if (profileData.metrics && Array.isArray(profileData.metrics)) {
    profileData.metrics.forEach(dayData => {
      const row = { date: dayData.date };
      
      requestedMetrics.forEach(metric => {
        const complexMetrics = [
          'audience_activity', 
          'audience_ages', 
          'audience_genders', 
          'audience_countries', 
          'audience_cities'
        ];
        
        if (complexMetrics.includes(metric)) {
          // Stringify complex data from top level or day data
          let complexData = dayData[metric] || profileData[metric] || [];
          row[metric] = JSON.stringify(complexData);
        } else if (metric === 'engaged_audience') {
          // This is at top level, not in daily metrics
          row[metric] = profileData.engaged_audience || 0;
        } else {
          // Get from daily data, fallback to top level
          row[metric] = dayData[metric] ?? profileData[metric] ?? '';
        }
      });
      
      rows.push(row);
    });
  }
  
  Logger.log(`Processed ${rows.length} profile data rows`);
  return rows;
}

/**
 * Process Post Data into rows for sheet
 */
function processPostData(videos, requestedMetrics) {
  return videos.map(video => {
    const row = {};
    
    requestedMetrics.forEach(metric => {
      let value = video[metric];
      
      const complexMetrics = [
        'engagement_likes',
        'video_view_retention',
        'impression_sources',
        'audience_genders',
        'audience_countries',
        'audience_cities',
        'audience_types'
      ];
      
      // Special handling for different field types
      if (metric === 'create_time' && value) {
        // Convert epoch (seconds) to readable date
        value = new Date(parseInt(value) * 1000).toISOString().split('T')[0];
      } else if (complexMetrics.includes(metric)) {
        // Stringify complex data (arrays/objects)
        value = Array.isArray(value) || (value && typeof value === 'object') ? JSON.stringify(value) : (value || '[]');
      } else if (metric === 'thumbnail_url' || metric === 'caption') {
        // Keep as-is
        value = value || '';
      }
      
      row[metric] = value ?? '';
    });
    
    return row;
  });
}

/**
 * Write Profile/Post data to sheet
 */
function writeBusinessDataToSheet(sheet, data, metrics, reportType, updateMode) {
  if (!data || data.length === 0) {
    Logger.log('No data to write');
    return;
  }
  
  const isAutoRefresh = updateMode === 'auto_refresh';
  
  // ===== INCREMENTAL / ROLLING WINDOW LOGIC FOR PROFILE INSIGHTS & POST DATA =====
  if (isAutoRefresh && reportType === 'post_data') {
    // post_data: chỉ upsert rows trong date range vừa fetch, giữ nguyên data cũ hơn
    if (data.length > 0) {
      const times = data
        .map(item => new Date(item.create_time).getTime())
        .filter(t => !isNaN(t));
      if (times.length > 0) {
        const minDate = new Date(Math.min(...times));
        const maxDate = new Date(Math.max(...times));
        upsertPostDataByRange_(sheet, data, metrics, minDate, maxDate);
      }
    }
    return;
  }

  if (isAutoRefresh && reportType === 'profile_insights') {
    let fetchStartDate = null;
    if (data.length > 0) {
      fetchStartDate = new Date(data[0]['date']);
      data.forEach(item => {
        const d = new Date(item['date']);
        if (d < fetchStartDate) fetchStartDate = d;
      });
    }
    if (!fetchStartDate) fetchStartDate = new Date();
    handleIncrementalUpdate(sheet, data, metrics, reportType, fetchStartDate);
    return;
  }
  
  // Build headers
  let headers = [];
  if (reportType === 'profile_insights') {
    headers = ['date', ...metrics.filter(m => m !== 'date')];
  } else if (reportType === 'benchmark_data') {
    headers = metrics; // Benchmark doesn't have date column
  } else {
    headers = metrics;
  }
  
  // Clear existing data columns
  clearSheetColumns(sheet, headers.length);
  
  // Write headers
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  
  // Build rows
  let rows = data.map(item => {
    return headers.map(h => {
      let value = item[h];
      // Format item_id as text to prevent scientific notation
      if (h === 'item_id' && value) {
        return "'" + value;
      }
      return value ?? '';
    });
  });
  
  // ===== SORT DATA =====
  let sortIndex = -1;
  if (reportType === 'profile_insights') {
    sortIndex = headers.indexOf('date');
  } else if (reportType === 'post_data') {
    sortIndex = headers.indexOf('create_time');
  } else if (reportType === 'benchmark_data') {
    sortIndex = headers.indexOf('business_category'); // Sort by category name
  }
  
  if (sortIndex !== -1 && rows.length > 0) {
    Logger.log(`   Sorting ${rows.length} rows by ${headers[sortIndex]} (ASC)`);
    rows.sort((a, b) => {
      let valA = a[sortIndex];
      let valB = b[sortIndex];
      
      // Remove leading ' if any (for item_id, though it's likely not the sort column)
      if (typeof valA === 'string' && valA.startsWith("'")) valA = valA.substring(1);
      if (typeof valB === 'string' && valB.startsWith("'")) valB = valB.substring(1);
      
      if (valA < valB) return -1;
      if (valA > valB) return 1;
      return 0;
    });
  }
  
  // Write data
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    Logger.log(`✅ Wrote ${rows.length} rows to sheet (Sorted ASC)`);
    
    // ===== FINAL SPREADSHEET SORT Safeguard =====
    if (reportType === 'profile_insights') {
       sheet.getRange(2, 1, rows.length, headers.length).sort([{column: 1, ascending: true}]);
       Logger.log('   ✅ Spreadsheet Date sorting enforced (ASC)');
    } else if (reportType === 'post_data') {
       const createTimeIdx = headers.indexOf('create_time') + 1;
       if (createTimeIdx > 0) {
         sheet.getRange(2, 1, rows.length, headers.length).sort([{column: createTimeIdx, ascending: true}]);
       }
    }
    
    // ===== SCHEDULE SUB-SHEET EXPANSION AS DEFERRED EXECUTION =====
    // Instead of expanding inline (which causes timeout for large sheets),
    // schedule it as a separate GAS execution via one-shot trigger.
    if (reportType !== 'benchmark_data') {
      const complexMetrics = [
        'audience_activity',
        'audience_ages',
        'audience_genders',
        'audience_countries',
        'audience_cities',
        'video_view_retention',
        'impression_sources',
        'audience_types'
      ];
      const metricsToExpand = complexMetrics.filter(m => headers.includes(m));
      if (metricsToExpand.length > 0) {
        scheduleSubSheetExpansion_(sheet.getName(), reportType, metricsToExpand, false);
      }
    }
  }
  
  // Format sheet
  formatSheet(sheet);
}

/**
 * Handle Rolling Window Update for Profile Insights (10 days)
 */
/**
 * Handle Incremental Update (Smart Sync)
 * Strategy: Clear & Replace range [fetchStartDate -> End]
 */
function handleIncrementalUpdate(sheet, newData, metrics, reportType, fetchStartDate) {
  const lock = LockService.getScriptLock();
  try {
    // Wait for up to 30 seconds for other processes to finish
    lock.waitLock(30000);
    
    Logger.log(`\n🔄 INCREMENTAL UPDATE STARTING...`);
    
    // Build headers
    const headers = reportType === 'profile_insights'
    ? ['date', ...metrics.filter(m => m !== 'date')]
    : [...metrics];
    
    // Determine cutoff date (Start Date of new fetch)
    const windowStart = new Date(fetchStartDate);
    windowStart.setHours(0, 0, 0, 0);
    const windowStartStr = formatDate(windowStart);
    
    Logger.log(`   📌 Cutoff Date: ${windowStartStr}`);
    Logger.log(`   🛡️ ACTION: Keep data OLDER than ${windowStartStr}. DELETE & REPLACE from ${windowStartStr} onwards.`);
    
    // Deduplicate fresh data from API by date first
    const freshDataMap = {};
    newData.forEach(item => {
      const dateKey = reportType === 'post_data' ? item.item_id : item.date;
      if (dateKey) {
        freshDataMap[dateKey] = item;
      }
    });
    const uniqueFreshData = Object.values(freshDataMap);
    Logger.log(`   📊 Fresh data: ${newData.length} rows received, ${uniqueFreshData.length} unique dates`);

    // If sheet is empty or has only headers, do initial write
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      Logger.log('   Sheet is empty, doing initial write');
      clearSheetColumns(sheet, headers.length);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      const rows = uniqueFreshData.map(item => {
        return headers.map(h => item[h] ?? '');
      });
      
      if (rows.length > 0) {
        sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
        Logger.log(`   ✅ Initial write: ${rows.length} rows`);
      }
      formatSheet(sheet);
      return;
    }
    
    // Read existing data
    const lastCol = sheet.getLastColumn();
    const dataColumns = Math.min(lastCol, headers.length);
    Logger.log(`   📊 Sheet has ${lastCol} columns, reading first ${dataColumns} data columns`);
    const existingData = sheet.getRange(2, 1, lastRow - 1, dataColumns).getValues();
    
    // Find date column index
    const dateColumnIndex = headers.indexOf('date');
    if (dateColumnIndex === -1 || dateColumnIndex >= dataColumns) {
      Logger.log('   ⚠️ No date column found, falling back to full replace');
      clearSheetColumns(sheet, headers.length);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      const rows = uniqueFreshData.map(item => {
        return headers.map(h => item[h] ?? '');
      });
      
      if (rows.length > 0) {
        sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
      }
      formatSheet(sheet);
      return;
    }
    
    // DATA SEGREGATION: Keep OLD, Discard OVERLAPPING
    const preservedRows = [];
    const dateField = reportType === 'post_data' ? 'create_time' : 'date';
    const targetDateIndex = headers.indexOf(dateField);
    
    existingData.forEach(row => {
      const dateValue = row[targetDateIndex];
      // Keep rows with invalid/empty dates (don't lose them)
      if (!dateValue) {
        preservedRows.push(row.slice(0, headers.length));
        return;
      }
      
      const rowDate = new Date(dateValue);
      if (isNaN(rowDate.getTime())) {
        preservedRows.push(row.slice(0, headers.length));
        return;
      }
      
      rowDate.setHours(0, 0, 0, 0);
      
      // LOGIC: Only keep data STRICTLY OLDER than fetchStartDate
      if (rowDate < windowStart) {
        preservedRows.push(row.slice(0, headers.length));
      }
      // Any data >= windowStart is implicitly deleted/skipped here
    });
    
    Logger.log(`   📊 Existing: ${existingData.length} rows`);
    Logger.log(`   ✅ Keeping: ${preservedRows.length} rows (older than ${windowStartStr})`);
    
    // Build new rows from fresh unique data
    const newRows = uniqueFreshData.map(item => {
      return headers.map(h => item[h] ?? '');
    });
    
    Logger.log(`   🔄 Appending: ${newRows.length} new/refreshed rows`);
    
    // Clear and write everything back
    clearSheetColumns(sheet, headers.length);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // Write PRESERVED data
    if (preservedRows.length > 0) {
      sheet.getRange(2, 1, preservedRows.length, headers.length).setValues(preservedRows);
      Logger.log(`   ✅ Wrote ${preservedRows.length} preserved rows`);
    }
    
    // Write FRESH data
    if (newRows.length > 0) {
      const startRow = 2 + preservedRows.length;
      sheet.getRange(startRow, 1, newRows.length, headers.length).setValues(newRows);
      Logger.log(`   ✅ Wrote ${newRows.length} fresh rows`);
    }
    
    Logger.log(`   📊 Final sheet: ${preservedRows.length + newRows.length} total rows`);
    
    // ===== FINAL SORT BY DATE (ASC) =====
    const finalLastRow = sheet.getLastRow();
    if (finalLastRow > 1) {
       let sortIndex = headers.indexOf(reportType === 'post_data' ? 'create_time' : 'date') + 1;
       if (sortIndex > 0) {
         sheet.getRange(2, 1, finalLastRow - 1, headers.length).sort([{column: sortIndex, ascending: true}]);
         Logger.log(`   ✅ Table sorted by Date/create_time (ASC) using col index ${sortIndex}`);
       }
    }

    Logger.log(`   ✅ Incremental update complete!`);
    
    // ===== SCHEDULE SUB-SHEET EXPANSION AS DEFERRED EXECUTION =====
    const complexMetrics = [
      'audience_activity',
      'audience_ages',
      'audience_genders',
      'audience_countries',
      'audience_cities'
    ];
    const metricsToExpand = complexMetrics.filter(m => headers.includes(m));
    if (metricsToExpand.length > 0) {
      Logger.log(`   📅 Scheduling deferred sub-sheet expansion for ${metricsToExpand.length} metrics...`);
      scheduleSubSheetExpansion_(sheet.getName(), reportType, metricsToExpand, true);
    }
    
    formatSheet(sheet);

  } catch (e) {
    Logger.log(`❌ handleIncrementalUpdate error: ${e.toString()}`);
    throw e;
  } finally {
    // Release the lock
    lock.releaseLock();
  }
}

// ===================================================
// DEFERRED SUB-SHEET EXPANSION (Two-phase execution)
// ===================================================

const SUBSHEET_JOB_KEY = 'TIKTOK_SUBSHEET_EXPAND_JOB';
const SUBSHEET_WORKER_DELAY_MS = 5000; // 5 seconds

/**
 * Save a sub-sheet expansion job and create a one-shot trigger to run it.
 * This allows the main fetch execution to finish quickly, avoiding timeout.
 */
function scheduleSubSheetExpansion_(sheetName, reportType, metrics, isAutoRefresh) {
  const props = PropertiesService.getScriptProperties();
  
  // Save job details
  const job = { sheetName, reportType, metrics, isAutoRefresh, scheduledAt: Date.now() };
  props.setProperty(SUBSHEET_JOB_KEY, JSON.stringify(job));
  
  // Remove any existing worker triggers to avoid duplicates
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'expandSubSheetsWorker') {
      ScriptApp.deleteTrigger(t);
    }
  });
  
  // Create one-shot trigger
  ScriptApp.newTrigger('expandSubSheetsWorker')
    .timeBased()
    .after(SUBSHEET_WORKER_DELAY_MS)
    .create();
  
  Logger.log(`   ✅ Deferred sub-sheet expansion scheduled (${SUBSHEET_WORKER_DELAY_MS}ms delay). Sheet: ${sheetName}, Metrics: ${metrics.join(', ')}`);
}

/**
 * Worker: reads the main sheet and expands JSON metric columns into sub-sheets.
 * Triggered by scheduleSubSheetExpansion_ via a one-shot trigger.
 */
function expandSubSheetsWorker() {
  const props = PropertiesService.getScriptProperties();
  
  // Cleanup this trigger first
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'expandSubSheetsWorker') {
      ScriptApp.deleteTrigger(t);
    }
  });
  
  // Read job
  const jobJson = props.getProperty(SUBSHEET_JOB_KEY);
  if (!jobJson) {
    Logger.log('[SubSheet Worker] No pending job found. Exiting.');
    return;
  }
  
  let job;
  try {
    job = JSON.parse(jobJson);
  } catch (e) {
    Logger.log(`[SubSheet Worker] ❌ Invalid job JSON: ${e.message}`);
    props.deleteProperty(SUBSHEET_JOB_KEY);
    return;
  }
  
  // Stale job protection (older than 30 min)
  if (Date.now() - (job.scheduledAt || 0) > 30 * 60 * 1000) {
    Logger.log('[SubSheet Worker] ⚠️ Stale job detected (> 30 min). Aborting.');
    props.deleteProperty(SUBSHEET_JOB_KEY);
    return;
  }
  
  // Clear the job before processing (so a crash doesn't cause infinite retries)
  props.deleteProperty(SUBSHEET_JOB_KEY);
  
  const { sheetName, reportType, metrics, isAutoRefresh } = job;
  Logger.log(`[SubSheet Worker] 🔄 Expanding ${metrics.length} metrics for "${sheetName}" (${reportType}), isAutoRefresh=${isAutoRefresh}`);
  
  // Read data from the main sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) {
    Logger.log(`[SubSheet Worker] ⚠️ Sheet "${sheetName}" is empty or not found. Aborting.`);
    return;
  }
  
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const allValues = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = allValues[0].map(String);
  const dataRows = allValues.slice(1);
  
  // Reconstruct data as objects
  const data = dataRows.map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });
  
  // For auto-refresh, only pass data within the rolling window to sub-sheets
  let dataForSubSheet = data;
  if (isAutoRefresh && reportType === 'profile_insights') {
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const windowStart = new Date(today);
    windowStart.setDate(today.getDate() - CONFIG.PROFILE_ROLLING_DAYS);
    const dateField = 'date';
    dataForSubSheet = data.filter(item => {
      if (!item[dateField]) return false;
      const d = new Date(item[dateField]);
      return !isNaN(d.getTime()) && d >= windowStart;
    });
    Logger.log(`[SubSheet Worker] 🔄 Filtered to ${dataForSubSheet.length} rows within ${CONFIG.PROFILE_ROLLING_DAYS}-day rolling window`);
  }
  
  // Expand each metric
  metrics.forEach((metric, i) => {
    Logger.log(`[SubSheet Worker] 📊 Expanding metric ${i + 1}/${metrics.length}: ${metric}`);
    try {
      expandMetricToSubSheet(sheetName, metric, dataForSubSheet, reportType, isAutoRefresh);
    } catch (e) {
      Logger.log(`[SubSheet Worker] ❌ Error expanding ${metric}: ${e.message}`);
    }
  });
  
  Logger.log(`[SubSheet Worker] ✅ All ${metrics.length} metrics expanded successfully.`);
}

/**
 * Mở rộng một trường JSON phức tạp thành một sheet riêng biệt (Unpivoted)
 * @param {boolean} isAutoRefresh - Nếu true, áp dụng rolling window logic cho sub-sheet
 */
function expandMetricToSubSheet(parentSheetName, metricName, data, reportType, isAutoRefresh) {
  const lock = LockService.getScriptLock();
  try {
    // Wait for up to 30s
    lock.waitLock(30000);
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subSheetName = `${parentSheetName}_${metricName}`;
  let subSheet = ss.getSheetByName(subSheetName);
  
  if (!subSheet) {
    subSheet = ss.insertSheet(subSheetName);
  }
  
  Logger.log(`   Expanding ${metricName} to sub-sheet: ${subSheetName}${isAutoRefresh ? ' (rolling window)' : ''}`);
  
  const isVideoReport = reportType === 'post_data';
  const isDemographic = (metricName.includes('audience_') && metricName !== 'audience_activity') || 
                        metricName === 'impression_sources' || 
                        metricName === 'video_view_retention';
  
  // Build headers
  let headers = ['date', 'metric_label', 'value'];
  if (metricName === 'audience_cities') headers = ['date', 'country', 'city', 'value'];
  if (isVideoReport) headers.unshift('item_id');
  if (isDemographic) headers.push('estimated_count');
  
  // Deduplicate input data by date/id before processing
  const dedupedDataMap = {};
  data.forEach(item => {
    const key = (isVideoReport ? `${item.item_id}_` : '') + (item.date || '');
    if (key) dedupedDataMap[key] = item;
  });
  const dedupedData = Object.values(dedupedDataMap);

  // Build rows from JSON field
  const subRows = [];
  dedupedData.forEach(item => {
    const date = item.date || item.create_time || 'N/A'; // Reverted to original logic for date
    const itemId = item.item_id || 'N/A'; // Reverted to original logic for itemId
    // Use followers_count for profile, video_views for video reports
    const baseMetricValue = parseFloat(isVideoReport ? item.video_views : item.followers_count) || 0;
    
    let val = item[metricName];
    
    // Parse if it's a string
    if (typeof val === 'string') {
      try {
        val = JSON.parse(val);
      } catch (e) {
        val = [];
      }
    }
    
    // Special handling for video_view_retention (it's often an object {time: percentage})
    if (metricName === 'video_view_retention' && val && typeof val === 'object' && !Array.isArray(val)) {
      val = Object.keys(val).map(key => ({ label: key, value: val[key] }));
    }
    
    if (Array.isArray(val)) {
      val.forEach(entry => {
        let label = 'Unknown';
        let value = 0;
        
        // Mapping for different TikTok JSON structures
        switch (metricName) {
          case 'audience_ages': label = entry.age || 'Unknown'; value = entry.percentage || 0; break;
          case 'audience_genders': label = entry.gender || 'Unknown'; value = entry.percentage || 0; break;
          case 'audience_countries': label = entry.country || 'Unknown'; value = entry.percentage || 0; break;
          case 'audience_cities': label = entry.city_name || 'Unknown'; value = entry.percentage || 0; break;
          case 'audience_activity': label = entry.hour !== undefined ? entry.hour : 'Unknown'; value = entry.count || 0; break;
          case 'impression_sources': label = entry.impression_source || entry.source_type || 'Unknown'; value = entry.percentage || 0; break;
          case 'audience_types': label = entry.type || entry.audience_type || 'Unknown'; value = entry.percentage || 0; break;
          case 'video_view_retention': label = entry.second !== undefined ? entry.second : (entry.label || 'Unknown'); value = entry.percentage || entry.value || 0; break;
          default:
            label = entry.label || entry.name || entry.hour || 'Unknown';
            value = entry.value || entry.count || entry.number || 0;
        }
        
        let row = [];
        if (metricName === 'audience_cities') {
          const fullName = label;
          const firstSpace = fullName.indexOf(' ');
          const country = firstSpace !== -1 ? fullName.substring(0, firstSpace) : fullName;
          const city = firstSpace !== -1 ? fullName.substring(firstSpace + 1) : 'Other';
          row = [date, country, city, value];
        } else {
          row = [date, label, value];
        }
        
        // Add item_id if video report
        if (isVideoReport) row.unshift(itemId);
        // Add estimated count if demographic
        if (isDemographic) row.push(Math.round(value * baseMetricValue));
        
        subRows.push(row);
      });
    }
  });
  
  // ===== OPTIMIZED ROLLING WINDOW LOGIC FOR AUTO REFRESH =====
  // Strategy: Only delete rows within the rolling window, then append new rows.
  // This avoids rewriting 36K+ unchanged rows and prevents timeout.
  if (isAutoRefresh && reportType === 'profile_insights' && subSheet.getLastRow() > 1) {
    // Calculate rolling window
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const windowStart = new Date(today);
    windowStart.setDate(today.getDate() - CONFIG.PROFILE_ROLLING_DAYS);
    
    Logger.log(`   🔄 [OPTIMIZED] Rolling ${CONFIG.PROFILE_ROLLING_DAYS}-day window on sub-sheet (delete-in-window + append)`);
    
    const lastRow = subSheet.getLastRow();
    
    // Step 1: Read ONLY the date column (column 1) — minimal I/O
    const dateColumnIndex = 1; // 1-indexed for sheet operations
    const dateValues = subSheet.getRange(2, dateColumnIndex, lastRow - 1, 1).getValues();
    
    // Step 2: Find row indices within the rolling window (collect from bottom-up for safe deletion)
    const rowsToDelete = []; // Store {startRow, count} for batch deletion
    let deleteCount = 0;
    
    for (let i = dateValues.length - 1; i >= 0; i--) {
      const dateValue = dateValues[i][0];
      if (!dateValue) continue;
      
      const rowDate = new Date(dateValue);
      if (isNaN(rowDate.getTime())) continue;
      
      rowDate.setHours(0, 0, 0, 0);
      
      if (rowDate >= windowStart) {
        // This row is within the rolling window — mark for deletion
        rowsToDelete.push(i + 2); // Convert 0-indexed array to 1-indexed sheet row (+ header)
        deleteCount++;
      }
    }
    
    // Step 3: Delete rows in window (bottom-up to preserve indices)
    // Batch consecutive rows for efficiency
    if (rowsToDelete.length > 0) {
      // rowsToDelete is already in reverse order (bottom-up)
      // Group consecutive rows into batches for efficient deletion
      let batchStart = rowsToDelete[0];
      let batchCount = 1;
      
      for (let i = 1; i < rowsToDelete.length; i++) {
        if (rowsToDelete[i] === batchStart - 1) {
          // Consecutive row (going upward)
          batchStart = rowsToDelete[i];
          batchCount++;
        } else {
          // Non-consecutive — delete the current batch first
          subSheet.deleteRows(batchStart, batchCount);
          batchStart = rowsToDelete[i];
          batchCount = 1;
        }
      }
      // Delete the last batch
      subSheet.deleteRows(batchStart, batchCount);
      
      Logger.log(`   🗑️ Deleted ${deleteCount} rows in rolling window`);
    } else {
      Logger.log(`   ℹ️ No existing rows in rolling window to delete`);
    }
    
    // Step 4: Append new sub-rows at the end
    if (subRows.length > 0) {
      const newStartRow = subSheet.getLastRow() + 1;
      subSheet.getRange(newStartRow, 1, subRows.length, headers.length).setValues(subRows);
      Logger.log(`   ✅ Appended ${subRows.length} new rows (starting at row ${newStartRow})`);
      
      // Step 5: Sort by date column (only the data range)
      const finalLastRow = subSheet.getLastRow();
      if (finalLastRow > 1) {
        subSheet.getRange(2, 1, finalLastRow - 1, headers.length).sort([{column: 1, ascending: true}]);
      }
    } else {
      Logger.log(`   ℹ️ No new rows to append`);
    }
    
    Logger.log(`   📊 Sub-sheet final: ${subSheet.getLastRow() - 1} total rows`);
    
  } else {
    // Normal mode: clear and write all
    clearSheetColumns(subSheet, headers.length);
    
    if (subRows.length > 0) {
      // Write headers
      subSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      // Write data
      subSheet.getRange(2, 1, subRows.length, headers.length).setValues(subRows);
      
      // Sort sub-sheet by Date (ASC)
      subSheet.getRange(2, 1, subRows.length, headers.length).sort([{column: 1, ascending: true}]);
    }
  }
  
    const currentHeaderBg = subSheet.getRange(1, 1).getBackground();
    if (currentHeaderBg === '#ffffff' || currentHeaderBg === 'white') {
      formatSubSheet(subSheet);
    }
  } catch (e) {
    Logger.log(`❌ expandMetricToSubSheet error: ${e.toString()}`);
  } finally {
    if (lock) lock.releaseLock();
  }
}

/**
 * Format riêng cho các sub-sheet unpivoted
 */
function formatSubSheet(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  if (lastRow < 1) return;
  
  const headerRange = sheet.getRange(1, 1, 1, lastCol);
  headerRange.setBackground('#607d8b') // Grey-blue for sub-sheets
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
    
  sheet.autoResizeColumns(1, lastCol);
  sheet.setFrozenRows(1);
}

/**
 * Main handler for Business API reports (called from sidebar)
 */
function fetchBusinessDataFromSidebar(params) {
  const _fetchStartTime = new Date();
  const _executionId = Utilities.getUuid();
  try {
    Logger.clear();
    Logger.log('=== BUSINESS API DATA FETCH ===');
    Logger.log('Params: ' + JSON.stringify(params));
    
    const { reportType, startDate, endDate, metrics, sheetName, updateMode, dimension, filters } = params;
    const isAutoRefresh = updateMode === 'auto_refresh';
    
    // Validate sheet name
    if (!sheetName || sheetName.trim() === '') {
      throw new Error('Sheet name is required');
    }
    
    // Validate business_id
    const sheetTokenOrFallback = getLatestTokenFromSheet();
    const currentBusinessId = (sheetTokenOrFallback && sheetTokenOrFallback.businessId) 
      ? sheetTokenOrFallback.businessId 
      : getStoredBusinessId();

    if (!currentBusinessId) {
      throw new Error('BUSINESS_ID not configured. Please run "Get Business ID" from the TikTok Insights menu first hoặc kiểm tra sheet Token.');
    }
    
    const config = REPORT_CONFIGS[reportType];
    if (!config || !config.apiType) {
      throw new Error('Invalid report type for Business API: ' + reportType);
    }
    
    // ===== VALIDATE END_DATE (T-3 LIMIT) =====
    if (config.apiType === 'profile' && endDate && !isAutoRefresh) {
      const maxAllowedDate = getMaxAllowedEndDate();
      if (endDate > maxAllowedDate) {
        const today = formatDate(new Date());
        throw new Error(`End date cannot exceed ${maxAllowedDate} (T-3). TikTok data has 24-48 hour latency. Today is ${today}, so max allowed end date is ${maxAllowedDate}.`);
      }
    }
    
    // Get or create sheet
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      Logger.log(`✅ Created new sheet: ${sheetName}`);
    } else {
      Logger.log(`✅ Using existing sheet: ${sheetName}`);
    }
    
    let data = [];
    let processedData = [];
    
    if (config.apiType === 'profile') {
      // ===== PROFILE INSIGHTS =====
      Logger.log('\n--- Fetching Profile Insights ---');
      
      // Auto-chunk date range into 60-day windows if too large
      const daysDiff = getDaysDifference(startDate, endDate);
      
      if (daysDiff > CONFIG.PROFILE_MAX_DAYS) {
        Logger.log(`⚠️ Date range ${daysDiff + 1} days exceeds max ${CONFIG.PROFILE_MAX_DAYS}. Auto-chunking...`);
        
        // Split into multiple 60-day chunks
        let chunkStart = new Date(startDate);
        const finalEnd = new Date(endDate);
        let chunkIndex = 0;
        let allProfileData = [];
        
        while (chunkStart <= finalEnd) {
          chunkIndex++;
          let chunkEnd = new Date(chunkStart);
          chunkEnd.setDate(chunkEnd.getDate() + CONFIG.PROFILE_MAX_DAYS - 1); // 60-day window
          
          // Don't exceed final end date
          if (chunkEnd > finalEnd) {
            chunkEnd = finalEnd;
          }
          
          const chunkStartStr = formatDate(chunkStart);
          const chunkEndStr = formatDate(chunkEnd);
          const chunkDays = getDaysDifference(chunkStartStr, chunkEndStr) + 1;
          
          Logger.log(`  Chunk ${chunkIndex}: ${chunkStartStr} → ${chunkEndStr} (${chunkDays} days)`);
          
          const chunkData = fetchProfileInsights(chunkStartStr, chunkEndStr, metrics);
          const chunkProcessed = processProfileData(chunkData, metrics);
          allProfileData = allProfileData.concat(chunkProcessed);
          
          Logger.log(`  Chunk ${chunkIndex}: got ${chunkProcessed.length} rows (Total: ${allProfileData.length})`);
          
          // Move to next chunk
          chunkStart = new Date(chunkEnd);
          chunkStart.setDate(chunkStart.getDate() + 1);
          
          // Rate limit between chunks
          if (chunkStart <= finalEnd) {
            Utilities.sleep(500);
          }
        }
        
        Logger.log(`✅ All ${chunkIndex} chunks completed. Total rows: ${allProfileData.length}`);
        processedData = allProfileData;
        
      } else {
        // Single request (within 60-day limit)
        data = fetchProfileInsights(startDate, endDate, metrics);
        processedData = processProfileData(data, metrics);
      }
      
    } else if (config.apiType === 'post') {
      // ===== POST DATA (Checkpoint/Resume) =====
      Logger.log('\n--- Fetching Post Data ---');
      Logger.log(`📅 Date Range: StartDate=${startDate || 'ALL (newest→oldest)'}, EndDate=${endDate || 'NOW'}`);

      // Check if there's a pending continuation in progress for this sheet
      const existingState = PropertiesService.getScriptProperties().getProperty(POST_FETCH_STATE_KEY);
      if (existingState) {
        const parsed = JSON.parse(existingState);
        if (parsed.sheetName === sheetName) {
          // Already in progress — don't restart, just inform
          Logger.log(`⚠️ Post fetch already in progress for "${sheetName}" (${parsed.totalVideos} videos so far). Skipping duplicate fetch.`);
          // Still save config so sidebar shows it
          savePostFetchConfig_(reportType, sheetName, isAutoRefresh, startDate, endDate, parsed.totalVideos, _fetchStartTime, _executionId, 'In Progress');
          processedData = []; // Nothing new to write — worker will handle it
          // Skip writeBusinessDataToSheet entirely
          return {
            success: true,
            message: `Post data fetch already in progress for "${sheetName}". Check Executions for progress.`,
            sheetName, stats: { records: parsed.totalVideos, reportType }
          };
        }
      }

      // Fresh fetch: clear sheet first, then fetch first chunk
      const { videos, lastCursor, hasMore, pagesCollected, oldestDate, newestDate } =
        fetchAllPostData(metrics, startDate, endDate);

      processedData = processPostData(videos, metrics);
      Logger.log(`📊 First chunk: ${processedData.length} records processed`);
      if (oldestDate) Logger.log(`📅 First chunk span: ${oldestDate} → ${newestDate}`);

      // Write first chunk (clear + write)
      writeBusinessDataToSheet(sheet, processedData, metrics, reportType, updateMode);

      // If more pages remain, schedule continuation
      if (hasMore && lastCursor) {
        const fetchState = {
          sheetName,
          metrics,
          updateMode,
          targetDateStr: startDate || null,
          resumeCursor: lastCursor,
          totalVideos: processedData.length,
          totalPages: pagesCollected,
          oldestSeen: oldestDate,
          newestStart: newestDate,
          startedAt: _fetchStartTime.getTime(),
          executionId: _executionId
        };
        schedulePostFetchContinuation_(fetchState);
        // Write execution log immediately for the first chunk (status: In Progress)
        writeTikTokExecutionLog({
          timestamp: new Date(),
          status: 'In Progress',
          report_type: reportType,
          action_type: isAutoRefresh ? 'Auto-Sync' : 'Manual',
          sheet_name: sheetName,
          date_range_start: oldestDate || startDate || 'N/A',
          date_range_end: newestDate || endDate || 'N/A',
          records_fetched: processedData.length,
          execution_time_seconds: Math.round(((new Date()) - _fetchStartTime) / 1000),
          errors_count: 0,
          error_details: `Chunk 1/${pagesCollected} pages. Continuing in ${POST_FETCH_RESUME_DELAY_MS}ms...`,
          execution_id: _executionId
        });
        // Checkpoint: save config immediately so sidebar shows post_data
        savePostFetchConfig_(reportType, sheetName, isAutoRefresh, oldestDate || startDate, newestDate || endDate, processedData.length, _fetchStartTime, _executionId, 'In Progress');
        // Return early — execution log for completion written by worker
        return {
          success: true,
          message: `Post data fetch started! ${processedData.length} records in first chunk. Continuing automatically...`,
          sheetName, stats: { records: processedData.length, reportType }
        };
      }

      // All done in one chunk (small account or within 4 min)
      Logger.log(`✅ Post fetch complete in a single chunk! ${processedData.length} records.`);
      // Save config + System_Config for single-chunk completion
      savePostFetchConfig_(reportType, sheetName, isAutoRefresh, oldestDate || startDate, newestDate || endDate, processedData.length, _fetchStartTime, _executionId, 'Success');
      return {
        success: true,
        message: `Data fetched successfully! ${processedData.length} records written to "${sheetName}".`,
        sheetName, stats: { records: processedData.length, reportType }
      };
      
    } else if (config.apiType === 'benchmark') {
      // ===== BENCHMARK DATA =====
      Logger.log('\n--- Fetching Benchmark Data for All Categories ---');
      
      const benchmarks = fetchAllBenchmarkData();
      processedData = processBenchmarkData(benchmarks, metrics);
    }
    
    // Write to sheet (profile_insights and benchmark_data — post_data already written above)
    if (config.apiType !== 'post') {
      writeBusinessDataToSheet(sheet, processedData, metrics, reportType, updateMode);
    }
    
    // ✅ SAVE CONFIG for auto-refresh (only on manual import, not on auto-refresh)
    if (!isAutoRefresh) {
      const props = PropertiesService.getUserProperties();
      const configKey = 'last_import_config_' + sheetName;
      const configToSave = {
        reportType: reportType,
        startDate: startDate,
        endDate: endDate,
        dimension: dimension || (config.dimensions && config.dimensions[0] ? config.dimensions[0].value : ''),
        filters: filters || {},
        metrics: metrics,
        sheetName: sheetName
      };
      props.setProperty(configKey, JSON.stringify(configToSave));
      Logger.log(`✅ Saved config for auto-refresh: ${sheetName}`);
    }
    
    // ✅ UPSERT SYSTEM_CONFIG + WRITE EXECUTION LOG
    const _execSeconds = ((new Date()) - _fetchStartTime) / 1000;
    const _now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const _nextRange = recalcTikTokNextSyncRange({ report_type: reportType, sheet_name: sheetName });
    
    upsertTikTokConfigRow(reportType, sheetName, {
      [isAutoRefresh ? 'last_auto_sync' : 'last_manual_fetch']: _now,
      last_date_start: startDate || '',
      last_date_end: endDate || '',
      next_sync_start: _nextRange.next_sync_start,
      next_sync_end: _nextRange.next_sync_end
    });
    
    writeTikTokExecutionLog({
      timestamp: new Date(),
      status: 'Success',
      report_type: reportType,
      action_type: isAutoRefresh ? 'Auto-Sync' : 'Manual',
      sheet_name: sheetName,
      date_range_start: startDate || 'N/A',
      date_range_end: endDate || 'N/A',
      records_fetched: processedData.length,
      execution_time_seconds: Math.round(_execSeconds * 10) / 10,
      errors_count: 0,
      error_details: '',
      execution_id: _executionId
    });
    
    return {
      success: true,
      message: `Data fetched successfully! ${processedData.length} records written to "${sheetName}".`,
      sheetName: sheetName,
      stats: {
        records: processedData.length,
        reportType: reportType
      }
    };
    
  } catch (error) {
    Logger.log('❌ Error: ' + error.toString());
    Logger.log('Stack: ' + error.stack);
    
    // ✅ LOG ERROR TO EXECUTION_LOGS
    const _execSeconds = ((new Date()) - _fetchStartTime) / 1000;
    try {
      writeTikTokExecutionLog({
        timestamp: new Date(),
        status: 'Error',
        report_type: params.reportType || '',
        action_type: (params.updateMode === 'auto_refresh') ? 'Auto-Sync' : 'Manual',
        sheet_name: params.sheetName || '',
        date_range_start: params.startDate || 'N/A',
        date_range_end: params.endDate || 'N/A',
        records_fetched: 0,
        execution_time_seconds: Math.round(_execSeconds * 10) / 10,
        errors_count: 1,
        error_details: error.message || error.toString(),
        execution_id: _executionId
      });
    } catch (logErr) {
      Logger.log('⚠️ Failed to write error log: ' + logErr.toString());
    }
    
    return {
      success: false,
      message: error.message || 'Unknown error occurred. Check View → Logs for details.'
    };
  }
}

// =============================================================================
// ===== SCHEDULE AUTO REFRESH FUNCTIONS ======================================
// =============================================================================

/**
 * Get available sheets that have saved configs
 */
function getAvailableSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const actualSheets = ss.getSheets().map(sheet => sheet.getName());
  const props = PropertiesService.getUserProperties();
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
  
  return availableSheets;
}

/**
 * Clear triggers for a specific sheet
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
      Logger.log(`   Deleted trigger for sheet: ${sheetName}`);
    }
  });
}

/**
 * Setup Auto Refresh Schedule (Menu function)
 */
function setupTriggers() {
  try {
    const ui = SpreadsheetApp.getUi();
    const availableSheets = getAvailableSheets();
    
    if (availableSheets.length === 0) {
      ui.alert(
        'No Sheets Available',
        'Please import data to at least one sheet first before setting up auto-refresh.',
        ui.ButtonSet.OK
      );
      return;
    }
    
    // Show sheet selection
    let sheetListText = 'Select sheet for auto-refresh:\n\n';
    availableSheets.forEach((name, index) => {
      sheetListText += `${index + 1}. ${name}\n`;
    });
    sheetListText += `\nEnter number (1-${availableSheets.length}):`;
    
    const sheetResponse = ui.prompt(
      'Select Sheet for Auto Refresh',
      sheetListText,
      ui.ButtonSet.OK_CANCEL
    );
    
    if (sheetResponse.getSelectedButton() !== ui.Button.OK) {
      return;
    }
    
    const sheetIndex = parseInt(sheetResponse.getResponseText()) - 1;
    if (isNaN(sheetIndex) || sheetIndex < 0 || sheetIndex >= availableSheets.length) {
      ui.alert('Invalid selection');
      return;
    }
    
    const selectedSheet = availableSheets[sheetIndex];
    
    // Show frequency selection
    const frequencyResponse = ui.alert(
      'Schedule Auto Refresh for: ' + selectedSheet,
      'Select refresh frequency:\n\n' +
      '1. Hourly\n' +
      '2. Daily at 6 AM\n' +
      '3. Weekly (Monday 6 AM)',
      ui.ButtonSet.OK_CANCEL
    );
    
    if (frequencyResponse !== ui.Button.OK) {
      return;
    }
    
    const frequencyInput = ui.prompt(
      'Select Frequency',
      'Enter frequency (1=Hourly, 2=Daily, 3=Weekly):',
      ui.ButtonSet.OK_CANCEL
    );
    
    if (frequencyInput.getSelectedButton() !== ui.Button.OK) {
      return;
    }
    
    const frequency = frequencyInput.getResponseText().trim();
    
    // Clear existing triggers for this sheet
    clearTriggersForSheet(selectedSheet);
    
    const props = PropertiesService.getUserProperties();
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
      `Sheet: ${selectedSheet}\nSchedule: ${scheduleText}\n\n✅ Will refresh data automatically`,
      ui.ButtonSet.OK);
    
  } catch (e) {
    SpreadsheetApp.getUi().alert('Error', e.message, SpreadsheetApp.getUi().ButtonSet.OK);
    Logger.log('Setup trigger error: ' + e.toString());
  }
}

/**
 * Auto Refresh Data Handler (called by trigger)
 */
function autoRefreshData(e) {
  try {
    const props = PropertiesService.getUserProperties();
    
    const sheetName = getSheetNameFromTrigger(e);
    if (!sheetName) {
      Logger.log('No sheet name found for trigger');
      return;
    }
    executeRefreshForSheet(sheetName);
  } catch (error) {
    Logger.log(`❌ Trigger error: ${error.toString()}`);
  }
}

/**
 * Shared logic to execute refresh for a specific sheet
 */
function executeRefreshForSheet(sheetName) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(60000);
    
    const props = PropertiesService.getUserProperties();
    Logger.log(`\n🚀 EXECUTING REFRESH: ${sheetName}`);
    
    const configKey = 'last_import_config_' + sheetName;
    const savedConfigJson = props.getProperty(configKey);
    
    if (!savedConfigJson) {
      Logger.log(`No saved config found for ${sheetName}`);
      return { success: false, message: `No saved config for ${sheetName}` };
    }
    
    const savedConfig = JSON.parse(savedConfigJson);
    const config = REPORT_CONFIGS[savedConfig.reportType];
    
    if (!config) {
      Logger.log(`Invalid report type: ${savedConfig.reportType}`);
      return { success: false, message: `Invalid report type: ${savedConfig.reportType}` };
    }

    // ===== POST DATA: Special 2-mode auto-sync =====
    if (config.apiType === 'post') {
      const today = new Date();
      const isFirstDayOfMonth = today.getDate() === 1;

      if (isFirstDayOfMonth) {
        // ===== MODE B: Monthly Full Sync (ngày 01 mỗi tháng) =====
        Logger.log('📅 POST AUTO-SYNC — MODE B: Monthly Full Sync (day 1 of month)');
        Logger.log('   Strategy: cursor=NOW → fetch all → clear sheet → rewrite');

        lock.releaseLock(); // Release before full sync (checkpoint/resume handles its own locking)

        const fullSyncConfig = {
          reportType: savedConfig.reportType,
          dimension: savedConfig.dimension,
          filters: savedConfig.filters || {},
          metrics: savedConfig.metrics,
          sheetName: sheetName,
          updateMode: 'auto_refresh'
          // No startDate/endDate → cursor=NOW, no EARLY EXIT → fetch all
        };
        return fetchBusinessDataFromSidebar(fullSyncConfig);

      } else {
        // ===== MODE A: Rolling Sync (current year only) =====
        Logger.log('📅 POST AUTO-SYNC — MODE A: Rolling Sync (current year)');
        const result = postRollingSync_(sheetName, savedConfig);
        return result;
      }
    }
    
    // ===== OTHER REPORT TYPES =====
    let newDateStart = savedConfig.startDate;
    let newDateEnd = savedConfig.endDate;
    
    if (config.apiType === 'profile') {
      const today = new Date();
      const maxAllowedEnd = new Date(today);
      maxAllowedEnd.setDate(today.getDate() - 3);
      
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName(sheetName);
      let lastDate = null;
      if (sheet) lastDate = getLastDateInSheet(sheet, 0);
      
      if (lastDate) {
        const fetchStart = new Date(lastDate);
        fetchStart.setDate(lastDate.getDate() - 1);
        newDateStart = formatDate(fetchStart);
        newDateEnd = formatDate(maxAllowedEnd);
        if (fetchStart > maxAllowedEnd) {
          newDateStart = formatDate(maxAllowedEnd);
        }
        Logger.log(`📅 Incremental Sync: Found last date ${formatDate(lastDate)}. Fetching: ${newDateStart} → ${newDateEnd}`);
      } else {
        const fallbackStart = new Date(maxAllowedEnd);
        fallbackStart.setDate(maxAllowedEnd.getDate() - 30);
        newDateStart = formatDate(fallbackStart);
        newDateEnd = formatDate(maxAllowedEnd);
        Logger.log(`📅 Initial Sync (Empty Sheet): ${newDateStart} → ${newDateEnd}`);
      }
    } else if (!config.noDateRange) {
      Logger.log(`📅 Using original date range params: ${newDateStart} → ${newDateEnd}`);
    } else {
      Logger.log(`📅 Report type '${savedConfig.reportType}' does not use date ranges (Lifetime data)`);
      newDateStart = null;
      newDateEnd = null;
    }
    
    const refreshConfig = {
      reportType: savedConfig.reportType,
      dimension: savedConfig.dimension,
      filters: savedConfig.filters || {},
      metrics: savedConfig.metrics,
      sheetName: sheetName,
      updateMode: 'auto_refresh'
    };
    if (!config.noDateRange) {
      refreshConfig.startDate = newDateStart;
      refreshConfig.endDate = newDateEnd;
    }
    
    Logger.log('Starting refresh fetch...');
    const result = fetchBusinessDataFromSidebar(refreshConfig);
    
    if (result.success) Logger.log(`✅ Refresh completed: ${result.message}`);
    else Logger.log(`❌ Refresh failed: ${result.message}`);
    
    return result;
    
  } catch (error) {
    Logger.log(`❌ executeRefreshForSheet error: ${error.toString()}`);
    return { success: false, message: error.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e) {}
  }
}



// =============================================================================
// ===== POST AUTO-SYNC HELPERS ================================================
// =============================================================================

/**
 * Mode A: Rolling sync — fetch current-year videos, upsert into main + sub-sheets.
 * Uses checkpoint/resume so can handle large volumes across multiple executions.
 */
function postRollingSync_(sheetName, savedConfig) {
  const metrics = savedConfig.metrics;
  const currentYear = new Date().getFullYear();
  const targetDateStr = `${currentYear}-01-01`; // Dynamic: always Jan 1 of current year

  Logger.log(`[PostRollingSync] 🔄 Fetching current-year videos (>= ${targetDateStr}) for "${sheetName}"`);

  // Check for in-progress continuation (don't restart if already running)
  const existingState = PropertiesService.getScriptProperties().getProperty(POST_FETCH_STATE_KEY);
  if (existingState) {
    const parsed = JSON.parse(existingState);
    if (parsed.sheetName === sheetName && parsed.syncMode === 'rolling') {
      Logger.log(`[PostRollingSync] ⚠️ Rolling sync already in progress (${parsed.totalVideos} videos). Skipping.`);
      return { success: true, message: `Rolling sync already in progress for "${sheetName}"` };
    }
  }

  // Fetch first chunk (cursor = NOW, early exit at targetDate)
  let fetchResult;
  try {
    fetchResult = fetchAllPostData(metrics, targetDateStr, null);
  } catch (e) {
    Logger.log(`[PostRollingSync] ❌ Fetch error: ${e.message}`);
    return { success: false, message: e.message };
  }

  const { videos, lastCursor, hasMore, pagesCollected, oldestDate, newestDate } = fetchResult;
  const processedChunk = processPostData(videos, metrics);

  Logger.log(`[PostRollingSync] 📊 Chunk 1: ${processedChunk.length} records | ${oldestDate} → ${newestDate}`);

  // Get sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    return { success: false, message: `Sheet "${sheetName}" not found` };
  }

  if (processedChunk.length > 0) {
    // Compute the date range to upsert
    const chunkTimes = videos.filter(v => v.create_time).map(v => parseInt(v.create_time) * 1000);
    const minDate = chunkTimes.length ? new Date(Math.min(...chunkTimes)) : null;
    const maxDate = chunkTimes.length ? new Date(Math.max(...chunkTimes)) : null;

    if (minDate && maxDate) {
      // Upsert main sheet: delete rows in [minDate, maxDate], then append new
      upsertPostDataByRange_(sheet, processedChunk, metrics, minDate, maxDate);

      // Upsert sub-sheets
      const complexMetrics = ['audience_genders','audience_countries','audience_cities','video_view_retention','impression_sources','audience_types'];
      const toExpand = complexMetrics.filter(m => metrics.includes(m));
      if (toExpand.length > 0) {
        upsertPostSubSheetsByRange_(sheetName, toExpand, processedChunk, videos, minDate, maxDate);
      }
    }
  }

  // If more data in current year → save state and chain continuation
  if (hasMore && lastCursor) {
    const fetchState = {
      sheetName,
      metrics,
      updateMode: 'auto_refresh',
      targetDateStr,
      resumeCursor: lastCursor,
      totalVideos: processedChunk.length,
      totalPages: pagesCollected,
      oldestSeen: oldestDate,
      newestStart: newestDate,
      startedAt: Date.now(),
      executionId: Utilities.getUuid(),
      syncMode: 'rolling'
    };
    schedulePostFetchContinuation_(fetchState);
    Logger.log(`[PostRollingSync] ⏸️ Checkpoint: ${processedChunk.length} videos, continuing automatically...`);
  } else {
    Logger.log(`[PostRollingSync] ✅ Complete! ${processedChunk.length} videos synced.`);
  }

  return {
    success: true,
    message: `Rolling sync: ${processedChunk.length} records upserted for ${sheetName}`,
    sheetName, stats: { records: processedChunk.length, reportType: 'post_data' }
  };
}

/**
 * Upsert main Post sheet: delete rows where create_time ∈ [minDate, maxDate], then append newRows.
 * @param {Sheet} sheet
 * @param {Object[]} processedData - Array of row objects (keyed by column header)
 * @param {string[]} metrics - Column headers
 * @param {Date} minDate
 * @param {Date} maxDate
 */
function upsertPostDataByRange_(sheet, processedData, metrics, minDate, maxDate) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return;

  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return;

  // Read existing headers from sheet
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  const createTimeIdx = headers.indexOf('create_time'); // 0-based

  const minMs = minDate.getTime();
  const maxMs = maxDate.getTime();

  Logger.log(`[Upsert Main] 🗑️ Removing rows with create_time in [${minDate.toISOString().split('T')[0]} → ${maxDate.toISOString().split('T')[0]}]`);

  if (lastRow > 1 && createTimeIdx >= 0) {
    // Read data rows
    const dataRange = sheet.getRange(2, 1, lastRow - 1, lastCol);
    const allValues = dataRange.getValues();

    // Keep rows OUTSIDE the range
    const keptRows = allValues.filter(row => {
      const ct = row[createTimeIdx];
      if (!ct) return true;
      // create_time may be a number (Unix seconds), string, or Date
      let ts;
      if (typeof ct === 'number') ts = ct * 1000; // Unix seconds
      else ts = new Date(ct).getTime();
      return isNaN(ts) || ts < minMs || ts > maxMs;
    });

    const deletedCount = allValues.length - keptRows.length;
    Logger.log(`[Upsert Main] 🗑️ Deleted ${deletedCount} rows in range. Keeping ${keptRows.length} rows.`);

    // Clear + rewrite kept rows
    dataRange.clearContent();
    if (keptRows.length > 0) {
      sheet.getRange(2, 1, keptRows.length, lastCol).setValues(keptRows);
    }
  }

  // Append new rows
  const newRows = processedData.map(item =>
    headers.map(h => {
      const v = item[h];
      if (h === 'item_id' && v) return "'" + v;
      return v ?? '';
    })
  );

  const appendStart = (sheet.getLastRow() || 1) + 1; // after last data row
  if (newRows.length > 0) {
    sheet.getRange(appendStart, 1, newRows.length, headers.length).setValues(newRows);
    Logger.log(`[Upsert Main] ✅ Appended ${newRows.length} new rows at row ${appendStart}`);
  }

  // Sort by create_time ASC
  const finalLastRow = sheet.getLastRow();
  if (finalLastRow > 2) {
    const createTimeColNum = createTimeIdx + 1;
    if (createTimeColNum > 0) {
      sheet.getRange(2, 1, finalLastRow - 1, headers.length).sort([{ column: createTimeColNum, ascending: true }]);
      Logger.log(`[Upsert Main] 🔄 Sheet sorted by create_time ASC`);
    }
  }
}

/**
 * Upsert Post sub-sheets: for each JSON metric sub-sheet, delete rows where
 * date (= video create_time) ∈ [minDate, maxDate], then expand & append new data.
 * @param {string} parentSheetName
 * @param {string[]} metricsToExpand
 * @param {Object[]} processedData - Processed data objects (from processPostData)
 * @param {Object[]} rawVideos - Raw API video objects (needed for JSON parse)
 * @param {Date} minDate
 * @param {Date} maxDate
 */
function upsertPostSubSheetsByRange_(parentSheetName, metricsToExpand, processedData, rawVideos, minDate, maxDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const minMs = minDate.getTime();
  const maxMs = maxDate.getTime();
  const minStr = minDate.toISOString().split('T')[0];
  const maxStr = maxDate.toISOString().split('T')[0];

  metricsToExpand.forEach(metric => {
    const subSheetName = `${parentSheetName}_${metric}`;
    const subSheet = ss.getSheetByName(subSheetName);

    if (!subSheet) {
      Logger.log(`[Upsert SubSheet] ⚠️ Sub-sheet "${subSheetName}" not found — will be created by expandMetricToSubSheet.`);
    } else {
      // Delete existing rows where date ∈ [minDate, maxDate]
      const subLastRow = subSheet.getLastRow();
      if (subLastRow > 1) {
        const subLastCol = subSheet.getLastColumn();
        const subHeaders = subSheet.getRange(1, 1, 1, subLastCol).getValues()[0].map(String);
        const dateColIdx = subHeaders.indexOf('date'); // 0-based

        if (dateColIdx >= 0) {
          const subData = subSheet.getRange(2, 1, subLastRow - 1, subLastCol).getValues();
          const keptRows = subData.filter(row => {
            const d = row[dateColIdx];
            if (!d) return true;
            let ts;
            if (typeof d === 'number') ts = d * 1000;
            else ts = new Date(d).getTime();
            return isNaN(ts) || ts < minMs || ts > maxMs;
          });
          const deletedCount = subData.length - keptRows.length;
          Logger.log(`[Upsert SubSheet] "${subSheetName}": removed ${deletedCount} rows [${minStr} → ${maxStr}]`);
          subSheet.getRange(2, 1, subLastRow - 1, subLastCol).clearContent();
          if (keptRows.length > 0) {
            subSheet.getRange(2, 1, keptRows.length, subLastCol).setValues(keptRows);
          }
        }
      }
    }

    // Expand & append new data using existing expandMetricToSubSheet
    // (it will append and sort in auto-refresh mode)
    try {
      expandMetricToSubSheet(parentSheetName, metric, processedData, 'post_data', true);
      Logger.log(`[Upsert SubSheet] ✅ "${subSheetName}" updated`);
    } catch (e) {
      Logger.log(`[Upsert SubSheet] ❌ Error on "${subSheetName}": ${e.message}`);
    }
  });
}


/**
 * Helper to save config and update System_Config + Execution Logs for Post Data.
 * Extracted because Post Data has 3 different exit paths (early continuation, chunk 1 continuation, single chunk).
 */
function savePostFetchConfig_(reportType, sheetName, isAutoRefresh, startDate, endDate, recordsFetched, fetchStartTime, executionId, statusStr) {
  try {
    const config = REPORT_CONFIGS[reportType];
    
    // 1. SAVE USER PROPERTIES (for Sidebar Auto-Sync toggles)
    if (!isAutoRefresh) {
      const props = PropertiesService.getUserProperties();
      const configKey = 'last_import_config_' + sheetName;
      // Get existing to preserve metrics if we don't pass them here, though we mainly need the basics
      const existingConfigJson = props.getProperty(configKey);
      let configToSave = {};
      if (existingConfigJson) {
        try { configToSave = JSON.parse(existingConfigJson); } catch(e) {}
      }
      
      const metrics = configToSave.metrics || (config.metrics ? config.metrics.map(m => m.value) : []);
      
      configToSave = {
        reportType: reportType,
        startDate: startDate || '',
        endDate: endDate || '',
        dimension: configToSave.dimension || (config.dimensions ? config.dimensions[0].value : 'lifetime'),
        filters: configToSave.filters || {},
        metrics: metrics,
        sheetName: sheetName
      };
      props.setProperty(configKey, JSON.stringify(configToSave));
      Logger.log(`✅ Saved config for auto-refresh: ${sheetName}`);
    }
    
    // 2. UPSERT SYSTEM_CONFIG
    const _now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const _nextRange = recalcTikTokNextSyncRange({ report_type: reportType, sheet_name: sheetName });
    
    upsertTikTokConfigRow(reportType, sheetName, {
      [isAutoRefresh ? 'last_auto_sync' : 'last_manual_fetch']: _now,
      last_date_start: startDate || '',
      last_date_end: endDate || '',
      next_sync_start: _nextRange.next_sync_start,
      next_sync_end: _nextRange.next_sync_end
    });
    
    // 3. WRITE EXECUTION LOG (only if we're doing a full chunk or starting/ending something new)
    // If status is "In Progress" we still write to show something is happening
    const _execSeconds = ((new Date()) - fetchStartTime) / 1000;
    
    if (statusStr === 'Success') {
      writeTikTokExecutionLog({
        timestamp: new Date(),
        status: statusStr,
        report_type: reportType,
        action_type: isAutoRefresh ? 'Auto-Sync' : 'Manual',
        sheet_name: sheetName,
        date_range_start: startDate || 'N/A',
        date_range_end: endDate || 'N/A',
        records_fetched: recordsFetched || 0,
        execution_time_seconds: Math.round(_execSeconds * 10) / 10,
        errors_count: 0,
        error_details: '',
        execution_id: executionId
      });
    }

  } catch (e) {
    Logger.log(`[savePostFetchConfig_] ❌ Error saving config/logs: ${e.message}`);
  }
}





/**
 * Helper to get sheet name from trigger event
 */
function getSheetNameFromTrigger(e) {
  const props = PropertiesService.getUserProperties();
  if (e && e.triggerUid) {
    return props.getProperty('trigger_' + e.triggerUid);
  }
  
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'autoRefreshData') {
      const mappedSheet = props.getProperty('trigger_' + triggers[i].getUniqueId());
      if (mappedSheet) return mappedSheet;
    }
  }
  return null;
}

/**
 * Run manual refresh from sidebar
 */
function runManualRefreshFromSidebar(params) {
  return executeRefreshForSheet(params.sheetName);
}

/**
 * View Active Schedules (Menu function)
 */
function viewActiveTriggers() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  const scheduleTriggers = triggers.filter(t => t.getHandlerFunction() === 'autoRefreshData');
  
  if (scheduleTriggers.length === 0) {
    ui.alert('No active schedules', 'No auto-refresh schedules are currently active.', ui.ButtonSet.OK);
    return;
  }
  
  let message = '📋 Active Auto-Refresh Schedules:\n\n';
  
  scheduleTriggers.forEach((trigger, index) => {
    const triggerId = trigger.getUniqueId();
    const sheetName = props.getProperty('trigger_' + triggerId) || 'Unknown';
    
    // Get trigger frequency info
    let frequencyInfo = 'Unknown';
    try {
      // Note: Google Apps Script doesn't expose trigger schedule details directly
      // We'll show basic info
      frequencyInfo = 'Scheduled';
    } catch (e) {
      frequencyInfo = 'Unknown';
    }
    
    message += `${index + 1}. Sheet: ${sheetName}\n`;
    message += `   Trigger ID: ${triggerId}\n\n`;
  });
  
  message += '\n✅ Profile Insights use Rolling 10-Day Window\n';
  message += '✅ Post Data & Benchmarks refresh fully';
  
  ui.alert('Active Schedules', message, ui.ButtonSet.OK);
}

/**
 * Clear All Schedules (Menu function)
 */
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
  
  let deletedCount = 0;
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'autoRefreshData') {
      const triggerId = trigger.getUniqueId();
      props.deleteProperty('trigger_' + triggerId);
      ScriptApp.deleteTrigger(trigger);
      deletedCount++;
    }
  });
  
  ui.alert('All auto-refresh schedules cleared', 
    `Deleted ${deletedCount} schedule(s).`, 
    ui.ButtonSet.OK);
}

/**
 * Setup triggers from sidebar
 */
function setupTriggersFromSidebar(params) {
  try {
    const { sheetName, frequency } = params;
    const props = PropertiesService.getUserProperties();
    
    // Validate sheet has saved config
    const configKey = 'last_import_config_' + sheetName;
    const savedConfig = props.getProperty(configKey);
    if (!savedConfig) {
      return {success: false, message: `No saved config found for sheet: ${sheetName}. Please import data first.`};
    }
    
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
  } catch (error) {
    Logger.log('Setup trigger error: ' + error.toString());
    return {success: false, message: error.message};
  }
}

/**
 * View active triggers from sidebar
 */
function viewActiveTriggersFromSidebar() {
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  const scheduleTriggers = triggers.filter(t => t.getHandlerFunction() === 'autoRefreshData');
  
  if (scheduleTriggers.length === 0) {
    return {success: true, message: 'No active schedules'};
  }
  
  let message = 'Active Schedules:<br><br>';
  scheduleTriggers.forEach((trigger, index) => {
    const triggerId = trigger.getUniqueId();
    const sheetName = props.getProperty('trigger_' + triggerId) || 'Unknown';
    message += `${index + 1}. Sheet: <strong>${sheetName}</strong><br>`;
  });
  
  message += '<br>✅ Profile Insights use Rolling 10-Day Window<br>';
  message += '✅ Post Data & Benchmarks refresh fully';
  
  return {success: true, message: message};
}

/**
 * Clear all triggers from sidebar
 */
function clearAllTriggersFromSidebar() {
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  let deletedCount = 0;
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'autoRefreshData') {
      const triggerId = trigger.getUniqueId();
      props.deleteProperty('trigger_' + triggerId);
      ScriptApp.deleteTrigger(trigger);
      deletedCount++;
    }
  });
  
  return {success: true, message: `All schedules cleared! (${deletedCount} schedule(s) deleted)`};
}

/**
 * Run manual refresh from menu prompt
 */
function runManualRefreshFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getUserProperties();
  
  // Find all sheets with saved configs
  const allProps = props.getProperties();
  const configuredSheets = [];
  for (const key in allProps) {
    if (key.startsWith('last_import_config_')) {
      configuredSheets.push(key.replace('last_import_config_', ''));
    }
  }
  
  if (configuredSheets.length === 0) {
    ui.alert('No configured sheets found. Please import data using the sidebar first.');
    return;
  }
  
  const message = 'Select a sheet to refresh (10-day rolling window):\n\n' + 
                 configuredSheets.map((s, i) => `${i+1}. ${s}`).join('\n');
                 
  const result = ui.prompt('🏃 Manual Trigger Refresh', message + '\n\nEnter the number or name:', ui.ButtonSet.OK_CANCEL);
  
  if (result.getSelectedButton() === ui.Button.OK) {
    let input = result.getResponseText().trim();
    let sheetToRefresh = null;
    
    // Check if number
    if (/^\d+$/.test(input)) {
      const idx = parseInt(input) - 1;
      if (idx >= 0 && idx < configuredSheets.length) {
        sheetToRefresh = configuredSheets[idx];
      }
    } else {
      // Check if exact name
      if (configuredSheets.includes(input)) {
        sheetToRefresh = input;
      }
    }
    
    if (sheetToRefresh) {
      ss.toast(`⏳ Đang bắt đầu cập nhật dữ liệu cho sheet: ${sheetToRefresh}...`, 'Manual Refresh', 5);
      const refreshResult = executeRefreshForSheet(sheetToRefresh);
      if (refreshResult.success) {
        ui.alert('✅ Success', `Refresh completed for sheet: ${sheetToRefresh}\n\n${refreshResult.message}`, ui.ButtonSet.OK);
      } else {
        ui.alert('❌ Error', `Refresh failed: ${refreshResult.message}`, ui.ButtonSet.OK);
      }
    } else {
      ui.alert('Invalid selection. Please try again.');
    }
  }
}

