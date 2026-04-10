// ==========================================
// TIKTOK INSIGHTS DASHBOARD - BACKEND
// ==========================================

// Cache configuration
const CACHE_DURATION = 5 * 60 * 1000; // 5 minutes
var dataCache = null;
var postDataCache = null;
var audienceActivityCache = null;
var sheetValuesCache = {}; // Global cache for current execution to prevent multi-reads

// Sheet names - Will be auto-detected, but you can set manually if needed
var SHEET_NAME_PROFILE = null; // Will be auto-detected (profile_data or profile_insights)
var SHEET_NAME_POSTS = null; // Will be auto-detected (post_data)
var SHEET_NAME_AUDIENCE_ACTIVITY = null; // Will be auto-detected (profile_data_audience_activity)

/**
 * Normalize header name for comparison
 */
function normalizeHeader(header) {
  return String(header)
    .toLowerCase()
    .replace(/\s+/g, '_')
    .replace(/[^a-z0-9_]/g, '')
    .trim();
}

/**
 * Check if headers array contains a header (flexible matching)
 */
function hasHeader(headers, searchTerms) {
  const normalizedHeaders = headers.map(normalizeHeader);
  return searchTerms.some(term => {
    const normalizedTerm = normalizeHeader(term);
    return normalizedHeaders.includes(normalizedTerm) || 
           normalizedHeaders.some(h => h.includes(normalizedTerm) || normalizedTerm.includes(h));
  });
}
/**
 * Get sheet values with per-execution cache
 */
function getSheetValuesCached_(sheetOrName) {
  const name = typeof sheetOrName === 'string' ? sheetOrName : sheetOrName.getName();
  if (sheetValuesCache[name]) return sheetValuesCache[name];
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = typeof sheetOrName === 'string' ? ss.getSheetByName(name) : sheetOrName;
  if (!sheet) return null;
  
  const values = sheet.getDataRange().getValues();
  sheetValuesCache[name] = values;
  return values;
}

/**
 * Auto-detect sheet containing TikTok Profile Insights data
 * Looks for sheets with headers like: date, followers_count, video_views, likes, etc.
 */
function detectProfileSheet() {
  if (SHEET_NAME_PROFILE) return SHEET_NAME_PROFILE; // Use cached value
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  
  // Required headers for Profile Insights (multiple variations)
  const dateHeaders = ['date', 'ngày', 'day', 'time'];
  const followersHeaders = ['followers_count', 'followers', 'follower', 'total_followers', 'số_người_theo_dõi'];
  const viewsHeaders = ['video_views', 'views', 'view', 'total_views', 'lượt_xem'];
  
  // Optional headers
  const engagementHeaders = ['likes', 'comments', 'shares', 'like', 'comment', 'share'];
  
  Logger.log('[DETECT] Starting Profile sheet detection...');
  
  for (let sheet of sheets) {
    const sheetName = sheet.getName();
    
    // Skip system/sub-sheets
    if (sheetName.includes('_audience_') || 
        sheetName.includes('Admin') || 
        sheetName.includes('Token') ||
        sheetName.toLowerCase().includes('sub') ||
        sheetName.toLowerCase().includes('detail')) {
      Logger.log(`[DETECT] Skipping system sheet: "${sheetName}"`);
      continue;
    }
    
    try {
      const values = getSheetValuesCached_(sheet);
      if (!values || values.length <= 1) {
        Logger.log(`[DETECT] Sheet "${sheetName}" has no data rows`);
        continue;
      }
      
      const rawHeaders = values[0];
      const headers = rawHeaders.map(h => String(h));
      const normalizedHeaders = headers.map(normalizeHeader);
      
      Logger.log(`[DETECT] Checking sheet "${sheetName}" with headers: ${headers.slice(0, 5).join(', ')}...`);
      
      // Check for required headers (flexible matching)
      const hasDate = hasHeader(headers, dateHeaders);
      const hasFollowers = hasHeader(headers, followersHeaders);
      const hasViews = hasHeader(headers, viewsHeaders);
      const hasEngagement = hasHeader(headers, engagementHeaders);
      
      Logger.log(`[DETECT] "${sheetName}": date=${hasDate}, followers=${hasFollowers}, views=${hasViews}, engagement=${hasEngagement}`);
      
      // Must have date and at least followers OR views
      if (hasDate && (hasFollowers || hasViews)) {
        Logger.log(`✅ Auto-detected Profile sheet: "${sheetName}"`);
        SHEET_NAME_PROFILE = sheetName;
        return sheetName;
      }
    } catch (e) {
      Logger.log(`⚠️ Error checking sheet "${sheetName}": ${e.toString()}`);
      continue;
    }
  }
  
  // Fallback: Try common names (exact match)
  Logger.log('[DETECT] Trying fallback names...');
  const commonNames = [
    'profile_insights', 
    'Profile Insights', 
    'TikTok_Insights', 
    'Tiktok_Insights',
    '[Arko] Tiktok_Insights',
    'TikTok Insights',
    'Data',
    'Raw_data',
    'Raw Data'
  ];
  
  for (let name of commonNames) {
    const sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() > 1) {
      Logger.log(`✅ Using fallback Profile sheet: "${name}"`);
      SHEET_NAME_PROFILE = name;
      return name;
    }
  }
  
  // Last resort: Use first sheet with data
  Logger.log('[DETECT] Trying first sheet with data as last resort...');
  for (let sheet of sheets) {
    const sheetName = sheet.getName();
    if (sheet.getLastRow() > 1) {
      Logger.log(`⚠️ Using first available sheet as fallback: "${sheetName}"`);
      SHEET_NAME_PROFILE = sheetName;
      return sheetName;
    }
  }
  
  throw new Error('Không tìm thấy sheet chứa dữ liệu TikTok Profile Insights. Vui lòng đảm bảo sheet có các cột: date, followers_count (hoặc followers), video_views (hoặc views)');
}

/**
 * Auto-detect sheet containing TikTok Post Data
 * Looks for sheets with headers like: item_id, video_views, likes, etc.
 */
function detectPostSheet() {
  if (SHEET_NAME_POSTS) return SHEET_NAME_POSTS; // Use cached value
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  
  // Required headers for Post Data (multiple variations)
  const itemIdHeaders = ['item_id', 'itemid', 'video_id', 'videoid', 'post_id', 'postid'];
  const viewsHeaders = ['video_views', 'views', 'view', 'total_views'];
  const engagementHeaders = ['likes', 'comments', 'shares', 'like', 'comment', 'share'];
  
  Logger.log('[DETECT] Starting Post sheet detection...');
  
  for (let sheet of sheets) {
    const sheetName = sheet.getName();
    
    // Skip profile sheet and system sheets
    if (sheetName === SHEET_NAME_PROFILE || 
        sheetName.includes('_audience_') || 
        sheetName.includes('Admin') ||
        sheetName.includes('Token') ||
        sheetName.toLowerCase().includes('sub') ||
        sheetName.toLowerCase().includes('detail')) {
      continue;
    }
    
    try {
      const values = getSheetValuesCached_(sheet);
      if (!values || values.length <= 1) continue; // No data
      
      const headers = values[0].map(h => String(h));
      
      // Check if this sheet has TikTok Post Data headers
      const hasItemId = hasHeader(headers, itemIdHeaders);
      const hasViews = hasHeader(headers, viewsHeaders);
      const hasEngagement = hasHeader(headers, engagementHeaders);
      
      if (hasItemId && (hasViews || hasEngagement)) {
        Logger.log(`✅ Auto-detected Post sheet: "${sheetName}"`);
        SHEET_NAME_POSTS = sheetName;
        return sheetName;
      }
    } catch (e) {
      Logger.log(`⚠️ Error checking sheet "${sheetName}": ${e.toString()}`);
      continue;
    }
  }
  
  // Fallback: Try common names
  const commonNames = ['post_data', 'Post Data', 'Posts', 'Videos', 'post_data'];
  for (let name of commonNames) {
    const sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() > 1) {
      Logger.log(`✅ Using fallback Post sheet: "${name}"`);
      SHEET_NAME_POSTS = name;
      return name;
    }
  }
  
  // Return null if not found (not required)
  Logger.log('⚠️ Post Data sheet not found. Post performance charts will show empty data.');
  return null;
}

/**
 * Auto-detect sheet containing TikTok Audience Activity data
 */
function detectAudienceActivitySheet() {
  if (SHEET_NAME_AUDIENCE_ACTIVITY) return SHEET_NAME_AUDIENCE_ACTIVITY;
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  
  // Look for audience activity sheet
  const activityKeywords = ['audience_activity', 'audience activity', 'activity'];
  
  Logger.log('[DETECT] Starting Audience Activity sheet detection...');
  
  for (let sheet of sheets) {
    const sheetName = sheet.getName().toLowerCase();
    
    // Check if sheet name contains activity keywords
    const hasActivityKeyword = activityKeywords.some(keyword => sheetName.includes(keyword));
    
    if (hasActivityKeyword) {
      try {
        const values = sheet.getDataRange().getValues();
        if (values.length <= 1) continue;
        
        const headers = values[0].map(h => String(h).toLowerCase());
        const hasValueColumn = headers.includes('value');
        
        if (hasValueColumn) {
          Logger.log(`✅ Auto-detected Audience Activity sheet: "${sheet.getName()}"`);
          SHEET_NAME_AUDIENCE_ACTIVITY = sheet.getName();
          return sheet.getName();
        }
      } catch (e) {
        Logger.log(`⚠️ Error checking sheet "${sheet.getName()}": ${e.toString()}`);
        continue;
      }
    }
  }
  
  // Fallback: Try common names
  const commonNames = [
    'profile_data_audience_activity',
    'Profile Data Audience Activity',
    'audience_activity',
    'Audience Activity'
  ];
  
  for (let name of commonNames) {
    const sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() > 1) {
      Logger.log(`✅ Using fallback Audience Activity sheet: "${name}"`);
      SHEET_NAME_AUDIENCE_ACTIVITY = name;
      return name;
    }
  }
  
  Logger.log('⚠️ Audience Activity sheet not found. KPI will show 0.');
  return null;
}

/**
 * Main entry point for web app
 */
function doGet(e) {
  const IMAGE_URL = 'https://www.tiktok.com/favicon.ico';
  const template = HtmlService.createTemplateFromFile('Index');
  
  // Pass benchmark data to template for initial load (optional, or fetch via JS)
  const benchmarkData = getBenchmarkData();
  template.benchmarks = JSON.stringify(benchmarkData);
  
  return template
    .evaluate()
    .setTitle('TikTok Insights Dashboard')
    .setFaviconUrl(IMAGE_URL)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * Include HTML files
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Get initial dashboard state with filters and data
 */
function getInitialDashboardState(filters = {}, clientVersion = null) {
  try {
    const startTime = new Date().getTime();
    Logger.log('[PERF] getInitialDashboardState: START');
    
    // Auto-detect sheets first
    try {
      detectProfileSheet();
      detectPostSheet();
    } catch (e) {
      Logger.log('⚠️ Sheet detection warning: ' + e.toString());
    }
    
    // Get filter options
    const filterOptionsJson = getFilterOptions();
    const filterOptions = JSON.parse(filterOptionsJson);
    
    // Get raw data
    const { data, headerMap, version } = getCachedProfileData_();
    
    // Version check
    if (clientVersion && version && clientVersion === version) {
      Logger.log('[PERF] Client has latest version. Skipping data transfer.');
      return JSON.stringify({
        status: 'not_modified',
        filterOptions: filterOptions,
        version: version
      });
    }
    
    const result = {
      status: 'success',
      filterOptions: filterOptions,
      rawData: { data, headerMap },
      version: version,
      serverTimeMs: new Date().getTime() - startTime
    };
    
    Logger.log(`[PERF] getInitialDashboardState: COMPLETED in ${result.serverTimeMs}ms`);
    return JSON.stringify(result);
  } catch (error) {
    Logger.log('[PERF] getInitialDashboardState: ERROR - ' + error.toString());
    return JSON.stringify({ status: 'error', message: 'Lỗi khởi tạo Dashboard: ' + error.toString() });
  }
}

/**
 * Get filter options from data
 */
function getFilterOptions() {
  try {
    Logger.log('getFilterOptions: START');
    const { data: profileData, headerMap: profileHeaderMap } = getCachedProfileData_();
    const dates = new Set(['All']);
    profileData.forEach(row => {
      if (row[profileHeaderMap.date]) dates.add(row[profileHeaderMap.date].toString());
    });
    
    // Get unique captions from post data
    const captions = new Set(['All']);
    try {
      const { data: postData, headerMap: postHeaderMap } = getCachedPostData_();
      const capIdx = postHeaderMap.caption;
      if (capIdx !== undefined) {
        postData.forEach(row => {
          const cap = row[capIdx];
          if (cap) captions.add(cap.toString());
        });
      }
    } catch(e) {
      Logger.log('Error getting captions for filter: ' + e.toString());
    }
    
    const result = {
      status: 'success',
      dates: Array.from(dates).sort(),
      captions: Array.from(captions).sort(),
      rowCount: profileData.length
    };
    
    Logger.log('getFilterOptions: SUCCESS');
    return JSON.stringify(result);
  } catch (error) {
    Logger.log('getFilterOptions: ERROR - ' + error.toString());
    return JSON.stringify({ status: 'error', message: error.toString() });
  }
}

/**
 * Get dashboard data with filters
 */
function getDashboardData(filters = {}) {
  try {
    const startTime = new Date().getTime();
    Logger.log('[PERF] getDashboardData: START');
    
    // Auto-detect sheets first
    try {
      detectProfileSheet();
      detectPostSheet();
      detectAudienceActivitySheet();
    } catch (e) {
      Logger.log('⚠️ Sheet detection warning: ' + e.toString());
    }
    
    const { data, headerMap } = getCachedProfileData_();
    
    // Parse date range filters
    const startDate = filters.startDate ? new Date(filters.startDate) : null;
    const endDate = filters.endDate ? new Date(filters.endDate) : null;
    
    // Normalize dates to start of day for comparison
    if (startDate) startDate.setHours(0, 0, 0, 0);
    if (endDate) endDate.setHours(23, 59, 59, 999);
    
    // Filter data by date range
    const filteredData = data.filter(row => {
      const rowDate = row[headerMap.date];
      if (!rowDate) return false;
      
      // Parse row date
      const rowDateObj = new Date(rowDate);
      if (isNaN(rowDateObj.getTime())) return false;
      
      // Apply date range filter
      if (startDate && rowDateObj < startDate) return false;
      if (endDate && rowDateObj > endDate) return false;
      
      return true;
    });
    
    Logger.log(`[FILTER] Date range: ${startDate ? startDate.toISOString().split('T')[0] : 'none'} to ${endDate ? endDate.toISOString().split('T')[0] : 'none'}`);
    Logger.log(`[FILTER] Filtered ${filteredData.length} rows from ${data.length} total rows`);
    

    
    // 2. Get post performance data (This handles filtering correctly)
    const postPerformance = getPostPerformanceData(filters);
    
    // 3. Calculate KPIs (Enhanced to use post results where possible)
    const kpis = calculateKPIs(filteredData, headerMap, filters, postPerformance);
    
    // 4. Calculate Trends & Engagement
    const trends = calculateTrends(filteredData, headerMap, filters);
    const engagement = calculateEngagement(filteredData, headerMap);
    
    const result = {
      status: 'success',
      filteredRowCount: filteredData.length,
      kpis: kpis,
      trends: trends,
      engagement: engagement,
      postPerformance: postPerformance,
      executionTime: new Date().getTime() - startTime
    };
    
    Logger.log(`[PERF] getDashboardData: SUCCESS in ${result.executionTime}ms`);
    return JSON.stringify(result);
  } catch (error) {
    Logger.log('getDashboardData: ERROR - ' + error.toString());
    return JSON.stringify({ status: 'error', message: 'Lỗi tải dữ liệu Dashboard: ' + error.toString() });
  }
}

/**
 * Get all dashboard data in a single call (Optimized)
 */
function getCombinedDashboardData(filters = {}) {
  try {
    const startTime = new Date().getTime();
    Logger.log('[PERF] getCombinedDashboardData: START');
    
    // Clear per-execution cache to ensure we start fresh but don't re-read within the call
    sheetValuesCache = {};
    
    // 1. Get core dashboard data
    const dashboardJson = getDashboardData(filters);
    const dashboard = JSON.parse(dashboardJson);
    
    if (dashboard.status !== 'success') throw new Error(dashboard.message);
    
    // 2. Get demographics data
    const demographicsJson = getAudienceDemographics(filters);
    const demographics = JSON.parse(demographicsJson);
    
    const combinedResult = {
      status: 'success',
      ...dashboard,
      demographics: demographics,
      totalExecutionTime: new Date().getTime() - startTime
    };
    
    Logger.log(`[PERF] getCombinedDashboardData: COMPLETED in ${combinedResult.totalExecutionTime}ms`);
    return JSON.stringify(combinedResult);
  } catch (error) {
    Logger.log('[PERF] getCombinedDashboardData: ERROR - ' + error.toString());
    return JSON.stringify({ status: 'error', message: 'Lỗi tải dữ liệu tổng hợp: ' + error.toString() });
  }
}

/**
 * Get EVERYTHING needed for initial load in one single call (Super Optimized)
 */
function getUltraCombinedDashboardData(filters = {}, clientVersion = null) {
  try {
    const startTime = new Date().getTime();
    Logger.log('[PERF] getUltraCombinedDashboardData: START');
    
    // Clear per-execution cache
    sheetValuesCache = {};
    
    // 1. Get core dashboard content (KPIs, Trends, Posts)
    const dashboardJson = getDashboardData(filters);
    const dashboard = JSON.parse(dashboardJson);
    if (dashboard.status !== 'success') throw new Error(dashboard.message);
    
    // 2. Get demographics
    const demographicsJson = getAudienceDemographics(filters);
    const demographics = JSON.parse(demographicsJson);
    
    // 3. Get filter options & version
    const filterOptionsJson = getFilterOptions();
    const filterOptions = JSON.parse(filterOptionsJson);
    const { version } = getCachedProfileData_();

    const ultraResult = {
      status: 'success',
      ...dashboard,
      demographics: demographics,
      filterOptions: filterOptions,
      version: version,
      totalExecutionTime: new Date().getTime() - startTime
    };
    
    Logger.log(`[PERF] getUltraCombinedDashboardData: COMPLETED in ${ultraResult.totalExecutionTime}ms`);
    return JSON.stringify(ultraResult);
  } catch (error) {
    Logger.log('[PERF] getUltraCombinedDashboardData: ERROR - ' + error.toString());
    return JSON.stringify({ status: 'error', message: 'Lỗi tải dữ liệu siêu tổng hợp: ' + error.toString() });
  }
}

/**
 * Get cached audience activity data
 */
function getCachedAudienceActivityData_() {
  const now = new Date().getTime();
  
  // Check in-memory cache
  if (audienceActivityCache && audienceActivityCache.timestamp && (now - audienceActivityCache.timestamp < CACHE_DURATION)) {
    Logger.log('[CACHE] Using in-memory audience activity cache');
    return { data: audienceActivityCache.data, headerMap: audienceActivityCache.headerMap };
  }
  
  Logger.log('[CACHE] Reading fresh audience activity data from spreadsheet');
  
  // Auto-detect sheet if not set
  const sheetName = detectAudienceActivitySheet();
  const values = getSheetValuesCached_(sheetName);
  
  if (!values || values.length <= 1) {
    return { data: [], headerMap: {} };
  }
  
  const headers = values[0];
  const headerMap = {};
  
  headers.forEach((h, i) => {
    const normalizedKey = normalizeHeader(h);
    headerMap[normalizedKey] = i;
    headerMap[String(h)] = i;
    
    if (normalizedKey.includes('value')) {
      headerMap.value = i;
    }
    if (normalizedKey === 'date' || normalizedKey === 'ngày' || normalizedKey === 'day' || normalizedKey === 'time') {
      headerMap.date = i;
    }
    if (normalizedKey === 'hour' || normalizedKey === 'giờ' || normalizedKey === 'time') {
      headerMap.hour = i;
    }
  });
  
  const data = values.slice(1).filter(row => row[headerMap.value] !== null && row[headerMap.value] !== undefined && row[headerMap.value] !== '');
  
  // Update cache
  audienceActivityCache = {
    data: data,
    headerMap: headerMap,
    timestamp: now
  };
  
  Logger.log(`[CACHE] Loaded ${data.length} rows from audience activity sheet "${sheetName}"`);
  return { data, headerMap };
}

/**
 * Calculate KPIs from filtered data
 */
function calculateKPIs(data, headerMap, filters = {}, postPerformance = null) {
  if (!data || data.length === 0) {
    return {
      totalFollowers: 0,
      profileViews: 0,
      audienceActivityCount: 0,
      videoViewsCount: 0,
      videoReach: 0,
      fullVideoWatchRate: 0,
      likes: 0,
      shares: 0,
      comments: 0
    };
  }
  
  // Get latest date data for current followers and profile views
  const sortedData = [...data].sort((a, b) => {
    const dateA = new Date(a[headerMap.date]);
    const dateB = new Date(b[headerMap.date]);
    return dateB - dateA;
  });
  
  // Helper function to safely get value
  const getValue = (row, key, defaultVal = 0) => {
    const idx = headerMap[key];
    if (idx === undefined) return defaultVal;
    const val = row[idx];
    return val !== null && val !== undefined && val !== '' ? parseFloat(val) || defaultVal : defaultVal;
  };

  // 1. Total Followers (find latest NON-ZERO value in range)
  let totalFollowers = 0;
  for (let row of sortedData) {
    const val = getValue(row, 'followers_count', 0) || getValue(row, 'followers', 0);
    if (val > 0) {
      totalFollowers = val;
      break;
    }
  }
  
  // Combined loop for profile metrics to avoid multiple passes
  let profileViews = 0;
  let gainedFollowers = 0;
  let videoViewsCount = 0;
  let videoReach = 0;
  let likes = 0;
  let shares = 0;
  let comments = 0;

  data.forEach(row => {
    profileViews += getValue(row, 'profile_views', 0);
    gainedFollowers += getValue(row, 'daily_total_followers', 0) || getValue(row, 'daily_new_followers', 0);
    videoViewsCount += getValue(row, 'video_views', 0) || getValue(row, 'views', 0);
    videoReach += getValue(row, 'unique_video_views', 0);
    likes += getValue(row, 'likes', 0);
    shares += getValue(row, 'shares', 0);
    comments += getValue(row, 'comments', 0);
  });

  // 3. Audience Activity Count (sum of "value" from audience_activity sheet)
  let audienceActivityCount = 0;
  try {
    const { data: activityData, headerMap: activityHeaderMap } = getCachedAudienceActivityData_();
    if (activityData.length > 0) {
      const start = filters.startDate ? new Date(filters.startDate) : null;
      const end = filters.endDate ? new Date(filters.endDate) : null;
      if (start) start.setHours(0, 0, 0, 0);
      if (end) end.setHours(23, 59, 59, 999);

      activityData.forEach(row => {
        if (activityHeaderMap.date !== undefined) {
          const d = new Date(row[activityHeaderMap.date]);
          if (!isNaN(d.getTime())) {
            if (start && d < start) return;
            if (end && d > end) return;
          }
        }
        audienceActivityCount += (parseFloat(row[activityHeaderMap.value]) || 0);
      });
    }
  } catch (e) {
    Logger.log('⚠️ Error getting audience activity: ' + e.toString());
  }
  
  // 6. Full Video Watch Rate (Reuse postPerformance if available)
  let fullVideoWatchRate = 0;
  if (postPerformance && postPerformance.contentMetrics) {
    fullVideoWatchRate = postPerformance.contentMetrics.weightedFullWatchRate || 0;
  } else {
    // Fallback if postPerformance wasn't passed
    try {
      const { data: postData, headerMap: postHeaderMap } = getCachedPostData_();
      if (postData && postData.length > 0) {
        let totalFullWatched = 0, totalViews = 0;
        postData.forEach(row => {
          const rate = (parseFloat(row[postHeaderMap.full_video_watched_rate]) || 0);
          const v = (parseFloat(row[postHeaderMap.video_views]) || parseFloat(row[postHeaderMap.views]) || 0);
          totalFullWatched += (rate * v);
          totalViews += v;
        });
        if (totalViews > 0) fullVideoWatchRate = (totalFullWatched / totalViews) * 100;
      }
    } catch (e) {}
  }
  
  return {
    totalFollowers: totalFollowers,
    gainedFollowers: gainedFollowers,
    profileViews: profileViews,
    audienceActivityCount: audienceActivityCount,
    videoViewsCount: videoViewsCount,
    videoReach: videoReach,
    fullVideoWatchRate: fullVideoWatchRate,
    likes: likes,
    shares: shares,
    comments: comments
  };
}

/**
 * Calculate trends over time
 */
function calculateTrends(data, headerMap, filters = {}) {
  if (!data || data.length === 0) return { followers: [], views: [], engagement: [] };
  
  // Helper function to safely get value
  const getValue = (row, key, defaultVal = 0) => {
    if (!row) return defaultVal;
    const idx = headerMap[key];
    if (idx === undefined) return defaultVal;
    const val = row[idx];
    return val !== null && val !== undefined && val !== '' ? parseFloat(val) || defaultVal : defaultVal;
  };

  // Group by date
  const dateMap = {};
  data.forEach(row => {
    const date = row[headerMap.date];
    if (!dateMap[date]) {
      dateMap[date] = {
        date: date,
        followers: 0,
        views: 0,
        likes: 0,
        comments: 0,
        shares: 0,
        profile_views: 0,
        daily_total_followers: 0,
        unique_video_views: 0,
        activity: 0
      };
    }
    
    dateMap[date].followers = Math.max(
      dateMap[date].followers,
      getValue(row, 'followers_count', 0) || getValue(row, 'followers', 0)
    );
    dateMap[date].views += getValue(row, 'video_views', 0) || getValue(row, 'views', 0);
    dateMap[date].likes += getValue(row, 'likes', 0);
    dateMap[date].comments += getValue(row, 'comments', 0);
    dateMap[date].shares += getValue(row, 'shares', 0);
    dateMap[date].profile_views += getValue(row, 'profile_views', 0);
    dateMap[date].daily_total_followers += getValue(row, 'daily_total_followers', 0) || getValue(row, 'daily_new_followers', 0);
    dateMap[date].unique_video_views += getValue(row, 'unique_video_views', 0);
    
    // Activity aggregation from JSON field
    let activityVal = 0;
    const activityIdx = headerMap.audience_activity;
    const activityField = activityIdx !== undefined ? row[activityIdx] : null;
    if (activityField) {
      try {
        const parsed = typeof activityField === 'string' ? JSON.parse(activityField) : activityField;
        if (Array.isArray(parsed)) {
          activityVal = parsed.reduce((sum, item) => sum + (parseFloat(item.count) || parseFloat(item.value) || 0), 0);
        }
      } catch (e) {}
    }
    dateMap[date].activity = activityVal;
  });
  
  // Convert to arrays and sort by date
  const trends = Object.values(dateMap).sort((a, b) => {
    return new Date(a.date) - new Date(b.date);
  });
  
  return {
    followers: trends.map(t => ({ date: t.date, value: t.followers })),
    views: trends.map(t => ({ date: t.date, value: t.views })),
    engagement: trends.map(t => ({
      date: t.date,
      likes: t.likes,
      comments: t.comments,
      shares: t.shares
    })),
    // New metrics for analytical charts (Optimized: no more data.find)
    dailyFollowers: trends.map(t => ({ date: t.date, value: t.daily_total_followers })),
    profileViews: trends.map(t => ({ date: t.date, value: t.profile_views })),
    videoViews: trends.map(t => ({ date: t.date, value: t.views })),
    videoReach: trends.map(t => ({ date: t.date, value: t.unique_video_views })),
    dailyActivity: trends.map(t => ({ date: t.date, value: t.activity }))
  };
}

/**
 * Calculate engagement metrics
 */
function calculateEngagement(data, headerMap) {
  if (!data || data.length === 0) return { daily: [], hourly: null };
  
  // Helper function to safely get value from row
  const getValue = (row, key, defaultVal = 0) => {
    const idx = headerMap[key];
    if (idx === undefined) return defaultVal;
    const val = row[idx];
    return val !== null && val !== undefined && val !== '' ? parseFloat(val) || defaultVal : defaultVal;
  };
  
  // Daily engagement
  const daily = data.map(row => ({
    date: row[headerMap.date] || row[0] || '', // Fallback to first column if date not found
    likes: getValue(row, 'likes', 0),
    comments: getValue(row, 'comments', 0),
    shares: getValue(row, 'shares', 0),
    views: getValue(row, 'video_views', 0) || getValue(row, 'views', 0),
    video_views: getValue(row, 'video_views', 0) || getValue(row, 'views', 0), // Added for table
    followers: getValue(row, 'followers_count', 0) || getValue(row, 'followers', 0),
    dailyFollowers: getValue(row, 'daily_total_followers', 0),
    profileViews: getValue(row, 'profile_views', 0),
    profile_views: getValue(row, 'profile_views', 0), // Added for table
    videoReach: getValue(row, 'unique_video_views', 0),
    newFollowers: getValue(row, 'daily_new_followers', 0),
    daily_new_followers: getValue(row, 'daily_total_followers', 0) // Added for table (User requested C col)
  }));
  
  // Hourly activity (from audience_activity JSON)
  let hourlyActivity = null;
  const latestRow = data[data.length - 1];
  const activityIdx = headerMap.audience_activity;
  const activityField = activityIdx !== undefined ? latestRow[activityIdx] : null;
  if (activityField) {
    try {
      const activityData = typeof activityField === 'string'
        ? JSON.parse(activityField)
        : activityField;
      
      if (Array.isArray(activityData)) {
        hourlyActivity = activityData.map(item => ({
          hour: item.hour !== undefined ? item.hour : (item.label || 0),
          count: item.count || item.value || 0
        })).sort((a, b) => a.hour - b.hour);
      }
    } catch (e) {
      Logger.log('Error parsing audience_activity: ' + e.toString());
    }
  }
  
  return {
    daily: daily,
    hourly: hourlyActivity
  };
}

/**
 * Get post performance data
 */
function getPostPerformanceData(filters = {}) {
  try {
    let { data, headerMap } = getCachedPostData_();
    
    // Apply filters
    const startDate = filters.startDate ? new Date(filters.startDate) : null;
    const endDate = filters.endDate ? new Date(filters.endDate) : null;
    if (startDate) startDate.setHours(0, 0, 0, 0);
    if (endDate) endDate.setHours(23, 59, 59, 999);

    data = data.filter(row => {
      // 1. Caption Filter (Robust Multi-select matching)
      if (filters.caption) {
        const selectedCaps = Array.isArray(filters.caption) ? filters.caption : [filters.caption];
        if (!selectedCaps.includes('All')) {
          const capIdx = headerMap.caption;
          if (capIdx !== undefined) {
            const vCap = String(row[capIdx] || '').trim();
            const normalizedSelected = selectedCaps.map(c => String(c).trim());
            if (!normalizedSelected.includes(vCap)) return false;
          }
        }
      }

      // 2. Date Range Filter (based on create_time)
      const createTimeIdx = headerMap.create_time;
      if (createTimeIdx !== undefined) {
        const createDate = new Date(row[createTimeIdx]);
        if (!isNaN(createDate.getTime())) {
          if (startDate && createDate < startDate) return false;
          if (endDate && createDate > endDate) return false;
        }
      }
      
      return true;
    });

    if (!data || data.length === 0) {
      return {
        topVideos: [],
        performanceOverTime: [],
        engagementRate: [],
        contentMetrics: {
          totalTimeWatched: 0,
          avgTimeWatched: 0,
          videoCount: 0
        }
      };
    }
    
    // Helper function
    const getValue = (row, key, defaultVal = 0) => {
      const idx = headerMap[key];
      if (idx === undefined) return defaultVal;
      const val = row[idx];
      
      if (typeof defaultVal === 'string') {
        return val !== null && val !== undefined ? String(val) : defaultVal;
      }
      
      // For numeric fields, handle strings with commas/dots
      if (val !== null && val !== undefined && val !== '') {
        if (typeof val === 'number') return val;
        
        // Clean string numbers (e.g. "545,588" or "1.830")
        // Assumption: IDs are strings, Views/Likes/etc are Integers
        const strVal = String(val).trim();
        if (strVal === '') return defaultVal;
        
        // Remove thousands separators (rewrite simple logic)
        // If matches "123,456" -> 123456
        // If matches "123.456" -> 123456 (if header implies integer)
        
        // Specific logic for integer fields
        const integerFields = ['video_views', 'views', 'reach', 'likes', 'comments', 'shares', 'total_time_watched'];
        if (integerFields.includes(key) || integerFields.includes(key.toLowerCase())) {
             // Aggressively clean string for integer fields: remove both , and . 
             // This handles "545,588" -> 545588 and "545.588" -> 545588
             // Assumption: These metrics are always whole numbers in the sheet
             const cleanStr = strVal.replace(/[,.]/g, '');
             const parsed = parseInt(cleanStr, 10);
             if (!isNaN(parsed)) return parsed;
        }
        
        return parseFloat(strVal) || defaultVal;
      }
      return defaultVal;
    };
    
    // Top videos by views (with additional fields for Content page KPIs & Report Table)
    const topVideos = [...data]
      .map(row => ({
        item_id: getValue(row, 'item_id', ''),
        caption: getValue(row, 'caption', 'No caption'),
        thumbnail_url: getValue(row, 'thumbnail_url', ''), // Col 3
        embed_url: getValue(row, 'embed_url', ''),         // Col 4
        views: getValue(row, 'video_views', 0) || getValue(row, 'views', 0), // Col 5
        reach: getValue(row, 'reach', 0),                  // Col 6
        likes: getValue(row, 'likes', 0),                  // Col 7
        comments: getValue(row, 'comments', 0),            // Col 8
        shares: getValue(row, 'shares', 0),                // Col 9
        create_time: getValue(row, 'create_time', ''),     // Col 1
        newFollowers: getValue(row, 'new_followers', 0),   // Col 18 (R)
        total_time_watched: getValue(row, 'total_time_watched', 0), // Col 11
        full_video_watched_rate: getValue(row, 'full_video_watched_rate', 0),
        engagement_rate: (getValue(row, 'video_views', 0) || getValue(row, 'views', 0)) > 0 
          ? ((getValue(row, 'likes', 0) + getValue(row, 'comments', 0) + getValue(row, 'shares', 0)) / (getValue(row, 'video_views', 0) || getValue(row, 'views', 0))) * 100 
          : 0 // Col 10
      }))
      .sort((a, b) => b.views - a.views); // Return all videos sorted by views (unlimited)
    
    // Calculate content metrics from ALL post data (not just top 10)
    let totalTimeWatchedAllVideos = 0;
    let totalSumOfAverageTime = 0;
    let totalVideoCount = data.length;
    let totalVideoViews = 0;
    let totalReach = 0;
    let totalLikes = 0;
    let totalShares = 0;
    let totalComments = 0;
    let totalFullWatchedNumerator = 0;
    let totalViewsForAvg = 0;
    
    data.forEach(row => {
      const views = getValue(row, 'video_views', 0) || getValue(row, 'views', 0);
      const rate = getValue(row, 'full_video_watched_rate', 0);
      
      totalTimeWatchedAllVideos += getValue(row, 'total_time_watched', 0);
      totalSumOfAverageTime += getValue(row, 'average_time_watched', 0);
      totalVideoViews += views;
      totalReach += getValue(row, 'reach', 0);
      totalLikes += getValue(row, 'likes', 0);
      totalShares += getValue(row, 'shares', 0);
      totalComments += getValue(row, 'comments', 0);
      
      // For weighted average calculation
      totalFullWatchedNumerator += (rate * views);
      totalViewsForAvg += views;
    });
    
    // New calculation: Average of "average_time_watched" values
    const avgTimeWatched = totalVideoCount > 0 ? totalSumOfAverageTime / totalVideoCount : 0;
    
    // Performance over time
    const performanceOverTime = data
      .map(row => ({
        date: getValue(row, 'create_time', ''),
        views: getValue(row, 'video_views', 0) || getValue(row, 'views', 0),
        likes: getValue(row, 'likes', 0)
      }))
      .sort((a, b) => {
        const dateA = new Date(a.date);
        const dateB = new Date(b.date);
        return dateA - dateB;
      });
    
    // Engagement rate by video
    const engagementRate = data.map(row => {
      const views = getValue(row, 'video_views', 0) || getValue(row, 'views', 0);
      const likes = getValue(row, 'likes', 0);
      const comments = getValue(row, 'comments', 0);
      const shares = getValue(row, 'shares', 0);
      const rate = views > 0 ? ((likes + comments + shares) / views) * 100 : 0;
      
      const caption = getValue(row, 'caption', '');
      const captionStr = caption.length > 50 ? caption.substring(0, 50) : caption;
      
      return {
        item_id: getValue(row, 'item_id', ''),
        caption: captionStr,
        engagementRate: rate,
        views: views
      };
    }).sort((a, b) => b.engagementRate - a.engagementRate).slice(0, 20);
    
    // Weighted Full Watch Rate calculation
    const weightedFullWatchRate = totalViewsForAvg > 0 ? (totalFullWatchedNumerator / totalViewsForAvg) * 100 : 0;
    
    return {
      topVideos: topVideos,
      performanceOverTime: performanceOverTime,
      engagementRate: engagementRate,
      // New: Content page specific metrics
      contentMetrics: {
        totalTimeWatched: totalTimeWatchedAllVideos,
        avgTimeWatched: avgTimeWatched,
        videoCount: totalVideoCount,
        totalVideoViews: totalVideoViews,
        totalReach: totalReach,
        totalLikes: totalLikes,
        totalShares: totalShares,
        totalComments: totalComments,
        weightedFullWatchRate: weightedFullWatchRate
      }
    };
  } catch (error) {
    Logger.log('getPostPerformanceData: ERROR - ' + error.toString());
    return {
      topVideos: [],
      performanceOverTime: [],
      engagementRate: []
    };
  }
}

/**
 * Get audience demographics
 */
/**
 * Get audience demographics
 */
function getAudienceDemographics(filters = {}) {
  try {
    // 1. Try to get data from separate sheets first (preferred as per user request)
    // Profile-level charts should IGNORE the specific caption filter to stay representative of the whole account
    // Pre-calculate targetItemIds once for all post-level sheets
    let targetItemIds = null;
    if (filters.caption) {
      const selectedCaps = Array.isArray(filters.caption) ? filters.caption : [filters.caption];
      if (!selectedCaps.includes('All')) {
        targetItemIds = selectedCaps.map(cap => getItemIdForCaption_(cap)).filter(id => id).map(String);
      }
    }

    const demographicsGenders = getDemographicsFromSheet_('profile_data_audience_genders', 'gender', filters, true);
    const demographicsAges = getDemographicsFromSheet_('profile_data_audience_ages', 'age', filters, true);
    const demographicsCountries = getDemographicsFromSheet_('profile_data_audience_countries', 'country', filters, true);
    const demographicsCities = getDemographicsFromSheet_('profile_data_audience_cities', 'city', filters, true);
    
    // Pass pre-calculated targetItemIds to post-level calls
    const contentGenders = getDemographicsFromSheet_('post_data_audience_genders', 'gender', filters, false, targetItemIds);
    const contentCountries = getDemographicsFromSheet_('post_data_audience_countries', 'country', filters, false, targetItemIds);
    const impressionSources = getDemographicsFromSheet_('post_data_impression_sources', 'source', filters, false, targetItemIds);
    const audienceTypes = getDemographicsFromSheet_('post_data_audience_types', 'type', filters, false, targetItemIds);
    
    const hourlyFromSheet = getDemographicsFromSheet_('profile_data_audience_activity', 'hour', filters, true);
    
    if (demographicsGenders.length > 0 || contentGenders.length > 0 || contentCountries.length > 0 || audienceTypes.length > 0 || demographicsAges.length > 0 || hourlyFromSheet.length > 0 || impressionSources.length > 0) {
      
      const { data, headerMap } = getCachedProfileData_();
      const filteredData = filterDataByDate_(data, headerMap, filters);
      
      return JSON.stringify({
        status: 'success',
        ages: demographicsAges,
        genders: demographicsGenders,
        contentGenders: contentGenders,
        contentCountries: contentCountries,
        impressionSources: impressionSources,
        audienceTypes: audienceTypes,
        countries: demographicsCountries || [],
        cities: demographicsCities || [],
        hourlySnapshot: hourlyFromSheet || [],
        activityHeatmap: getFollowerActivityHeatmap_(filters),
        hourly: getAggregatedHourlyActivity_(filteredData, headerMap, filters),
        // Raw data for client-side filtering (optimization)
        rawContentGenders: getRawSheetData_('post_data_audience_genders', 'gender'),
        rawContentCountries: getRawSheetData_('post_data_audience_countries', 'country'), // Add support for Countries
        rawImpressionSources: getRawSheetData_('post_data_impression_sources', 'source'), // Add support for Sources (Impression Sources)
        rawAudienceTypes: getRawSheetData_('post_data_audience_types', 'type')   // Add support for Types (Audience Types)
      });
    }

    // 2. Fallback to JSON fields in main sheet if separate sheets not found
    try {
      detectProfileSheet();
    } catch (e) {
      Logger.log('⚠️ Sheet detection warning: ' + e.toString());
    }
    
    const { data, headerMap } = getCachedProfileData_();
    const filteredData = filterDataByDate_(data, headerMap, filters);
    
    // Get latest date data
    const sortedData = [...filteredData].sort((a, b) => {
      return new Date(b[headerMap.date]) - new Date(a[headerMap.date]);
    });
    
    if (sortedData.length === 0) {
      return JSON.stringify({
        status: 'success',
        ages: [],
        genders: [],
        countries: [],
        cities: [],
        hourly: null
      });
    }
    
    const latest = sortedData[0];
    
    // Helper to safely get JSON field
    const getJSONField = (row, key) => {
      const idx = headerMap[key];
      if (idx === undefined) return null;
      return row[idx] || null;
    };
    
    // Parse demographics
    const demographics = {
      status: 'success',
      ages: parseJSONField(getJSONField(latest, 'audience_ages')),
      genders: parseJSONField(getJSONField(latest, 'audience_genders')),
      contentGenders: [],
      contentCountries: [],
      impressionSources: [],
      audienceTypes: [],
      countries: parseJSONField(getJSONField(latest, 'audience_countries')),
      cities: parseJSONField(getJSONField(latest, 'audience_cities')),
      hourlySnapshot: [],
      activityHeatmap: getFollowerActivityHeatmap_(filters),
      hourly: getAggregatedHourlyActivity_(filteredData, headerMap, filters)
    };
    
    return JSON.stringify(demographics);
  } catch (error) {
    Logger.log('getAudienceDemographics: ERROR - ' + error.toString());
    return JSON.stringify({
      status: 'error',
      message: error.toString(),
      ages: [],
      genders: [],
      countries: [],
      cities: [],
      hourly: []
    });
  }
}

/**
 * Filter data by date range
 */
function filterDataByDate_(data, headerMap, filters) {
  const startDate = filters.startDate ? new Date(filters.startDate) : null;
  const endDate = filters.endDate ? new Date(filters.endDate) : null;
  if (startDate) startDate.setHours(0, 0, 0, 0);
  if (endDate) endDate.setHours(23, 59, 59, 999);

  return data.filter(row => {
    const rowDate = row[headerMap.date];
    if (!rowDate) return false;
    const rowDateObj = new Date(rowDate);
    if (isNaN(rowDateObj.getTime())) return false;
    if (startDate && rowDateObj < startDate) return false;
    if (endDate && rowDateObj > endDate) return false;
    return true;
  });
}

/**
 * Get demographics data from a specific sheet
 */
function getDemographicsFromSheet_(sheetName, typeLabel, filters = {}, ignoreCaptionFilter = false, precalculatedItemIds = null) {
  const values = getSheetValuesCached_(sheetName);
  if (!values || values.length <= 1) return [];
  
  const headers = values[0].map(h => String(h).toLowerCase().trim());
  
  // Find Label column: priority to 'metric_label', then 'gender'/'age', then 'label'
  let labelIdx = headers.indexOf('metric_label');
  if (labelIdx === -1) {
    labelIdx = headers.findIndex(h => h === typeLabel || h === 'label' || h.includes('dimension'));
  }

  // Find Count column: priority to 'estimated_count', then 'count', then 'value'
  let countIdx = headers.indexOf('estimated_count');
  if (countIdx === -1) {
    countIdx = headers.findIndex(h => h === 'count' || h === 'value' || h.includes('number'));
  }
  
  const dateIdx = headers.findIndex(h => h.includes('date') || h.includes('ngày') || h.includes('time') || h.includes('day') || h.includes('thời_gian'));
  
  if (labelIdx === -1 || countIdx === -1) {
    Logger.log(`[DEMO] ${sheetName}: Could not find headers. labelIdx=${labelIdx}, countIdx=${countIdx}`);
    return [];
  }
  
  let rows = values.slice(1);
  const isPostData = sheetName.startsWith('post_data_');
  
  // Find item_id column for post data filtering
  let itemIdIdx = headers.indexOf('item_id');
  if (itemIdIdx === -1) itemIdIdx = headers.indexOf('item id');

  // Selective caption filtering: 
  let targetItemIds = precalculatedItemIds;
  if (!targetItemIds && !ignoreCaptionFilter && isPostData && filters.caption) {
    const selectedCaps = Array.isArray(filters.caption) ? filters.caption : [filters.caption];
    if (!selectedCaps.includes('All')) {
      targetItemIds = selectedCaps.map(cap => getItemIdForCaption_(cap)).filter(id => id).map(String);
    }
  }

  if (dateIdx !== -1 || (targetItemIds && targetItemIds.length > 0)) {
    const startDate = filters.startDate ? new Date(filters.startDate) : null;
    const endDate = filters.endDate ? new Date(filters.endDate) : null;
    if (startDate) startDate.setHours(0, 0, 0, 0);
    if (endDate) endDate.setHours(23, 59, 59, 999);

    // 1. Filter by date and item_id
    const filteredRows = rows.filter(row => {
      // Date filter
      if (dateIdx !== -1) {
        const d = new Date(row[dateIdx]);
        if (!isNaN(d.getTime())) {
          if (startDate && d < startDate) return false;
          if (endDate && d > endDate) return false;
        }
      }
      
      // Item ID filter (Multi-select)
      if (targetItemIds && targetItemIds.length > 0) {
        if (itemIdIdx === -1 || !targetItemIds.includes(String(row[itemIdIdx]))) {
          return false;
        }
      }
      
      return true;
    });

    Logger.log(`[DEMO] ${sheetName}: ${filteredRows.length} rows match filters. isPostData=${isPostData}, multiSelectCount=${targetItemIds ? targetItemIds.length : 0}`);

    if (isPostData) {
      // For post data, we aggregate ALL matches in the filtered range
      rows = filteredRows;
    } else {
      // For profile data, we only want the latest snapshot within range
      let latestRows = findLatestValidSnapshot_(filteredRows, dateIdx, countIdx);

      if (latestRows.length === 0) {
        // Fallback: Find absolute latest valid in the whole sheet
        Logger.log(`[DEMO] ${sheetName}: No valid data in range, scanning global sheet`);
        latestRows = findLatestValidSnapshot_(rows, dateIdx, countIdx);
      }
      rows = latestRows;
    }
    
    Logger.log(`[DEMO] ${sheetName}: Final selection has ${rows.length} rows`);
  }

  // 4. Group and aggregate data by label
  const groupedData = {};
  rows.forEach(row => {
    let rawLabel = String(row[labelIdx] || '').trim();
    if (!rawLabel || rawLabel.toLowerCase() === 'total' || rawLabel.toLowerCase() === 'grand total') return;
    
    let label = rawLabel;
    
    // Normalize labels
    if (typeLabel === 'gender') {
      const lower = label.toLowerCase();
      // Check female first because 'female' contains 'male'
      if (lower.includes('female') || lower === 'nữ') label = 'Female';
      else if (lower.includes('male') || lower === 'nam') label = 'Male';
      else if (lower.includes('other') || lower === 'khác' || lower === 'other_vv') label = 'Other';
      else {
        Logger.log(`[DEMO] ${sheetName}: Unrecognized gender label found: "${rawLabel}"`);
      }
    }

    if (!groupedData[label]) {
      groupedData[label] = {
        [typeLabel]: label,
        label: label,
        rawLabel: rawLabel,
        value: 0,
        count: 0
      };
    }
    const val = parseFloat(String(row[countIdx]).replace(/[,.]/g, '')) || 0;
    if (val > 0) {
      groupedData[label].value += val;
      groupedData[label].count += val;
    }
  });

  const data = Object.values(groupedData);
  Logger.log(`[DEMO] ${sheetName} final results: ${JSON.stringify(data.map(d => ({l: d.label, v: d.value})))}`);

  // Sort by value desc
  data.sort((a, b) => b.value - a.value);

  // Calculate percentages
  const total = data.reduce((sum, item) => sum + item.value, 0);
  if (total > 0) {
    data.forEach(item => {
      item.percentage = (item.value / total) * 100;
    });
  }

  return data;
}

/**
 * Get raw data rows from a sheet for client-side processing
 */
function getRawSheetData_(sheetName, typeLabel) {
  try {
    const values = getSheetValuesCached_(sheetName);
    if (!values || values.length <= 1) return [];
    
    const headers = values[0].map(h => String(h).toLowerCase().trim());
    
    // Find columns
    let labelIdx = headers.indexOf('metric_label');
    if (labelIdx === -1) {
      labelIdx = headers.findIndex(h => h === typeLabel || h === 'label' || h.includes('dimension'));
    }
    
    let countIdx = headers.indexOf('estimated_count');
    if (countIdx === -1) {
      // Fallback to value if estimated_count not found (but projected data relies on estimated)
      countIdx = headers.findIndex(h => h === 'count' || h === 'value');
    }
    
    // For post/content data, we need item_id/create_time to map to videos, OR the date column directly
    // post_data sub-sheets have 'date' column which is usually the post create_time
    const dateIdx = headers.findIndex(h => h.includes('date') || h.includes('time'));
    
    // Map data
    if (labelIdx === -1 || countIdx === -1) return [];
    
    // Limit result size? If huge, we might crash. 
    // Optimization: Only return [date, label, count] to save bandwidth
    const rows = values.slice(1).map(row => {
      // Basic normalization
      const val = parseFloat(String(row[countIdx]).replace(/[,.]/g, '')) || 0;
      if (val <= 0) return null; // Skip zeros
      
      let label = String(row[labelIdx] || '');
      // Normalize labels basic
      if (typeLabel === 'gender') {
        const lower = label.toLowerCase();
        if (lower.includes('female') || lower === 'nữ') label = 'Female';
        else if (lower.includes('male') || lower === 'nam') label = 'Male';
        else if (lower.includes('other')) label = 'Other';
      }
      
      // Date is crucial for filtering
      const dateVal = dateIdx !== -1 ? row[dateIdx] : null;
      
      return {
        d: dateVal, // Short keys for payload size
        l: label,
        v: val
      };
    }).filter(r => r !== null);
    
    return rows;
  } catch (e) {
    Logger.log(`Error getting raw data for ${sheetName}: ${e}`);
    return [];
  }
}
/**
 * Aggregate hourly activity from filtered profile data or separate sheet
 */
function getAggregatedHourlyActivity_(filteredProfileData, profileHeaderMap, filters) {
  try {
    // 1. Try separate sheet first if it exists
    const activitySheet = detectAudienceActivitySheet();
    if (activitySheet) {
      const { data: actData, headerMap: actHeaderMap } = getCachedAudienceActivityData_();
      const start = filters.startDate ? new Date(filters.startDate) : null;
      const end = filters.endDate ? new Date(filters.endDate) : null;
      if (start) start.setHours(0, 0, 0, 0);
      if (end) end.setHours(23, 59, 59, 999);
      
      const hourTotals = Array(24).fill(0);
      const hourCounts = Array(24).fill(0);
      
      actData.forEach(row => {
        // Date filter
        if (actHeaderMap.date !== undefined) {
          const dStr = row[actHeaderMap.date];
          if (dStr) {
            const d = new Date(dStr);
            if (!isNaN(d.getTime())) {
              if (start && d < start) return;
              if (end && d > end) return;
            }
          }
        }
        
        let hr = -1;
        if (actHeaderMap.hour !== undefined) hr = parseInt(row[actHeaderMap.hour]);
        else if (actHeaderMap.time !== undefined) hr = new Date(row[actHeaderMap.time]).getHours();
        
        const val = parseFloat(row[actHeaderMap.value]) || 0;
        if (hr >= 0 && hr < 24) {
          hourTotals[hr] += val;
          hourCounts[hr]++;
        }
      });
      
      if (hourTotals.some(v => v > 0)) {
        return hourTotals.map((total, h) => ({
          hour: h,
          count: hourCounts[h] > 0 ? Math.round(total / hourCounts[h]) : 0
        }));
      }
    }
    
    // 2. Fallback: Aggregate from profile_data JSON fields
    const hourTotals = Array(24).fill(0);
    const hourCounts = Array(24).fill(0);
    
    filteredProfileData.forEach(row => {
      const jsonStr = row[profileHeaderMap.audience_activity];
      if (jsonStr) {
        const hourly = parseJSONField(jsonStr);
        if (Array.isArray(hourly)) {
          hourly.forEach(h => {
            const hr = parseInt(h.hour);
            const val = parseFloat(h.count || h.value) || 0;
            if (hr >= 0 && hr < 24) {
              hourTotals[hr] += val;
              hourCounts[hr]++;
            }
          });
        }
      }
    });

    if (hourTotals.some(v => v > 0)) {
      return hourTotals.map((total, h) => ({
        hour: h,
        count: hourCounts[h] > 0 ? Math.round(total / hourCounts[h]) : 0
      }));
    }
  } catch (e) {
    Logger.log('Error aggregating hourly activity: ' + e.toString());
  }
  return [];
}

/**
 * Helper to parse JSON fields
 */
function parseJSONField(field) {
  if (!field) return [];
  try {
    if (typeof field === 'string') {
      return JSON.parse(field);
    }
    return field;
  } catch (e) {
    return [];
  }
}

/**
 * Helper to get item_id from caption
 */
function getItemIdForCaption_(caption) {
  if (!caption || caption === 'All') return null;
  try {
    const { data, headerMap } = getCachedPostData_();
    const capIdx = headerMap.caption;
    const idIdx = headerMap.item_id;
    if (capIdx === undefined || idIdx === undefined) return null;
    
    const match = data.find(row => String(row[capIdx]) === String(caption));
    return match ? match[idIdx] : null;
  } catch (e) {
    Logger.log('getItemIdForCaption_: Error - ' + e.toString());
    return null;
  }
}

/**
 * Helper: Group rows by date and find the latest group with sum(count) > 0
 */
function findLatestValidSnapshot_(candidateRows, dateIdx, countIdx) {
  if (candidateRows.length === 0) return [];
  
  // Group by normalized date (start of day)
  const dateGroups = {};
  candidateRows.forEach(row => {
    const d = new Date(row[dateIdx]);
    if (isNaN(d.getTime())) return;
    d.setHours(0,0,0,0);
    const t = d.getTime();
    if (!dateGroups[t]) dateGroups[t] = [];
    dateGroups[t].push(row);
  });

  // Sort dates descending
  const sortedDates = Object.keys(dateGroups).map(Number).sort((a, b) => b - a);
  
  // Scan for latest with data > 0
  for (const t of sortedDates) {
    const groupRows = dateGroups[t];
    const sum = groupRows.reduce((a, b) => a + (parseFloat(b[countIdx]) || 0), 0);
    if (sum > 0) {
      Logger.log(`[DEMO] Found valid snapshot at time ${t} with ${groupRows.length} rows`);
      return groupRows;
    }
  }
  return [];
}

/**
 * Get cached profile data
 */
function getCachedProfileData_() {
  const now = new Date().getTime();
  
  // Check in-memory cache
  if (dataCache && dataCache.timestamp && (now - dataCache.timestamp < CACHE_DURATION)) {
    Logger.log('[CACHE] Using in-memory cache');
    return { data: dataCache.data, headerMap: dataCache.headerMap, version: dataCache.version };
  }
  
  Logger.log('[CACHE] Reading fresh data from spreadsheet');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Auto-detect sheet if not set
  const sheetName = detectProfileSheet();
  const values = getSheetValuesCached_(sheetName);
  
  if (!values || values.length <= 1) {
    throw new Error(`Sheet "${sheetName}" not found or has no data`);
  }
  
  const headers = values[0];
  const headerMap = {};
  
  // Create header map with normalized keys
  headers.forEach((h, i) => {
    const normalizedKey = normalizeHeader(h);
    const originalKey = String(h);
    
    // Store both normalized and original
    headerMap[normalizedKey] = i;
    headerMap[originalKey] = i;
    
    // Also store common variations
    if (normalizedKey.includes('date') || normalizedKey.includes('ngay') || normalizedKey.includes('day')) {
      headerMap.date = i;
    }
    // Strict mapping for Followers
    if (normalizedKey === 'followers_count' || normalizedKey === 'followers' || normalizedKey === 'total_followers') {
      headerMap.followers_count = i;
      headerMap.followers_exact = true;
    } else if (normalizedKey.includes('followers') && !normalizedKey.includes('new') && !normalizedKey.includes('lost') && !normalizedKey.includes('daily') && !headerMap.followers_exact) {
      headerMap.followers_count = i;
    }

    // Strict mapping for Video Views
    if (normalizedKey === 'video_views' || normalizedKey === 'videoviews' || normalizedKey === 'total_views') {
      headerMap.video_views = i;
      headerMap.video_views_exact = true;
    } else if ((normalizedKey.includes('views') || normalizedKey.includes('view')) && !normalizedKey.includes('unique') && !normalizedKey.includes('profile') && !headerMap.video_views_exact) {
      headerMap.video_views = i;
    }

    // Strict mapping for Profile Views
    if (normalizedKey === 'profile_views' || normalizedKey === 'profileviews') {
      headerMap.profile_views = i;
      headerMap.profile_views_exact = true;
    } else if (normalizedKey.includes('profile_views') && !headerMap.profile_views_exact) {
      headerMap.profile_views = i;
    }

    // Strict mapping for Daily Total Followers
    if (normalizedKey === 'daily_total_followers') {
      headerMap.daily_total_followers = i;
      headerMap.daily_total_followers_exact = true;
    } else if (normalizedKey.includes('daily_total_followers') && !headerMap.daily_total_followers_exact) {
      headerMap.daily_total_followers = i;
    }

    // Strict mapping for Daily New Followers
    if (normalizedKey === 'daily_new_followers') {
        headerMap.daily_new_followers = i;
        headerMap.daily_new_followers_exact = true;
    } else if (normalizedKey.includes('daily_new_followers') && !headerMap.daily_new_followers_exact) {
        headerMap.daily_new_followers = i;
    }

    if (normalizedKey.includes('unique_video_views') || normalizedKey.includes('video_reach')) {
      headerMap.unique_video_views = i;
    }
    if (normalizedKey === 'likes' || normalizedKey === 'like') {
      headerMap.likes = i;
    }
    if (normalizedKey === 'comments' || normalizedKey === 'comment') {
      headerMap.comments = i;
    }
    if (normalizedKey === 'shares' || normalizedKey === 'share') {
      headerMap.shares = i;
    }

    // Map Audience JSON fields
    if (normalizedKey.includes('audience_activity') || normalizedKey === 'activity') {
      headerMap.audience_activity = i;
    }
    if (normalizedKey.includes('audience_genders') || normalizedKey === 'genders') {
      headerMap.audience_genders = i;
    }
    if (normalizedKey.includes('audience_ages') || normalizedKey === 'ages') {
      headerMap.audience_ages = i;
    }
    if (normalizedKey.includes('audience_countries') || normalizedKey === 'countries') {
      headerMap.audience_countries = i;
    }
    if (normalizedKey.includes('audience_cities') || normalizedKey === 'cities') {
      headerMap.audience_cities = i;
    }
  });
  
  // Ensure critical columns are mapped (try to find by partial match)
  if (headerMap.date === undefined) {
    for (let i = 0; i < headers.length; i++) {
      const normalized = normalizeHeader(headers[i]);
      if (normalized.includes('date') || normalized.includes('ngay') || normalized.includes('day') || normalized.includes('time')) {
        headerMap.date = i;
        break;
      }
    }
  }
  
  if (headerMap.followers_count === undefined) {
    for (let i = 0; i < headers.length; i++) {
      const normalized = normalizeHeader(headers[i]);
      if ((normalized.includes('followers') || normalized.includes('follower')) && !normalized.includes('daily')) {
        headerMap.followers_count = i;
        headerMap.followers = i;
        break;
      }
    }
  }
  
  if (headerMap.video_views === undefined) {
    for (let i = 0; i < headers.length; i++) {
      const normalized = normalizeHeader(headers[i]);
      if (normalized.includes('views') || normalized.includes('view')) {
        headerMap.video_views = i;
        headerMap.views = i;
        break;
      }
    }
  }
  
  // Filter out empty rows
  const data = values.slice(1).filter(row => {
    const dateIdx = headerMap.date;
    if (dateIdx === undefined) {
      // If no date column, use first column or skip filtering
      return row[0] || false;
    }
    return row[dateIdx];
  });
  
  Logger.log(`[CACHE] Loaded ${data.length} rows from sheet "${sheetName}"`);
  Logger.log(`[CACHE] Headers found: ${headers.slice(0, 10).join(', ')}...`);
  Logger.log(`[CACHE] Mapped columns: date=${headerMap.date}, followers=${headerMap.followers_count}, views=${headerMap.video_views}`);
  
  const newVersion = now.toString();
  
  // Store in memory
  dataCache = {
    data: data,
    headerMap: headerMap,
    timestamp: now,
    version: newVersion
  };
  
  return { data: data, headerMap: headerMap, version: newVersion };
}

/**
 * Get follower activity heatmap (Pivot: Hour vs Day of Week)
 */
function getFollowerActivityHeatmap_(filters = {}) {
  try {
    const sheetName = 'profile_data_audience_activity';
    const values = getSheetValuesCached_(sheetName);
    if (!values || values.length <= 1) return [];
    
    const headers = values[0].map(h => String(h).toLowerCase().trim());
    const dateIdx = headers.findIndex(h => h.includes('date') || h.includes('ngày') || h.includes('time') || h.includes('day'));
    const labelIdx = headers.indexOf('metric_label'); // Hour
    const valueIdx = headers.indexOf('value');
    
    if (dateIdx === -1 || labelIdx === -1 || valueIdx === -1) return [];
    
    const startDate = filters.startDate ? new Date(filters.startDate) : null;
    const endDate = filters.endDate ? new Date(filters.endDate) : null;
    if (startDate) startDate.setHours(0, 0, 0, 0);
    if (endDate) endDate.setHours(23, 59, 59, 999);
    
    // Initialize 2D map: hour (0-23) -> day (0-6, where 0 is Sunday, or 1 is Monday?)
    // JavaScript Date.getDay() returns 0 for Sunday, 1 for Monday... 6 for Saturday.
    // Let's use 1-7 for Mon-Sun to match standard pivot expectation: Mon=1, Sun=7
    const pivot = {};
    for (let h = 0; h < 24; h++) {
      pivot[h] = { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0, 7: 0 };
    }
    
    values.slice(1).forEach(row => {
      const d = new Date(row[dateIdx]);
      if (isNaN(d.getTime())) return;
      
      if (startDate && d < startDate) return;
      if (endDate && d > endDate) return;
      
      const day = d.getDay(); // 0(Sun) - 6(Sat)
      const pivotDay = day === 0 ? 7 : day; // Convert 0->7, 1->1 ... 6->6 (Mon=1, Tue=2, Sat=6, Sun=7)
      
      const hr = parseInt(row[labelIdx]);
      const val = parseFloat(row[valueIdx]) || 0;
      
      if (hr >= 0 && hr < 24) {
        pivot[hr][pivotDay] += val;
      }
    });
    
    return pivot;
  } catch (e) {
    Logger.log('Error generating activity heatmap: ' + e.toString());
    return [];
  }
}

/**
 * Get cached post data
 */
function getCachedPostData_() {
  const now = new Date().getTime();
  
  // Check in-memory cache
  if (postDataCache && postDataCache.timestamp && (now - postDataCache.timestamp < CACHE_DURATION)) {
    Logger.log('[CACHE] Using in-memory post cache');
    return { data: postDataCache.data, headerMap: postDataCache.headerMap };
  }
  
  Logger.log('[CACHE] Reading fresh post data from spreadsheet');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Auto-detect sheet if not set
  const sheetName = detectPostSheet();
  const values = getSheetValuesCached_(sheetName);
  
  if (!values || values.length <= 1) {
    // Return empty if sheet doesn't exist or no data
    return { data: [], headerMap: {} };
  }
  
  const headers = values[0];
  const headerMap = {};
  
  // Create header map with normalized keys
  headers.forEach((h, i) => {
    const normalizedKey = normalizeHeader(h);
    const originalKey = String(h);
    
    headerMap[normalizedKey] = i;
    headerMap[originalKey] = i;
    
    // Map common variations
    if (normalizedKey.includes('item_id') || normalizedKey.includes('itemid') || normalizedKey.includes('video_id')) {
      headerMap.item_id = i;
    }
    if (normalizedKey.includes('caption')) {
      headerMap.caption = i;
    }
    const isExactVideoViews = normalizedKey === 'video_views' || normalizedKey === 'videoviews';
    const isPartialVideoViews = normalizedKey.includes('video_views') || normalizedKey.includes('views');

    if (isExactVideoViews) {
      headerMap.video_views = i;
      headerMap.video_views_exact = true; // Mark as exact to prevent overwrite
    } else if (isPartialVideoViews && !headerMap.video_views_exact) {
      headerMap.video_views = i; 
    }
    // Strict mapping for Likes
    if (normalizedKey === 'likes' || normalizedKey === 'like') {
      headerMap.likes = i;
      headerMap.likes_exact = true;
    } else if ((normalizedKey.includes('likes') || normalizedKey.includes('like')) && !headerMap.likes_exact) {
      headerMap.likes = i;
    }

    // Strict mapping for Comments
    if (normalizedKey === 'comments' || normalizedKey === 'comment') {
      headerMap.comments = i;
      headerMap.comments_exact = true;
    } else if ((normalizedKey.includes('comments') || normalizedKey.includes('comment')) && !headerMap.comments_exact) {
      headerMap.comments = i;
    }

    // Strict mapping for Shares
    if (normalizedKey === 'shares' || normalizedKey === 'share') {
      headerMap.shares = i;
      headerMap.shares_exact = true;
    } else if ((normalizedKey.includes('shares') || normalizedKey.includes('share')) && !headerMap.shares_exact) {
      headerMap.shares = i;
    }
    if (normalizedKey.includes('create_time') || normalizedKey.includes('create') || normalizedKey.includes('date')) {
      headerMap.create_time = i;
    }
    if (normalizedKey.includes('new_follower')) {
      headerMap.new_followers = i;
    }
  });
  
  // Ensure item_id is mapped
  if (headerMap.item_id === undefined) {
    for (let i = 0; i < headers.length; i++) {
      const normalized = normalizeHeader(headers[i]);
      if (normalized.includes('item') || normalized.includes('id') || normalized.includes('video')) {
        headerMap.item_id = i;
        break;
      }
    }
  }
  
  const itemIdIdx = headerMap.item_id !== undefined ? headerMap.item_id : 0;
  const data = values.slice(1).filter(row => row[itemIdIdx]);
  
  // Store in memory
  postDataCache = {
    data: data,
    headerMap: headerMap,
    timestamp: now
  };
  
  return { data: data, headerMap: headerMap };
}

/**
 * Clear all caches
 */
function clearAllCaches() {
  Logger.log('[CACHE] Clearing all server caches...');
  dataCache = null;
  postDataCache = null;
  // Reset sheet names to force re-detection
  SHEET_NAME_PROFILE = null;
  SHEET_NAME_POSTS = null;
  SHEET_NAME_AUDIENCE_ACTIVITY = null;
  audienceActivityCache = null;
  return true;
}

/**
 * Get list of all sheets and detected sheet names (for debugging)
 */
function getSheetInfo() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const allSheets = ss.getSheets().map(s => ({
      name: s.getName(),
      rowCount: s.getLastRow(),
      colCount: s.getLastColumn()
    }));
    
    // Try to detect sheets
    let detectedProfile = 'Not detected';
    let detectedPost = 'Not detected';
    
    try {
      detectedProfile = detectProfileSheet();
    } catch (e) {
      detectedProfile = 'Error: ' + e.message;
    }
    
    try {
      const postSheet = detectPostSheet();
      detectedPost = postSheet || 'Not found (optional)';
    } catch (e) {
      detectedPost = 'Error: ' + e.message;
    }
    
    return JSON.stringify({
      status: 'success',
      allSheets: allSheets,
      detectedProfileSheet: detectedProfile,
      detectedPostSheet: detectedPost
    });
  } catch (error) {
    return JSON.stringify({
      status: 'error',
      message: error.toString()
    });
  }
}

/**
 * Get benchmark data from sheet
 */

/**
 * Auto-detect Benchmark Sheet
 */
function detectBenchmarkSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Check exact name first
  if (ss.getSheetByName('benchmark_data')) return 'benchmark_data';
  if (ss.getSheetByName('Benchmarks Market')) return 'Benchmarks Market';
  if (ss.getSheetByName('Benchmarks')) return 'Benchmarks';
  if (ss.getSheetByName('benchmarks')) return 'benchmarks'; // Added per request
  
  // 2. Scan all sheets
  const sheets = ss.getSheets();
  const searchTerms = ['benchmark', 'benchmarks', 'market', 'category', 'industry'];
  
  for (let sheet of sheets) {
    const name = sheet.getName().toLowerCase();
    
    // Skip if it looks like other data
    if (name.includes('profile') || 
        name.includes('post') || 
        name.includes('activity') || 
        name.includes('token') ||
        name.includes('config')) continue;
        
    if (searchTerms.some(term => name.includes(term))) {
      return sheet.getName();
    }
  }
  
  return null;
}

/**
 * Get benchmark data from sheet (Robust Version)
 */
function getBenchmarkData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheetName = 'benchmark_data';
    
    // Try to auto-detect just in case
    const detectedName = detectBenchmarkSheet();
    if (detectedName) {
      sheetName = detectedName;
      Logger.log(`[BENCHMARKS] Auto-detected sheet: "${sheetName}"`);
    }
    
    const sheet = ss.getSheetByName(sheetName);
    
    if (!sheet || sheet.getLastRow() < 2) {
      Logger.log(`⚠️ Benchmark data sheet "${sheetName}" not found or empty.`);
      return [];
    }
    
    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(h => String(h));
    const normalizedHeaders = headers.map(normalizeHeader);
    
    Logger.log('[BENCHMARKS] Sheet headers: ' + headers.join(', '));
    
    // Helper to find index by multiple aliases
    const findIdxByAliases = (aliases) => {
      for (const alias of aliases) {
        const normalizedAlias = normalizeHeader(alias);
        // 1. Exact match on normalized header
        let idx = normalizedHeaders.indexOf(normalizedAlias);
        if (idx !== -1) return idx;
        
        // 2. Partial match check (if needed, but be careful)
        // idx = normalizedHeaders.findIndex(h => h.includes(normalizedAlias));
        // if (idx !== -1) return idx;
      }
      return -1;
    };
    
    // Define aliases for each column
    // The sheet might use snake_case (API) or Title Case (Display)
    const colMap = {
      category: ['business_category', 'category', 'industry', 'sector', 'business_type'],
      likes: ['average_likes', 'avg_likes', 'likes', 'like', 'avg_like'],
      comments: ['average_comments', 'avg_comments', 'comments', 'comment', 'avg_comment'],
      shares: ['average_shares', 'avg_shares', 'shares', 'share', 'avg_share'],
      videoCount: ['average_video_count', 'avg_video_count', 'video_count', 'videos', 'count', 'avg_posted'],
      followerCount: ['average_follower_count', 'avg_follower_count', 'follower_count', 'followers', 'avg_followers'],
      followerGrowth: ['average_follower_growth', 'avg_follower_growth', 'follower_growth', 'growth_rate', 'growth', 'avg_growth'],
      engagementRate: ['average_engagement_rate', 'avg_engagement_rate', 'engagement_rate', 'er', 'avg_er', 'engagement'],
      videoViews: ['average_video_views', 'avg_video_views', 'video_views', 'views', 'avg_views', 'avg_view']
    };
    
    // Find indices
    const categoryIdx = findIdxByAliases(colMap.category);
    const likesIdx = findIdxByAliases(colMap.likes);
    const commentsIdx = findIdxByAliases(colMap.comments);
    const sharesIdx = findIdxByAliases(colMap.shares);
    const videoCountIdx = findIdxByAliases(colMap.videoCount);
    const followerCountIdx = findIdxByAliases(colMap.followerCount);
    const followerGrowthIdx = findIdxByAliases(colMap.followerGrowth);
    const engagementRateIdx = findIdxByAliases(colMap.engagementRate);
    const videoViewsIdx = findIdxByAliases(colMap.videoViews);
    
    if (categoryIdx === -1) {
      Logger.log('❌ Error: Could not find Category column. Headers: ' + normalizedHeaders.join(', '));
      return [];
    }
    
    const benchmarks = [];
    for (let i = 1; i < data.length; i++) {
        // Skip empty rows
        if (!data[i][categoryIdx]) continue;

      benchmarks.push({
        category: data[i][categoryIdx],
        avgLikes: parseFloat(data[i][likesIdx]) || 0,
        avgComments: parseFloat(data[i][commentsIdx]) || 0,
        avgShares: parseFloat(data[i][sharesIdx]) || 0,
        avgVideoCount: parseFloat(data[i][videoCountIdx]) || 0,
        avgFollowerCount: parseFloat(data[i][followerCountIdx]) || 0,
        avgFollowerGrowth: parseFloat(data[i][followerGrowthIdx]) || 0,
        avgEngagementRate: parseFloat(data[i][engagementRateIdx]) || 0,
        avgVideoViews: parseFloat(data[i][videoViewsIdx]) || 0
      });
    }
    
    Logger.log(`[BENCHMARKS] Loaded ${benchmarks.length} rows successfully.`);
    return benchmarks;
  } catch (error) {
    Logger.log('getBenchmarkData Error: ' + error.toString());
    return [];
  }
}
