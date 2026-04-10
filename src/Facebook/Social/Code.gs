// ============================================
// FACEBOOK PAGE + POST INSIGHTS CONNECTOR
// Version: 2.1 - Bug Fix: Page Access Token validation
// API Version: v24.0
// ============================================

/**
 * Creates custom menu when spreadsheet opens
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('📊 Facebook Page Insights')
    .addItem('💻 Open Dashboard', 'showSidebar')
    .addToUi();
}

/**
 * Shows the main sidebar UI
 */
function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Facebook Page Insights')
    .setWidth(350);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Shows the Impressions Analytics Popup UI
 */
function showImpressionsAnalyticsUI() {
  const html = HtmlService.createHtmlOutputFromFile('ImpressionsAnalyticsUI')
    .setWidth(450)
    .setHeight(300);
  SpreadsheetApp.getUi().showModalDialog(html, 'Page Impressions Analytics');
}

/**
 * Wrapper to run analytics from UI
 */
function runManualImpressionsAnalytics() {
  try {
    createPageImpressionsAnalytics();
    return { success: true };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Opens the Execution Logs sheet
 */
function openExecutionLogs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logSheet = ss.getSheetByName('Execution_Logs');
  if (logSheet) {
    ss.setActiveSheet(logSheet);
  } else {
    SpreadsheetApp.getUi().alert('Execution_Logs sheet not found. Run an import first.');
  }
}

// ============================================
// CONFIGURATION
// ============================================

const FB_API_VERSION = 'v24.0';
const FB_BASE_URL = `https://graph.facebook.com/${FB_API_VERSION}`;
const RATE_LIMIT_DELAY_MS = 500; // Delay between API calls

// --- Checkpoint / Resume constants ---
const POST_CHK_KEY = 'POST_FETCH_CHK';       // Script Property key for checkpoint state
const MAX_EXEC_MS = 5.3 * 60 * 1000;         // 5m 18s safety margin before 6m limit
const POST_BATCH_SIZE = 1;                    // 1 post × 14 URLs = 14 req/batch → safe, no rateMax
const POST_BATCH_SLEEP = 2000;               // 2s sleep between posts (faster, 14 URLs won't rateMax)
const CHK_POSTS_SHEET = '_CHK_POSTS';         // Temp sheet: stores all post objects
const CHK_RESULTS_SHEET = '_CHK_RESULTS';     // Temp sheet: accumulates processed results

// Page-level metrics to fetch
const PAGE_METRICS = [
  // 'page_fans',          // Deprecated in New Pages Experience
  'page_impressions',      // Page Impressions
  'page_video_views',      // Page Video Views  
  'page_post_engagements'  // Post Engagements
];

// ============================================
// CREDENTIAL MANAGEMENT & AUTO-REFRESH
// ============================================

/**
 * Handle initial connection from Sidebar
 * Exchanges short-lived token for long-lived, saves credentials, and sets up refresh sheet/trigger
 */
function handleInitialConnection(appId, appSecret, shortToken) {
  try {
    // 1. Exchange for long-lived token
    const exchangeResult = exchangeForLongLivedToken(shortToken, appId, appSecret);
    if (!exchangeResult.success) {
      return { success: false, error: exchangeResult.error };
    }
    
    const longLivedToken = exchangeResult.access_token;
    
    // 2. Test connection with the new long-lived token
    const testResult = testConnection(longLivedToken);
    if (!testResult.success) {
      return { success: false, error: "Test connection with long-lived token failed: " + testResult.error };
    }
    
    // 3. Save credentials to Properties
    const props = PropertiesService.getUserProperties();
    props.setProperties({
      'FB_APP_ID': appId,
      'FB_APP_SECRET': appSecret,
      'FB_PAGE_ACCESS_TOKEN': longLivedToken
    });
    
    // 4. Write to "Auto refresh Access Token" sheet
    writeTokenToRefreshSheet(exchangeResult);
    
    // 5. Setup Trigger (10 days before expiry)
    setupAutoRefreshTrigger(exchangeResult.expires_in);
    
    return { 
      success: true, 
      longLivedToken: longLivedToken, 
      data: testResult.data 
    };
    
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Exchange short-lived token for a long-lived one
 */
function exchangeForLongLivedToken(shortToken, appId, appSecret) {
  try {
    const url = `https://graph.facebook.com/${FB_API_VERSION}/oauth/access_token` +
                `?grant_type=fb_exchange_token` +
                `&client_id=${appId}` +
                `&client_secret=${appSecret}` +
                `&fb_exchange_token=${shortToken}`;
                
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const content = response.getContentText();
    Logger.log(`Raw Exchange Response: ${content}`);
    const data = JSON.parse(content);
    
    if (data.error) {
      return { success: false, error: data.error.message };
    }
    
    // Default to 60 days (5184000 seconds) if expires_in is missing
    const expiresIn = data.expires_in || 5184000;
    
    return { 
      success: true, 
      access_token: data.access_token, 
      token_type: data.token_type, 
      expires_in: expiresIn 
    };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Write token info to "Auto refresh Access Token" sheet
 */
function writeTokenToRefreshSheet(tokenData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = "Auto refresh Access Token";
  let sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(['access_token', 'token_type', 'expires_in', 'refresh_date_human', 'timestamp']);
    sheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#4285f4').setFontColor('#ffffff');
  }
  
  const now = new Date();
  const expiresIn = Number(tokenData.expires_in) || 5184000;
  const refreshDate = new Date(now.getTime() + (expiresIn * 1000));
  
  sheet.appendRow([
    tokenData.access_token,
    tokenData.token_type || 'bearer',
    expiresIn,
    formatDateTime(refreshDate),
    now.getTime()
  ]);
  
  sheet.autoResizeColumns(1, 5);
}

/**
 * Setup trigger to refresh token 10 days before expiry
 */
function setupAutoRefreshTrigger(expiresInSeconds) {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'handleTokenAutoRefresh') {
      ScriptApp.deleteTrigger(t);
    }
  });
  
  const bufferSeconds = 10 * 24 * 60 * 60; // 10 days
  let triggerAfterSeconds = expiresInSeconds - bufferSeconds;
  
  if (triggerAfterSeconds <= 0) triggerAfterSeconds = 3600; 
  
  const triggerDate = new Date(new Date().getTime() + (triggerAfterSeconds * 1000));
  
  ScriptApp.newTrigger('handleTokenAutoRefresh')
    .timeBased()
    .at(triggerDate)
    .create();
    
  Logger.log('Scheduled token refresh at: ' + triggerDate);
}

/**
 * Handler for the auto-refresh trigger
 */
function handleTokenAutoRefresh() {
  try {
    const props = PropertiesService.getUserProperties();
    const appId = props.getProperty('FB_APP_ID');
    const appSecret = props.getProperty('FB_APP_SECRET');
    const currentToken = getPageAccessToken();
    
    if (!appId || !appSecret || !currentToken) {
      Logger.log('Auto-refresh failed: Missing credentials.');
      return;
    }
    
    const result = exchangeForLongLivedToken(currentToken, appId, appSecret);
    if (result.success) {
      props.setProperty('FB_PAGE_ACCESS_TOKEN', result.access_token);
      writeTokenToRefreshSheet(result);
      setupAutoRefreshTrigger(result.expires_in);
      Logger.log('Token refreshed successfully via trigger.');
    } else {
      Logger.log('Auto-refresh failed: ' + result.error);
    }
  } catch (e) {
    Logger.log('Auto-refresh exception: ' + e.message);
  }
}

/**
 * Get saved Page Access Token (prioritizes latest from Auto refresh sheet)
 */
function getPageAccessToken() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Auto refresh Access Token");
    
    if (sheet) {
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        const data = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
        if (data.length > 0) {
          let latestToken = data[0][0];
          let maxTimestamp = Number(data[0][4]) || 0;
          
          for (let i = 1; i < data.length; i++) {
            const timestamp = Number(data[i][4]) || 0;
            if (timestamp > maxTimestamp) {
              maxTimestamp = timestamp;
              latestToken = data[i][0];
            }
          }
          if (latestToken) return latestToken;
        }
      }
    }
    return PropertiesService.getUserProperties().getProperty('FB_PAGE_ACCESS_TOKEN');
  } catch (e) {
    Logger.log('Error getting token: ' + e.message);
    return null;
  }
}

/**
 * GET a fresh Page Access Token for a specific Page ID using the stored User Token.
 * Returns null if the page is not found or if the user token lacks permission.
 */
function getPageAccessTokenForPage(pageId) {
  const userToken = getPageAccessToken();
  if (!userToken) return null;
  
  try {
    const url = `${FB_BASE_URL}/me/accounts?fields=id,access_token&limit=100&access_token=${userToken}`;
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const data = JSON.parse(response.getContentText());
    
    if (data.error) {
      Logger.log('Error getting Page Access Token: ' + data.error.message);
      return null;
    }
    
    if (!data.data || data.data.length === 0) {
      Logger.log('getPageAccessTokenForPage: /me/accounts returned empty list. User token may lack pages_show_list permission.');
      return null;
    }
    
    const page = data.data.find(p => p.id === pageId);
    if (!page) {
      Logger.log(`getPageAccessTokenForPage: Page ID ${pageId} not found in /me/accounts list (${data.data.length} pages returned).`);
      return null;
    }
    
    return page.access_token;
  } catch (e) {
    Logger.log('Exception getting Page Access Token: ' + e.message);
    return null;
  }
}

// ============================================
// [FIX v2.1] VALIDATE & RESOLVE PAGE TOKEN
// ============================================

/**
 * Attempts to obtain a valid Page Access Token for the given pageId.
 * Strategy:
 *   1. Try /me/accounts with the stored User Long-lived Token.
 *   2. If that fails, inspect whether config.pageAccessToken is already a
 *      Page Token by calling /debug_token (requires App Token).  
 *      This avoids silently using a User Token for Page Insights calls,
 *      which causes the "pages_read_engagement permission" error.
 *   3. If we still cannot confirm a Page Token, throw a descriptive error.
 *
 * Returns: { token: string, source: string }
 * Throws:  Error with actionable message if no valid Page Token found.
 */
function resolvePageAccessToken(pageId, candidateToken) {
  // --- Attempt 1: fetch fresh Page Token from /me/accounts ---
  Logger.log(`[TokenResolve] Attempting to get Page Token via /me/accounts for Page ${pageId}...`);
  const freshPageToken = getPageAccessTokenForPage(pageId);

  if (freshPageToken) {
    Logger.log(`[TokenResolve] ✅ Got fresh Page Token from /me/accounts.`);
    return { token: freshPageToken, source: 'me/accounts' };
  }

  Logger.log(`[TokenResolve] ⚠️  /me/accounts did not return a token for Page ${pageId}.`);

  // --- Attempt 2: verify if candidateToken is already a Page Token ---
  if (candidateToken) {
    Logger.log(`[TokenResolve] Verifying candidateToken type via /debug_token...`);
    try {
      const appId = PropertiesService.getUserProperties().getProperty('FB_APP_ID');
      const appSecret = PropertiesService.getUserProperties().getProperty('FB_APP_SECRET');

      if (appId && appSecret) {
        const appToken = `${appId}|${appSecret}`;
        const debugUrl = `${FB_BASE_URL}/debug_token?input_token=${candidateToken}&access_token=${appToken}`;
        const debugResp = UrlFetchApp.fetch(debugUrl, { muteHttpExceptions: true });
        const debugData = JSON.parse(debugResp.getContentText());

        if (!debugData.error && debugData.data) {
          const tokenInfo = debugData.data;
          const tokenType = tokenInfo.type || 'unknown';
          const isValid   = tokenInfo.is_valid !== false;
          const scopes    = tokenInfo.scopes || [];

          Logger.log(`[TokenResolve] debug_token result → type: ${tokenType}, valid: ${isValid}, scopes: ${scopes.join(', ')}`);

          if (!isValid) {
            throw new Error(
              `Access Token is expired or invalid (type: ${tokenType}). ` +
              `Please re-connect the page via the Sidebar to generate a new token.`
            );
          }

          if (tokenType === 'PAGE') {
            // candidateToken is already a Page Token — safe to use
            Logger.log(`[TokenResolve] ✅ candidateToken is a valid PAGE token. Using it directly.`);
            return { token: candidateToken, source: 'candidate (PAGE type confirmed)' };
          }

          if (tokenType === 'USER') {
            // candidateToken is a User Token — will NOT work for Page Insights
            const missingPerms = [];
            const requiredScopes = ['pages_show_list', 'pages_read_engagement'];
            requiredScopes.forEach(s => { if (!scopes.includes(s)) missingPerms.push(s); });

            const permMsg = missingPerms.length > 0
              ? `Missing permissions: ${missingPerms.join(', ')}.`
              : `The token has the scopes but Page ${pageId} was not returned by /me/accounts (it may have been removed or the page role changed).`;

            throw new Error(
              `[TokenResolve] Cannot use a User Token for Page Insights. ${permMsg} ` +
              `Please re-connect the page via the Sidebar.`
            );
          }

          // Unknown token type — fall through to final error
          Logger.log(`[TokenResolve] ⚠️  Unrecognised token type "${tokenType}". Falling through to error.`);
        } else {
          Logger.log(`[TokenResolve] debug_token API error: ${debugData.error ? debugData.error.message : 'no data'}`);
        }
      } else {
        Logger.log(`[TokenResolve] App ID / Secret not stored — cannot call debug_token. Skipping type check.`);
      }
    } catch (verifyError) {
      // Re-throw only if it's our intentional error (not a network/parse error)
      if (verifyError.message.startsWith('[TokenResolve]') ||
          verifyError.message.startsWith('Access Token is expired') ||
          verifyError.message.startsWith('Cannot use a User Token')) {
        throw verifyError;
      }
      Logger.log(`[TokenResolve] Error during debug_token check: ${verifyError.message}`);
    }
  }

  // --- Attempt 3: no valid token found — throw actionable error ---
  throw new Error(
    `Could not obtain a valid Page Access Token for Page ${pageId}. ` +
    `Possible causes: (1) User Token has expired — reconnect via Sidebar; ` +
    `(2) Token is missing pages_show_list or pages_read_engagement permission; ` +
    `(3) Page role was revoked. ` +
    `Check Execution Logs for debug_token details.`
  );
}

/**
 * Delete saved credentials and clear triggers/sheet
 */
function deletePageAccessToken() {
  try {
    const props = PropertiesService.getUserProperties();
    props.deleteProperty('FB_PAGE_ACCESS_TOKEN');
    props.deleteProperty('FB_APP_ID');
    props.deleteProperty('FB_APP_SECRET');
    
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(t => {
      if (t.getHandlerFunction() === 'handleTokenAutoRefresh') {
        ScriptApp.deleteTrigger(t);
      }
    });
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Auto refresh Access Token");
    if (sheet) ss.deleteSheet(sheet);
    
    return true;
  } catch (e) {
    Logger.log('Error deleting credentials: ' + e.message);
    return false;
  }
}

/**
 * Test connection and get user info
 */
function testConnection(accessToken) {
  try {
    const url = `${FB_BASE_URL}/me?fields=id,name&access_token=${accessToken}`;
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const data = JSON.parse(response.getContentText());
    
    if (data.error) {
      return { success: false, error: data.error.message };
    }
    
    return { success: true, data: data };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Get list of Pages managed by the user
 */
function getManagedPages(accessToken) {
  try {
    const url = `${FB_BASE_URL}/me/accounts?fields=id,name,access_token,fan_count&limit=100&access_token=${accessToken}`;
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const data = JSON.parse(response.getContentText());
    
    if (data.error) {
      return { success: false, error: data.error.message };
    }
    
    return { success: true, pages: data.data || [] };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ============================================
// CORE DATA FETCHING FUNCTIONS
// ============================================

/**
 * Fetch all posts from a Page within date range
 */
function fetchPagePosts(pageId, pageAccessToken, dateStart, dateEnd) {
  try {
    const allPosts = [];
    const sinceTimestamp = Math.floor(new Date(dateStart).getTime() /1000);
    const untilTimestamp = Math.floor(new Date(dateEnd).getTime() / 1000) + 86400; // +1 day to include end date
    
    const fields = 'id,created_time,message,status_type,permalink_url,full_picture,attachments{media_type,type,subattachments}';
    let url = `${FB_BASE_URL}/${pageId}/posts?` +
              `fields=${encodeURIComponent(fields)}&` +
              `since=${sinceTimestamp}&until=${untilTimestamp}&` +
              `limit=100&access_token=${pageAccessToken}`;
    
    Logger.log(`Fetching posts from ${dateStart} to ${dateEnd}...`);
    
    // Handle pagination
    while (url) {
      const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      const data = JSON.parse(response.getContentText());
      
      if (data.error) {
        return { success: false, error: data.error.message, errorCode: data.error.code };
      }
      
      if (data.data && data.data.length > 0) {
        allPosts.push(...data.data);
        Logger.log(`Fetched ${data.data.length} posts (total: ${allPosts.length})`);
      }
      
      // Get next page URL
      url = data.paging && data.paging.next ? data.paging.next : null;
      
      // Rate limiting
      if (url) {
        Utilities.sleep(RATE_LIMIT_DELAY_MS);
      }
    }
    
    Logger.log(`Total posts fetched: ${allPosts.length}`);
    return { success: true, posts: allPosts, count: allPosts.length };
    
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Fetch Page-level Insights
 */
function fetchPageInsights(pageId, pageAccessToken, dateStart, dateEnd) {
  try {
    const chunks = chunkDateRange(dateStart, dateEnd, 85); // 85 day chunks to be safe (FB limit is 90)
    let allData = [];

    Logger.log(`Total chunks to fetch: ${chunks.length}`);

    for (let i = 0; i < chunks.length; i++) {
      const chunk = chunks[i];
      const sinceDate = chunk.start;
      const untilDate = chunk.end;
      
      // Facebook API treating "until" as exclusive, so we increment by 1 day to include the target end date
      const apiUntilDateObj = new Date(untilDate);
      apiUntilDateObj.setDate(apiUntilDateObj.getDate() + 1);
      const apiUntilDate = formatDate(apiUntilDateObj);
      
      Logger.log(`Processing chunk ${i+1}/${chunks.length}: ${sinceDate} to ${untilDate}`);

      // 1. Fetch Lifetime Metrics (actually snapshotted daily)
      const lifetimeMetrics = []; // Disabled 'page_fans' as it's deprecated
      const urlLifetime = `${FB_BASE_URL}/${pageId}/insights?` +
                          `metric=${lifetimeMetrics.join(',')}&period=lifetime&` +
                          `since=${sinceDate}&until=${apiUntilDate}&` +
                          `access_token=${pageAccessToken}`;

      if (lifetimeMetrics.length > 0) {
        try {
          const respLifetime = UrlFetchApp.fetch(urlLifetime, { muteHttpExceptions: true });
          const dataLifetime = JSON.parse(respLifetime.getContentText());
          if (!dataLifetime.error && dataLifetime.data) {
              allData.push(...dataLifetime.data);
          }
        } catch (e) {
           Logger.log(`Error fetching lifetime metrics in chunk ${i+1}: ${e.message}`);
        }
      }

      // 2. Daily Metrics
      const dayMetrics = [
        'page_media_view', 'page_video_views', 'page_video_views_unique', 'page_post_engagements', 'page_daily_follows', 
        'page_follows', 'page_follows_city', 'page_follows_country', 'page_views_total',
        'page_daily_follows_unique', 'page_impressions_unique', 'page_impressions_paid_unique',
        'page_posts_impressions', 'page_posts_impressions_unique', 'page_posts_impressions_paid', 
        'page_posts_impressions_paid_unique', 'page_posts_impressions_organic_unique',
        'page_actions_post_reactions_like_total', 'page_actions_post_reactions_love_total',
        'page_actions_post_reactions_wow_total', 'page_actions_post_reactions_haha_total',
        'page_actions_post_reactions_sorry_total', 'page_actions_post_reactions_anger_total',
        'page_actions_post_reactions_total', 'page_video_views_paid', 'page_video_views_organic',
        'page_video_views_by_paid_non_paid'
      ];
      
      for (const metric of dayMetrics) {
        const urlMetric = `${FB_BASE_URL}/${pageId}/insights?` +
                          `metric=${metric}&period=day&` +
                          `since=${sinceDate}&until=${apiUntilDate}&` +
                          `access_token=${pageAccessToken}`;
        
        try {
          const respMetric = UrlFetchApp.fetch(urlMetric, { muteHttpExceptions: true });
          const dataMetric = JSON.parse(respMetric.getContentText());
          
          if (!dataMetric.error && dataMetric.data) {
             allData.push(...dataMetric.data);
          } else {
             Logger.log(`Warning: Failed to fetch metric '${metric}' in chunk ${i+1}: ${dataMetric.error ? dataMetric.error.message : 'Unknown error'}`);
          }
        } catch (err) {
          Logger.log(`Error fetching metric '${metric}' in chunk ${i+1}: ${err.message}`);
        }
        Utilities.sleep(100); // Tiny throttle between metrics
      }
      
      if (i < chunks.length - 1) {
        Utilities.sleep(RATE_LIMIT_DELAY_MS);
      }
    }

    const mergedData = [];
    const metricMap = {};

    allData.forEach(item => {
      const key = `${item.name}_${item.period}`;
      if (!metricMap[key]) {
        metricMap[key] = {
          name: item.name,
          period: item.period,
          values: [],
          title: item.title,
          description: item.description
        };
        mergedData.push(metricMap[key]);
      }
      if (item.values) {
        metricMap[key].values.push(...item.values);
      }
    });

    return { success: true, data: mergedData };
    
  } catch (e) {
    return { success: false, error: e.message };
  }
}


/**
 * Fetch Post Insights (clicks only)
 */
function fetchPostInsights(postId, pageAccessToken) {
  try {
    const url = `${FB_BASE_URL}/${postId}/insights?` +
                `metric=post_clicks,post_media_view,post_impressions_unique,post_impressions_paid_unique,post_impressions_organic_unique,post_video_views_unique,post_video_views_organic_unique,post_video_views_paid_unique&period=lifetime&` +
                `access_token=${pageAccessToken}`;
    
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const data = JSON.parse(response.getContentText());
    
    if (data.error) {
      Logger.log(`Post ${postId}: ${data.error.message}`);
      return { success: false, error: data.error.message, postId: postId };
    }
    
    const insights = {
      clicks: 0,
      media_view: 0,
      post_impressions_unique: 0,
      post_impressions_paid_unique: 0,
      post_impressions_organic_unique: 0,
      post_video_views_unique: 0,
      post_video_views_organic_unique: 0,
      post_video_views_paid_unique: 0
    };

    if (data.data) {
      data.data.forEach(item => {
        const val = (item.values && item.values[0]) ? item.values[0].value : 0;
        if (item.name === 'post_clicks') insights.clicks = val;
        if (item.name === 'post_media_view') insights.media_view = val;
        if (item.name === 'post_impressions_unique') insights.post_impressions_unique = val;
        if (item.name === 'post_impressions_paid_unique') insights.post_impressions_paid_unique = val;
        if (item.name === 'post_impressions_organic_unique') insights.post_impressions_organic_unique = val;
        if (item.name === 'post_video_views_unique') insights.post_video_views_unique = val;
        if (item.name === 'post_video_views_organic_unique') insights.post_video_views_organic_unique = val;
        if (item.name === 'post_video_views_paid_unique') insights.post_video_views_paid_unique = val;
      });
    }
    
    return { success: true, ...insights };
    
  } catch (e) {
    return { success: false, error: e.message, postId: postId };
  }
}

/**
 * Fetch Post Summary (comments, reactions, shares counts)
 */
function fetchPostSummary(postId, pageAccessToken) {
  try {
    const url = `${FB_BASE_URL}/${postId}?` +
                `fields=comments.summary(true),reactions.summary(true),shares&` +
                `access_token=${pageAccessToken}`;
    
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const data = JSON.parse(response.getContentText());
    
    if (data.error) {
      Logger.log(`Post ${postId} summary error: ${data.error.message}`);
      return { success: false, error: data.error.message, postId: postId };
    }
    
    const summary = {
      comments: data.comments && data.comments.summary ? data.comments.summary.total_count : 0,
      likes: data.reactions && data.reactions.summary ? data.reactions.summary.total_count : 0,
      shares: data.shares ? data.shares.count : 0
    };
    
    return { success: true, ...summary };
    
  } catch (e) {
    return { success: false, error: e.message, postId: postId };
  }
}

/**
 * Fetch Post Reactions Breakdown by Type
 */
function fetchPostReactionsBreakdown(postId, pageAccessToken) {
  try {
    const reactionTypes = ['LIKE', 'LOVE', 'WOW', 'HAHA', 'SAD', 'ANGRY', 'THANKFUL', 'PRIDE', 'CARE', 'FIRE', 'HUNDRED'];
    const breakdown = {
      total_count: 0,
      LIKE: 0, LOVE: 0, WOW: 0, HAHA: 0, SAD: 0, ANGRY: 0,
      THANKFUL: 0, PRIDE: 0, CARE: 0, FIRE: 0, HUNDRED: 0
    };
    
    const totalUrl = `${FB_BASE_URL}/${postId}/reactions?summary=total_count&limit=0&access_token=${pageAccessToken}`;
    const totalResponse = UrlFetchApp.fetch(totalUrl, { muteHttpExceptions: true });
    const totalData = JSON.parse(totalResponse.getContentText());
    
    if (totalData.error) {
      Logger.log(`Post ${postId} reactions total error: ${totalData.error.message}`);
      return { success: false, error: totalData.error.message };
    }
    
    breakdown.total_count = totalData.summary && totalData.summary.total_count ? totalData.summary.total_count : 0;
    
    if (breakdown.total_count === 0) {
      return { success: true, ...breakdown };
    }
    
    for (const type of reactionTypes) {
      try {
        const typeUrl = `${FB_BASE_URL}/${postId}/reactions?type=${type}&summary=total_count&limit=0&access_token=${pageAccessToken}`;
        const typeResponse = UrlFetchApp.fetch(typeUrl, { muteHttpExceptions: true });
        const typeData = JSON.parse(typeResponse.getContentText());
        
        if (!typeData.error && typeData.summary && typeData.summary.total_count) {
          breakdown[type] = typeData.summary.total_count;
        }
        
        Utilities.sleep(100);
      } catch (typeError) {
        Logger.log(`Error fetching ${type} reactions for post ${postId}: ${typeError.message}`);
      }
    }
    
    return { success: true, ...breakdown };
    
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ============================================
// DATA PROCESSING FUNCTIONS
// ============================================

/**
 * Process Page Insights data into row format
 */
function processPageInsightsData(rawData, dateStart, dateEnd) {
  const rows = [];
  const dateMap = new Map();
  
  const start = new Date(dateStart);
  const end = new Date(dateEnd);
  for (let d = new Date(start); d <= end; d.setDate(d.getDate() + 1)) {
    const dateKey = formatDate(new Date(d));
    dateMap.set(dateKey, {
      date: dateKey,
      page_follows: 0,
      page_impressions: 0,
      page_media_view: 0,
      page_video_views: 0,
      post_engagements: 0,
      daily_follows: 0,
      page_follows_city: '',
      page_follows_country: '',
      page_views_total: 0,
      page_daily_follows_unique: 0,
      page_impressions_unique: 0,
      page_impressions_paid_unique: 0,
      page_video_views_unique: 0,
      page_posts_impressions: 0,
      page_posts_impressions_unique: 0,
      page_posts_impressions_paid: 0,
      page_posts_impressions_paid_unique: 0,
      page_posts_impressions_organic_unique: 0,
      page_actions_post_reactions_like_total: 0,
      page_actions_post_reactions_love_total: 0,
      page_actions_post_reactions_wow_total: 0,
      page_actions_post_reactions_haha_total: 0,
      page_actions_post_reactions_sorry_total: 0,
      page_actions_post_reactions_anger_total: 0,
      page_actions_post_reactions_total: 0,
      page_video_views_paid: 0,
      page_video_views_organic: 0,
      page_video_views_by_paid_non_paid: 0
    });
  }
  
  const metricMapping = {
    'page_follows': 'page_follows',
    'page_impressions': 'page_impressions',
    'page_media_view': 'page_media_view',
    'page_video_views': 'page_video_views',
    'page_post_engagements': 'post_engagements',
    'page_daily_follows': 'daily_follows',
    'page_follows_city': 'page_follows_city',
    'page_follows_country': 'page_follows_country',
    'page_views_total': 'page_views_total',
    'page_daily_follows_unique': 'page_daily_follows_unique',
    'page_impressions_unique': 'page_impressions_unique',
    'page_impressions_paid_unique': 'page_impressions_paid_unique',
    'page_video_views_unique': 'page_video_views_unique',
    'page_posts_impressions': 'page_posts_impressions',
    'page_posts_impressions_unique': 'page_posts_impressions_unique',
    'page_posts_impressions_paid': 'page_posts_impressions_paid',
    'page_posts_impressions_paid_unique': 'page_posts_impressions_paid_unique',
    'page_posts_impressions_organic_unique': 'page_posts_impressions_organic_unique',
    'page_actions_post_reactions_like_total': 'page_actions_post_reactions_like_total',
    'page_actions_post_reactions_love_total': 'page_actions_post_reactions_love_total',
    'page_actions_post_reactions_wow_total': 'page_actions_post_reactions_wow_total',
    'page_actions_post_reactions_haha_total': 'page_actions_post_reactions_haha_total',
    'page_actions_post_reactions_sorry_total': 'page_actions_post_reactions_sorry_total',
    'page_actions_post_reactions_anger_total': 'page_actions_post_reactions_anger_total',
    'page_actions_post_reactions_total': 'page_actions_post_reactions_total',
    'page_video_views_paid': 'page_video_views_paid',
    'page_video_views_organic': 'page_video_views_organic',
    'page_video_views_by_paid_non_paid': 'page_video_views_by_paid_non_paid'
  };
  
  rawData.forEach(metricData => {
    const metricName = metricData.name;
    const columnName = metricMapping[metricName];
    
    if (metricData.values) {
      metricData.values.forEach(valueEntry => {
        const endDateTime = new Date(valueEntry.end_time);
        endDateTime.setDate(endDateTime.getDate() - 1);
        const date = formatDate(endDateTime);
        if (dateMap.has(date)) {
          let val = valueEntry.value || 0;
          
          if (metricName === 'page_actions_post_reactions_total' && typeof val === 'object' && val !== null) {
            const row = dateMap.get(date);
            row.page_actions_post_reactions_like_total = val.like || 0;
            row.page_actions_post_reactions_love_total = val.love || 0;
            row.page_actions_post_reactions_wow_total = val.wow || 0;
            row.page_actions_post_reactions_haha_total = val.haha || 0;
            row.page_actions_post_reactions_sorry_total = val.sorry || 0;
            row.page_actions_post_reactions_anger_total = val.anger || 0;
          }

          if (typeof val === 'object' && val !== null) {
             val = JSON.stringify(val);
          }
          
          dateMap.get(date)[columnName] = val;
        }
      });
    }
  });
  
  return Array.from(dateMap.values());
}

/**
 * Process Posts data with insights and summary
 */
function processPostsData(posts, insightsMap, summaryMap, reactionsMap = new Map()) {
  return posts.map(post => {
    const postId = post.id;
    const insights = insightsMap.get(postId) || { clicks: 0, media_view: 0 };
    const summary = summaryMap.get(postId) || { comments: 0, likes: 0, shares: 0 };
    const reactions = reactionsMap.get(postId) || {
      reactions_total_count: 0,
      reaction_LIKE: 0, reaction_LOVE: 0, reaction_WOW: 0, reaction_HAHA: 0,
      reaction_SAD: 0, reaction_ANGRY: 0, reaction_THANKFUL: 0, reaction_PRIDE: 0,
      reaction_CARE: 0, reaction_FIRE: 0, reaction_HUNDRED: 0
    };
    
    let postType = post.status_type || 'text/link';
    if (post.attachments && post.attachments.data && post.attachments.data.length > 0) {
      const att = post.attachments.data[0];
      if (att.type === 'album' || (att.subattachments && att.subattachments.data)) {
        postType = 'album';
      } else if (att.media_type === 'video') {
        postType = 'video';
      } else if (att.type === 'photo') {
        postType = 'photo';
      }
    }
    
    return {
      post_id: postId,
      created_time: formatDateTime(new Date(post.created_time)),
      type: postType,
      message: (post.message || '').substring(0, 200),
      full_picture: post.full_picture || '',
      clicks: insights.clicks,
      media_view: insights.media_view,
      post_impressions_unique: insights.post_impressions_unique || 0,
      post_impressions_paid_unique: insights.post_impressions_paid_unique || 0,
      post_impressions_organic_unique: insights.post_impressions_organic_unique || 0,
      post_video_views_unique: insights.post_video_views_unique || 0,
      post_video_views_organic_unique: insights.post_video_views_organic_unique || 0,
      post_video_views_paid_unique: insights.post_video_views_paid_unique || 0,
      comments: summary.comments,
      likes: summary.likes,
      shares: summary.shares,
      permalink: post.permalink_url || '',
      reactions_total_count: reactions.reactions_total_count,
      reaction_LIKE: reactions.reaction_LIKE,
      reaction_LOVE: reactions.reaction_LOVE,
      reaction_WOW: reactions.reaction_WOW,
      reaction_HAHA: reactions.reaction_HAHA,
      reaction_SAD: reactions.reaction_SAD,
      reaction_ANGRY: reactions.reaction_ANGRY,
      reaction_THANKFUL: reactions.reaction_THANKFUL,
      reaction_PRIDE: reactions.reaction_PRIDE,
      reaction_CARE: reactions.reaction_CARE,
      reaction_FIRE: reactions.reaction_FIRE,
      reaction_HUNDRED: reactions.reaction_HUNDRED
    };
  });
}

// ============================================
// SHEET WRITING FUNCTIONS
// ============================================

/**
 * Write Page Metrics to Sheet
 */
function writePageMetricsToSheet(data, sheetName, isIncremental = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else if (!isIncremental) {
    sheet.clear();
  }
  
  const headers = [
    'Date', 'page_follows', 'page_daily_follows', 'page_views_total', 'page_media_view', 
    'page_video_views', 'page_video_views_unique', 'page_post_engagements', 'page_follows_city', 'page_follows_country',
    'page_daily_follows_unique', 'page_impressions_unique', 'page_impressions_paid_unique', 'page_posts_impressions', 
    'page_posts_impressions_unique', 'page_posts_impressions_paid', 
    'page_posts_impressions_paid_unique', 'page_posts_impressions_organic_unique',
    'page_actions_post_reactions_like_total', 'page_actions_post_reactions_love_total',
    'page_actions_post_reactions_wow_total', 'page_actions_post_reactions_haha_total',
    'page_actions_post_reactions_sorry_total', 'page_actions_post_reactions_anger_total',
    'page_actions_post_reactions_total', 'page_actions_post_reactions_total_sum', 
    'page_video_views_paid', 'page_video_views_organic',
    'page_video_views_by_paid_non_paid'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#4285f4').setFontColor('#ffffff');
  
  if (data.length === 0) {
    return { success: true, rowsWritten: 0 };
  }
  
  const newRows = data.map(row => [
    row.date,
    row.page_follows,
    row.daily_follows,
    row.page_views_total,
    row.page_media_view,
    row.page_video_views,
    row.page_video_views_unique,
    row.post_engagements,
    row.page_follows_city,
    row.page_follows_country,
    row.page_daily_follows_unique,
    row.page_impressions_unique,
    row.page_impressions_paid_unique,
    row.page_posts_impressions,
    row.page_posts_impressions_unique,
    row.page_posts_impressions_paid,
    row.page_posts_impressions_paid_unique,
    row.page_posts_impressions_organic_unique,
    row.page_actions_post_reactions_like_total,
    row.page_actions_post_reactions_love_total,
    row.page_actions_post_reactions_wow_total,
    row.page_actions_post_reactions_haha_total,
    row.page_actions_post_reactions_sorry_total,
    row.page_actions_post_reactions_anger_total,
    row.page_actions_post_reactions_total,
    (() => {
      try {
        const obj = JSON.parse(row.page_actions_post_reactions_total || '{}');
        return Object.values(obj).reduce((acc, v) => acc + (Number(v) || 0), 0);
      } catch (e) { return 0; }
    })(),
    row.page_video_views_paid,
    row.page_video_views_organic,
    row.page_video_views_by_paid_non_paid
  ]);

  let finalRows = newRows;
  
  if (isIncremental && sheet.getLastRow() > 1) {
    const existingData = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
    const newDates = new Set(newRows.map(r => r[0]));
    
    const preservedRows = existingData.filter(row => !newDates.has(formatDate(new Date(row[0]))));
    
    finalRows = preservedRows.concat(newRows);
    finalRows.sort((a, b) => new Date(a[0]) - new Date(b[0]));
    
    sheet.clear();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#4285f4').setFontColor('#ffffff');
  }
  
  if (finalRows.length > 0) {
    sheet.getRange(2, 1, finalRows.length, headers.length).setValues(finalRows);
  }
  
  sheet.setFrozenRows(1);
  
  Logger.log(`Wrote ${finalRows.length} rows to ${sheetName} (Incremental: ${isIncremental})`);
  return { success: true, rowsWritten: finalRows.length };
}

/**
 * Write Posts Performance to Sheet
 */
function writePostsToSheet(data, sheetName, isIncremental = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else if (!isIncremental) {
    sheet.clear();
  }
  
  const headers = [
    'post_id', 'created_time', 'type', 'message', 'full_picture', 'clicks', 'media_view',
    'post_impressions_unique', 'post_impressions_paid_unique', 'post_impressions_organic_unique',
    'post_video_views_unique', 'post_video_views_organic_unique', 'post_video_views_paid_unique',
    'comments', 'likes', 'shares', 'permalink',
    'reactions_total_count', 'reaction_LIKE', 'reaction_LOVE', 'reaction_WOW', 'reaction_HAHA',
    'reaction_SAD', 'reaction_ANGRY', 'reaction_THANKFUL', 'reaction_PRIDE', 'reaction_CARE',
    'reaction_FIRE', 'reaction_HUNDRED'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#34a853').setFontColor('#ffffff');
  
  if (data.length === 0) {
    return { success: true, rowsWritten: 0 };
  }
  
  data.sort((a, b) => new Date(a.created_time) - new Date(b.created_time));
  
  const newRows = data.map(row => [
    row.post_id, row.created_time, row.type, row.message, row.full_picture,
    row.clicks, row.media_view,
    row.post_impressions_unique, row.post_impressions_paid_unique, row.post_impressions_organic_unique,
    row.post_video_views_unique, row.post_video_views_organic_unique, row.post_video_views_paid_unique,
    row.comments, row.likes, row.shares, row.permalink,
    row.reactions_total_count, row.reaction_LIKE, row.reaction_LOVE, row.reaction_WOW,
    row.reaction_HAHA, row.reaction_SAD, row.reaction_ANGRY, row.reaction_THANKFUL,
    row.reaction_PRIDE, row.reaction_CARE, row.reaction_FIRE, row.reaction_HUNDRED
  ]);

  let finalRows = newRows;
  
  if (isIncremental && sheet.getLastRow() > 1) {
    const existingData = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
    const newPostIds = new Set(newRows.map(r => r[0]));
    
    const preservedRows = existingData.filter(row => !newPostIds.has(row[0]));
    
    finalRows = preservedRows.concat(newRows);
    finalRows.sort((a, b) => new Date(a[1]) - new Date(b[1]));
    
    sheet.clear();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#34a853').setFontColor('#ffffff');
  }
  
  if (finalRows.length > 0) {
    sheet.getRange(2, 1, finalRows.length, headers.length).setValues(finalRows);
  }
  
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(4, 300);
  sheet.setColumnWidth(5, 150);
  
  Logger.log(`Wrote ${finalRows.length} rows to ${sheetName} (Incremental: ${isIncremental})`);
  return { success: true, rowsWritten: finalRows.length };
}

/**
 * Write Execution Log with Auto-Cleanup and Formatting
 */
function writeExecutionLog(logData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Execution_Logs');
  
  if (!sheet) {
    sheet = ss.insertSheet('Execution_Logs');
    const headers = [
      'timestamp', 'status', 'page_name', 'action_type',
      'module', 'sheet_name',
      'date_range_start', 'date_range_end', 'days_fetched',
      'posts_found', 'posts_with_insights', 'posts_failed',
      'execution_time_seconds', 'errors_count', 'error_details', 'execution_id'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#333333').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.hideColumns(16);
  }
  
  let actionType = 'Mixed';
  if (logData.page_metrics_rows > 0 && logData.posts_found === 0) actionType = 'Page & Audience';
  else if (logData.page_metrics_rows === 0 && logData.posts_found > 0) actionType = 'Post Insights';
  
  const row = [
    logData.timestamp,
    logData.status,
    logData.page_name,
    actionType,
    logData.module || '',
    logData.sheet_name || '',
    logData.date_range_start,
    logData.date_range_end,
    logData.days_fetched,
    logData.posts_found,
    logData.posts_with_insights,
    logData.posts_failed,
    logData.execution_time_seconds,
    logData.errors_count,
    logData.error_details,
    logData.execution_id
  ];
  
  sheet.appendRow(row);
  const newRowIdx = sheet.getLastRow();
  const statusCell = sheet.getRange(newRowIdx, 2);
  
  if (logData.status === 'Success') {
    statusCell.setBackground('#d4edda').setFontColor('#155724').setFontWeight('bold');
  } else if (logData.status === 'Partial') {
    statusCell.setBackground('#fff3cd').setFontColor('#856404').setFontWeight('bold');
  } else {
    statusCell.setBackground('#f8d7da').setFontColor('#721c24').setFontWeight('bold');
  }
  
  const maxLogs = 1000;
  const numRows = sheet.getLastRow() - 1;
  if (numRows > maxLogs) {
    sheet.deleteRows(2, numRows - maxLogs);
  }
  
  return { success: true };
}

// ============================================
// MAIN ORCHESTRATION FUNCTION
// ============================================

/**
 * Main function to import Page + Post Insights
 *
 * v2.1 FIX (Bug 1): Replaced silent User Token fallback with resolvePageAccessToken(),
 * which validates the token type via /debug_token and throws a descriptive error
 * if a User Token would be used in place of a Page Token.
 */
function importPageAndPostInsights(config) {
  const startTime = new Date();
  const executionId = createExecutionId();
  let errorsList = [];
  let apiCallCount = 0;
  let runModules = [];
  let runSheets = [];
  
  try {
    Logger.log('===== Starting Page + Post Insights Import =====');
    Logger.log(`Execution ID: ${executionId}`);
    Logger.log(`Page ID: ${config.pageId}`);
    Logger.log(`Date Range: ${config.dateStart} to ${config.dateEnd}`);
    
    // ----------------------------------------------------------------
    // [FIX v2.1] Step 1: Resolve a valid Page Access Token.
    //
    // OLD BEHAVIOUR (buggy):
    //   getPageAccessTokenForPage() returned null
    //   → silently fell back to config.pageAccessToken (User Token)
    //   → all Page Insights calls failed with "pages_read_engagement" error
    //   → 26/26 metrics returned 0, data written to sheet was entirely empty
    //
    // NEW BEHAVIOUR:
    //   resolvePageAccessToken() tries /me/accounts first.
    //   If that fails, it inspects the candidate token via /debug_token:
    //     - PAGE token  → safe to use, proceeds normally
    //     - USER token  → throws descriptive error with instructions
    //     - expired     → throws descriptive error with instructions
    //   This prevents silent data corruption and surfaces the real problem
    //   in Execution_Logs so it can be acted on immediately.
    // ----------------------------------------------------------------
    const resolved = resolvePageAccessToken(config.pageId, config.pageAccessToken);
    const activeToken = resolved.token;
    Logger.log(`[TokenResolve] Using token from source: "${resolved.source}"`);
    config.pageAccessToken = activeToken;
    // ----------------------------------------------------------------
    
    if (!config.importPageInsights && !config.importPostInsights && !config.importAudienceCity && !config.importAudienceCountry) {
      throw new Error("Please select at least one import option.");
    }

    let posts = [];
    let postsWithInsights = 0;
    let postsFailed = 0;
    let pageMetricsRows = 0;

    // --- SECTION: Page Insights ---
    let pageInsightsRawData = null;
    if (config.importPageInsights || config.importAudienceCity || config.importAudienceCountry) {
      Logger.log('Step: Fetching Page Insights');
      const pageInsightsResult = fetchPageInsights(config.pageId, activeToken, config.dateStart, config.dateEnd);
      apiCallCount++;
      
      if (!pageInsightsResult.success) {
        throw new Error(`Failed to fetch page insights: ${pageInsightsResult.error}`);
      }
      
      pageInsightsRawData = pageInsightsResult.data;

      if (config.importPageInsights) {
        const pageMetricsData = processPageInsightsData(pageInsightsRawData, config.dateStart, config.dateEnd);
        const pageSheetResult = writePageMetricsToSheet(pageMetricsData, config.pageMetricsSheet || 'Page_Daily_Metrics', config.isIncremental);
        pageMetricsRows = pageSheetResult.rowsWritten;
        
        createPageImpressionsAnalytics();
      }

      // --- SECTION: Demographic Insights ---
      if (config.importAudienceCity || config.importAudienceCountry) {
        if (isTimeRunningOut(startTime)) {
          Logger.log('⏸ Time running out. Pausing before Demographics. Will retry next sync cycle.');
          throw new Error("Execution time limit approaching before Demographic Insights.");
        }
        Logger.log('Step: Processing Demographic Insights');
        processDemographics(
          pageInsightsRawData, 
          config.audienceCitySheet || 'Audience_City_Stats',
          config.audienceCountrySheet || 'Audience_Country_Stats',
          config.importAudienceCity,
          config.importAudienceCountry,
          config.isIncremental
        );
      }
    }

    // --- SECTION: Post Insights ---
    if (config.importPostInsights) {
      if (isTimeRunningOut(startTime)) {
        Logger.log('⏸ Time running out. Pausing before Post Insights. Will retry next sync cycle.');
        throw new Error("Execution time limit approaching before Post Insights.");
      }
      Logger.log('Step: Fetching Page Posts');
      const postsResult = fetchPagePosts(config.pageId, activeToken, config.dateStart, config.dateEnd);
      apiCallCount++;
      
      if (!postsResult.success) {
        throw new Error(`Failed to fetch posts: ${postsResult.error}`);
      }
      
      posts = postsResult.posts;
      Logger.log(`Found ${posts.length} posts`);

      const fetchResult = initAndProcessPostInsights(posts, config, executionId, startTime);
      
      if (fetchResult.paused) {
        Logger.log(`⏸ Post fetch paused at index ${fetchResult.currentIndex}/${posts.length}. Resume trigger created.`);
        return {
          success: true,
          paused: true,
          message: `⏳ Processing paused at post ${fetchResult.currentIndex}/${posts.length}. Auto-resuming in ~45 sec...`,
          stats: { postsFound: posts.length }
        };
      }
      
      postsWithInsights = fetchResult.postsWithInsights || 0;
      postsFailed += fetchResult.postsFailed || 0;
      apiCallCount += fetchResult.apiCallCount || 0;
      errorsList = errorsList.concat(fetchResult.errorsList || []);
    }
    
    if (config.importPageInsights) { runModules.push('page_insights'); runSheets.push(config.pageMetricsSheet || 'Page_Daily_Metrics'); }
    if (config.importAudienceCity) { runModules.push('audience_city'); runSheets.push(config.audienceCitySheet || 'Audience_City_Stats'); }
    if (config.importAudienceCountry) { runModules.push('audience_country'); runSheets.push(config.audienceCountrySheet || 'Audience_Country_Stats'); }
    if (config.importPostInsights) { runModules.push('post_performance'); runSheets.push(config.postsSheet || 'Posts_Performance'); }

    const endTime = new Date();
    const executionTimeSeconds = (endTime - startTime) / 1000;
    const avgTimePerPost = posts.length > 0 ? (executionTimeSeconds / posts.length).toFixed(2) : 0;
    const daysFetched = Math.ceil((new Date(config.dateEnd) - new Date(config.dateStart)) / (1000 * 60 * 60 * 24)) + 1;
    
    const logData = {
      execution_id: executionId,
      timestamp: formatDateTime(startTime),
      status: (postsFailed > 0 || errorsList.length > 0) ? 'Partial' : 'Success',
      page_id: config.pageId,
      page_name: config.pageName || '',
      module: runModules.join(', '),
      sheet_name: runSheets.join(', '),
      date_range_start: config.dateStart,
      date_range_end: config.dateEnd,
      days_fetched: daysFetched,
      page_metrics_rows: pageMetricsRows,
      posts_found: posts.length,
      posts_with_insights: postsWithInsights,
      posts_failed: postsFailed,
      total_api_calls: apiCallCount,
      execution_time_seconds: executionTimeSeconds.toFixed(1),
      avg_time_per_post: avgTimePerPost,
      errors_count: errorsList.length,
      error_details: errorsList.join('; ').substring(0, 500),
      user_email: Session.getActiveUser().getEmail()
    };
    
    writeExecutionLog(logData);
    
    let resultMessage = "Import completed successfully.";
    if (config.importPageInsights && config.importPostInsights) {
        resultMessage = `✅ Success! Exported ${pageMetricsRows} day-metrics and ${posts.length} posts.`;
    } else if (config.importPageInsights) {
        resultMessage = `✅ Success! Exported ${pageMetricsRows} day-metrics. (Posts skipped)`;
    } else if (config.importPostInsights) {
        resultMessage = `✅ Success! Exported ${posts.length} posts. (Page metrics skipped)`;
    }

    const nowStr = formatDateTime(new Date());
    const updates = {};
    if (config.isAutoSync) updates.last_auto_sync = nowStr;
    else updates.last_manual_fetch = nowStr;

    if (config.importPageInsights && config.pageMetricsSheet) {
      upsertConfigRow(config.pageId, 'page_insights', config.pageMetricsSheet, updates);
    }
    if (config.importAudienceCity && config.audienceCitySheet) {
      upsertConfigRow(config.pageId, 'audience_city', config.audienceCitySheet, updates);
    }
    if (config.importAudienceCountry && config.audienceCountrySheet) {
      upsertConfigRow(config.pageId, 'audience_country', config.audienceCountrySheet, updates);
    }
    if (config.importPostInsights && config.postsSheet) {
      upsertConfigRow(config.pageId, 'post_performance', config.postsSheet, updates);
    }

    return {
      success: true,
      message: resultMessage,
      stats: {
        postsFound: posts.length,
        postsWithInsights: postsWithInsights,
        apiCalls: apiCallCount,
        executionTime: executionTimeSeconds.toFixed(1)
      }
    };
    
  } catch (e) {
    Logger.log('ERROR: ' + e.message);
    Logger.log(e.stack);
    
    const endTime = new Date();
    const executionTimeSeconds = (endTime - startTime) / 1000;
    
    const logData = {
      execution_id: executionId,
      timestamp: formatDateTime(startTime),
      status: 'Failed',
      page_id: config.pageId || '',
      page_name: config.pageName || '',
      module: runModules.join(', '),
      sheet_name: runSheets.join(', '),
      date_range_start: config.dateStart || '',
      date_range_end: config.dateEnd || '',
      days_fetched: 0,
      page_metrics_rows: 0,
      posts_found: 0,
      posts_with_insights: 0,
      posts_failed: 0,
      total_api_calls: apiCallCount,
      execution_time_seconds: executionTimeSeconds.toFixed(1),
      avg_time_per_post: 0,
      errors_count: 1,
      error_details: e.message,
      user_email: Session.getActiveUser().getEmail()
    };
    
    try {
      writeExecutionLog(logData);
    } catch (logError) {
      Logger.log('Failed to write error log: ' + logError.message);
    }
    
    return {
      success: false,
      error: e.message,
      stack: e.stack
    };
  }
}

// ============================================
// UTILITY FUNCTIONS
// ============================================

/**
 * Check if the execution time is running out (approaching 5m 18s out of 6m).
 */
function isTimeRunningOut(startTime) {
  const elapsed = new Date() - startTime;
  return elapsed > MAX_EXEC_MS;
}

/**
 * Create unique execution ID
 */
function createExecutionId() {
  const now = new Date();
  const timestamp = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd_HH-mm-ss');
  const random = Math.random().toString(36).substring(2, 8);
  return `${timestamp}_${random}`;
}

/**
 * Format date as YYYY-MM-DD
 */
function formatDate(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/**
 * Format date for API (YYYY-MM-DD)
 */
function formatDateForAPI(dateString) {
  return dateString;
}

/**
 * Format datetime as YYYY-MM-DD HH:mm:ss
 */
function formatDateTime(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
}

/**
 * Splits a large date range into smaller segments
 */
function chunkDateRange(startDateStr, endDateStr, maxDays = 85) {
  const chunks = [];
  let currentStart = new Date(startDateStr);
  const finalEnd = new Date(endDateStr);
  
  if (isNaN(currentStart.getTime()) || isNaN(finalEnd.getTime())) {
    return [{ start: startDateStr, end: endDateStr }];
  }

  while (currentStart <= finalEnd) {
    let currentEnd = new Date(currentStart);
    currentEnd.setDate(currentEnd.getDate() + maxDays);
    
    if (currentEnd > finalEnd) {
      currentEnd = finalEnd;
    }
    
    chunks.push({
      start: formatDate(currentStart),
      end: formatDate(currentEnd)
    });
    
    currentStart = new Date(currentEnd);
    currentStart.setDate(currentStart.getDate() + 1);
  }
  
  return chunks;
}

/**
 * Orchestrates demographic processing and writing
 */
function processDemographics(rawData, citySheetName, countrySheetName, importCity, importCountry, isIncremental = false) {
  if (importCity) {
    const cityData = flattenGeographyData(rawData, 'page_follows_city');
    writeGeographyToSheet(cityData, citySheetName, 'City', isIncremental);
  }
  
  if (importCountry) {
    const countryData = flattenGeographyData(rawData, 'page_follows_country');
    writeGeographyToSheet(countryData, countrySheetName, 'Country', isIncremental);
  }
}

/**
 * Transforms JSON demographic data into normalized rows
 */
function flattenGeographyData(rawData, metricName) {
  const flattenedRows = [];
  
  const metricEntry = rawData.find(m => m.name === metricName);
  if (!metricEntry || !metricEntry.values) return [];
  
  metricEntry.values.forEach(entry => {
    const endDateTime = new Date(entry.end_time);
    endDateTime.setDate(endDateTime.getDate() - 1);
    const date = formatDate(endDateTime);
    const locationData = entry.value;
    
    if (typeof locationData === 'object' && locationData !== null) {
      for (const [location, count] of Object.entries(locationData)) {
        const type = metricName === 'page_follows_city' ? 'City' : 'Country';
        const normalizedLocation = normalizeGeographyName(location, type);
        flattenedRows.push([date, normalizedLocation, count]);
      }
    }
  });
  
  return flattenedRows.sort((a, b) => {
    const dateCompare = new Date(a[0]) - new Date(b[0]);
    if (dateCompare !== 0) return dateCompare;
    return b[2] - a[2];
  });
}

/**
 * Normalizes City and Country names for better visualization
 */
function normalizeGeographyName(name, type) {
  if (!name) return 'Unknown';
  
  if (type === 'Country') {
    const countryMap = {
      'VN': 'Vietnam', 'FR': 'France', 'US': 'United States', 'TH': 'Thailand',
      'SG': 'Singapore', 'MY': 'Malaysia', 'ID': 'Indonesia', 'PH': 'Philippines',
      'JP': 'Japan', 'KR': 'South Korea', 'CN': 'China', 'AU': 'Australia',
      'GB': 'United Kingdom', 'DE': 'Germany', 'IT': 'Italy', 'ES': 'Spain',
      'CA': 'Canada', 'BR': 'Brazil', 'RU': 'Russia', 'IN': 'India'
    };
    return countryMap[name] || name;
  }
  
  if (type === 'City') {
    let cleanName = name.split(',')[0].trim();
    
    const cityTranslations = {
      'Ho Chi Minh City': 'Hồ Chí Minh', 'Ho Chi Minh': 'Hồ Chí Minh',
      'Hanoi': 'Hà Nội', 'Da Nang': 'Đà Nẵng', 'Can Tho': 'Cần Thơ',
      'Hai Phong': 'Hải Phòng', 'Bac Giang': 'Bắc Giang', 'Bac Kan': 'Bắc Kạn',
      'Bac Ninh': 'Bắc Ninh', 'Cao Bang': 'Cao Bằng', 'Dien Bien': 'Điện Biên',
      'Ha Giang': 'Hà Giang', 'Ha Nam': 'Hà Nam', 'Ha Tay': 'Hà Tây',
      'Ha Tinh': 'Hà Tĩnh', 'Hai Duong': 'Hải Dương', 'Hoa Binh': 'Hòa Bình',
      'Hung Yen': 'Hưng Yên', 'Lai Chau': 'Lai Châu', 'Lang Son': 'Lạng Sơn',
      'Lao Cai': 'Lào Cai', 'Nam Dinh': 'Nam Định', 'Nghe An': 'Nghệ An',
      'Ninh Binh': 'Ninh Bình', 'Phu Tho': 'Phú Thọ', 'Quang Ninh': 'Quảng Ninh',
      'Son La': 'Sơn La', 'Thai Binh': 'Thái Bình', 'Thai Nguyen': 'Thái Nguyên',
      'Thanh Hoa': 'Thanh Hóa', 'Tuyen Quang': 'Tuyên Quang', 'Vinh Phuc': 'Vĩnh Phúc',
      'Yen Bai': 'Yên Bái', 'Vinh': 'Vinh', 'Binh Dinh': 'Bình Định',
      'Binh Thuan': 'Bình Thuận', 'Dak Lak': 'Đắk Lắk', 'Dak Nong': 'Đắk Nông',
      'Gia Lai': 'Gia Lai', 'Khanh Hoa': 'Khánh Hòa', 'Kon Tum': 'Kon Tum',
      'Lam Dong': 'Lâm Đồng', 'Ninh Thuan': 'Ninh Thuận', 'Phu Yen': 'Phú Yên',
      'Quang Binh': 'Quảng Bình', 'Quang Nam': 'Quảng Nam', 'Quang Ngai': 'Quảng Ngãi',
      'Quang Tri': 'Quảng Trị', 'Thua Thien-Hue': 'Thừa Thiên Huế', 'Hue': 'Huế',
      'Nha Trang': 'Nha Trang', 'Qui Nhon': 'Quy Nhơn', 'Phan Thiet': 'Phan Thiết',
      'Da Lat': 'Đà Lạt', 'An Giang': 'An Giang', 'Ba Ria-Vung Tau': 'Bà Rịa - Vũng Tàu',
      'Vung Tau': 'Vũng Tàu', 'Bac Lieu': 'Bạc Liêu', 'Ben Tre': 'Bến Tre',
      'Binh Duong': 'Bình Dương', 'Binh Phuoc': 'Bình Phước', 'Ca Mau': 'Cà Mau',
      'Dong Nai': 'Đồng Nai', 'Bien Hoa': 'Biên Hòa', 'Dong Thap': 'Đồng Tháp',
      'Hau Giang': 'Hậu Giang', 'Kien Giang': 'Kiên Giang', 'Rach Gia': 'Rạch Giá',
      'Long An': 'Long An', 'Long Xuyen': 'Long Xuyên', 'Soc Trang': 'Sóc Trăng',
      'Tay Ninh': 'Tây Ninh', 'Tien Giang': 'Tiền Giang', 'Tra Vinh': 'Trà Vinh',
      'Vinh Long': 'Vĩnh Long', 'Buon Ma Thuot': 'Buôn Ma Thuột',
      'Thu Dau Mot': 'Thủ Dầu Một', 'Di An': 'Dĩ An', 'Quy Nhon': 'Quy Nhơn',
      'My Tho': 'Mỹ Tho', 'Ha Long': 'Hạ Long', 'Son Tay': 'Sơn Tây',
      'Cam Pha': 'Cẩm Phả', 'Long Khanh': 'Long Khánh'
    };
    
    return cityTranslations[cleanName] || cleanName;
  }
  
  return name;
}

/**
 * Writes normalized geography data to a spreadsheet
 */
function writeGeographyToSheet(data, sheetName, locationLabel, isIncremental = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else if (!isIncremental) {
    sheet.clear();
  }
  
  const headers = ['Date', locationLabel, 'Followers'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#FBBC04')
    .setFontColor('#000000');
    
  let finalRows = data;
  
  if (isIncremental && sheet.getLastRow() > 1) {
    const existingData = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
    const newKeys = new Set(data.map(r => `${r[0]}|${r[1]}`));
    
    const preservedRows = existingData.filter(row => {
      const key = `${formatDate(new Date(row[0]))}|${row[1]}`;
      return !newKeys.has(key);
    });
    
    finalRows = preservedRows.concat(data);
    finalRows.sort((a, b) => {
      const dateCompare = new Date(a[0]) - new Date(b[0]);
      if (dateCompare !== 0) return dateCompare;
      return b[2] - a[2];
    });
    
    sheet.clear();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#FBBC04')
      .setFontColor('#000000');
  }
  
  if (finalRows.length > 0) {
    sheet.getRange(2, 1, finalRows.length, headers.length).setValues(finalRows);
  }
  
  sheet.setFrozenRows(1);
  Logger.log(`Wrote ${finalRows.length} demographic rows to ${sheetName} (Incremental: ${isIncremental})`);
}

/**
 * Create Page Unique Reach Analytics sheet (Optimized for BI)
 */
function createPageImpressionsAnalytics() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName('Page_Daily_Metrics');
  
  if (!sourceSheet) {
    Logger.log('Page_Daily_Metrics sheet not found, skipping analytics creation');
    return;
  }
  
  const targetSheetName = 'Page_impressions_unique_analytics';
  let analyticsSheet = ss.getSheetByName(targetSheetName);
  if (!analyticsSheet) {
    analyticsSheet = ss.insertSheet(targetSheetName);
  } else {
    analyticsSheet.clear();
  }
  
  const headers = ['Date', 'Type', 'page_posts_impressions_unique', 'page_impressions_unique'];
  analyticsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  analyticsSheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#9C27B0')
    .setFontColor('#ffffff');
  
  const sourceData = sourceSheet.getDataRange().getValues();
  if (sourceData.length <= 1) {
    Logger.log('No data in Page_Daily_Metrics');
    return;
  }
  
  const sourceHeaders = sourceData[0];
  const dateIdx = sourceHeaders.indexOf('Date');
  const pageTotalIdx = sourceHeaders.indexOf('page_impressions_unique');
  const pagePaidIdx = sourceHeaders.indexOf('page_impressions_paid_unique');
  const postTotalIdx = sourceHeaders.indexOf('page_posts_impressions_unique');
  const postPaidIdx = sourceHeaders.indexOf('page_posts_impressions_paid_unique');
  
  if (dateIdx === -1 || pageTotalIdx === -1 || pagePaidIdx === -1 || postTotalIdx === -1 || postPaidIdx === -1) {
    Logger.log('Required unique reach columns not found in Page_Daily_Metrics');
    return;
  }
  
  const unpivotedRows = [];
  for (let i = 1; i < sourceData.length; i++) {
    const row = sourceData[i];
    const date = row[dateIdx];
    
    const pageTotal = Number(row[pageTotalIdx]) || 0;
    const pagePaid = Number(row[pagePaidIdx]) || 0;
    const pageOrganic = Math.max(0, pageTotal - pagePaid);
    
    const postTotal = Number(row[postTotalIdx]) || 0;
    const postPaid = Number(row[postPaidIdx]) || 0;
    const postOrganic = Math.max(0, postTotal - postPaid);
    
    unpivotedRows.push([date, 'Paid', postPaid, pagePaid]);
    unpivotedRows.push([date, 'Organic', postOrganic, pageOrganic]);
  }
  
  unpivotedRows.sort((a, b) => {
    const dateCompare = new Date(a[0]) - new Date(b[0]);
    if (dateCompare !== 0) return dateCompare;
    return a[1].localeCompare(b[1]);
  });
  
  if (unpivotedRows.length > 0) {
    analyticsSheet.getRange(2, 1, unpivotedRows.length, headers.length).setValues(unpivotedRows);
  }
  
  analyticsSheet.setFrozenRows(1);
  Logger.log(`Created ${targetSheetName} with ${unpivotedRows.length} rows`);
}

// ============================================
// CONFIG & SYNC MANAGEMENT
// ============================================

/**
 * Task for automated triggers (Hourly/Daily)
 */
function autoSyncTask() {
  const confRows = getAllConfigRows();
  if (!confRows || confRows.length === 0) {
    Logger.log("No config rows found. Skipping auto-sync.");
    return;
  }

  const activeRows = confRows.filter(r => r.auto_sync === true || String(r.auto_sync).toUpperCase() === 'TRUE');
  if (activeRows.length === 0) {
    Logger.log("No active auto-sync modules found.");
    return;
  }
  
  const groupedByFanpage = {};
  activeRows.forEach(r => {
    if (!groupedByFanpage[r.fanpage_id]) {
      groupedByFanpage[r.fanpage_id] = [];
    }
    groupedByFanpage[r.fanpage_id].push(r);
  });
  
  const props = PropertiesService.getScriptProperties();

  for (const [pageId, rows] of Object.entries(groupedByFanpage)) {
    const pageToken = props.getProperty(`PAGE_TOKEN_${pageId}`) || getPageAccessToken();
    const pageName = rows[0].fanpage_name || pageId;
    
    if (props.getProperty('POST_CHK_KEY') && rows.some(r => r.module === 'post_performance')) {
       Logger.log(`[AutoSync] Previous post sync checkpoint is active. Skipping POST sync for ${pageName}.`);
       const nonPostRows = rows.filter(r => r.module !== 'post_performance');
       if (nonPostRows.length === 0) continue; 
    }
    
    const pConfig = {
      pageId: pageId,
      pageName: pageName,
      pageAccessToken: pageToken,
      importPageInsights: false,
      importAudienceCity: false,
      importAudienceCountry: false,
      importPostInsights: false,
      isIncremental: true,
      isAutoSync: true
    };
    
    let earliestStart = new Date();
    let latestEnd = new Date('1970-01-01');

    rows.forEach(r => {
       const freshRange = recalcNextSyncRange(r);
       
       const sDate = new Date(freshRange.next_sync_start);
       const eDate = new Date(freshRange.next_sync_end);
       
       if (sDate < earliestStart) earliestStart = sDate;
       if (eDate > latestEnd) latestEnd = eDate;
       
       if (r.module === 'page_insights') {
         pConfig.importPageInsights = true; pConfig.pageMetricsSheet = r.sheet_name;
       } else if (r.module === 'audience_city') {
         pConfig.importAudienceCity = true; pConfig.audienceCitySheet = r.sheet_name;
       } else if (r.module === 'audience_country') {
         pConfig.importAudienceCountry = true; pConfig.audienceCountrySheet = r.sheet_name;
       } else if (r.module === 'post_performance') {
         pConfig.importPostInsights = true; pConfig.postsSheet = r.sheet_name;
       }
    });
    
    pConfig.dateStart = formatDate(earliestStart);
    pConfig.dateEnd = formatDate(latestEnd);
    
    Logger.log(`[AutoSync] Launching Fanpage ${pageName} : ${pConfig.dateStart} to ${pConfig.dateEnd}`);
    
    try {
      importPageAndPostInsights(pConfig);
    } catch(e) {
      Logger.log(`[AutoSync] Error on Fanpage ${pageName}: ${e.message}`);
    }
  }
}

// ============================================
// POST INSIGHTS CHECKPOINT / RESUME SYSTEM
// ============================================

/**
 * Entry point: initialises temp sheets + checkpoint, then starts batch loop.
 */
function initAndProcessPostInsights(posts, config, executionId, startTime) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();

  let chkPostsSheet = ss.getSheetByName(CHK_POSTS_SHEET);
  if (chkPostsSheet) ss.deleteSheet(chkPostsSheet);
  chkPostsSheet = ss.insertSheet(CHK_POSTS_SHEET);
  chkPostsSheet.hideSheet();

  const postRows = posts.map((p, idx) => [
    idx,
    JSON.stringify({
      id: p.id,
      created_time: p.created_time,
      message: (p.message || '').substring(0, 80),
      full_picture: p.full_picture || '',
      permalink_url: p.permalink_url || '',
      status_type: p.status_type || '',
      att_type: (p.attachments && p.attachments.data && p.attachments.data[0]) ? p.attachments.data[0].type : '',
      att_media: (p.attachments && p.attachments.data && p.attachments.data[0]) ? (p.attachments.data[0].media_type || '') : '',
      att_sub: (p.attachments && p.attachments.data && p.attachments.data[0] && p.attachments.data[0].subattachments) ? true : false
    })
  ]);
  chkPostsSheet.getRange(1, 1, postRows.length, 2).setValues(postRows);

  let chkResultsSheet = ss.getSheetByName(CHK_RESULTS_SHEET);
  if (chkResultsSheet) ss.deleteSheet(chkResultsSheet);
  chkResultsSheet = ss.insertSheet(CHK_RESULTS_SHEET);
  chkResultsSheet.hideSheet();
  chkResultsSheet.appendRow(['post_id', 'insights_json', 'summary_json', 'reactions_json']);

  props.setProperty('POST_CHK_TOKEN', config.pageAccessToken || '');
  const chkState = {
    executionId: executionId,
    configStr: JSON.stringify({
      pageId: config.pageId,
      pageName: config.pageName || '',
      postsSheet: config.postsSheet || 'Posts_Performance',
      isIncremental: config.isIncremental || false,
      dateStart: config.dateStart,
      dateEnd: config.dateEnd
    }),
    currentIndex: 0,
    totalPosts: posts.length,
    postsWithInsights: 0,
    postsFailed: 0,
    apiCallCount: 0
  };
  props.setProperty(POST_CHK_KEY, JSON.stringify(chkState));

  Logger.log(`[PostChk] Initialised checkpoint for ${posts.length} posts. Starting batch loop.`);
  return processPostsBatchLoop(startTime);
}

/**
 * Core batch processing loop.
 */
function processPostsBatchLoop(startTime) {
  const props = PropertiesService.getScriptProperties();
  const chkStr = props.getProperty(POST_CHK_KEY);
  if (!chkStr) {
    Logger.log('[PostChk] No checkpoint found. Aborting.');
    return { done: true, postsWithInsights: 0, postsFailed: 0, apiCallCount: 0, errorsList: ['No checkpoint found'] };
  }

  const chk = JSON.parse(chkStr);
  const cfg = JSON.parse(chk.configStr);
  cfg.pageAccessToken = props.getProperty('POST_CHK_TOKEN') || '';
  if (!cfg.pageAccessToken) {
    cfg.pageAccessToken = getPageAccessToken() || '';
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const chkPostsSheet = ss.getSheetByName(CHK_POSTS_SHEET);
  if (!chkPostsSheet) {
    Logger.log('[PostChk] _CHK_POSTS sheet missing. Aborting.');
    return { done: true, postsWithInsights: 0, postsFailed: 0, apiCallCount: 0, errorsList: ['CHK_POSTS sheet missing'] };
  }
  const postRawData = chkPostsSheet.getRange(1, 2, chk.totalPosts, 1).getValues();
  const posts = postRawData.map(r => {
    try { return JSON.parse(r[0]); }
    catch(e) { Logger.log('[PostChk] Bad post JSON in _CHK_POSTS: ' + r[0]); return null; }
  }).filter(p => p !== null);

  let errorsList = [];
  let { currentIndex, postsWithInsights, postsFailed, apiCallCount } = chk;

  const reactionTypes = ['LIKE', 'LOVE', 'WOW', 'HAHA', 'SAD', 'ANGRY', 'THANKFUL', 'PRIDE', 'CARE', 'FIRE', 'HUNDRED'];

  while (currentIndex < posts.length) {
    const elapsed = new Date() - startTime;
    if (elapsed > MAX_EXEC_MS) {
      Logger.log(`[PostChk] Time limit at post ${currentIndex}/${posts.length}. Saving + scheduling resume.`);

      chk.currentIndex = currentIndex;
      chk.postsWithInsights = postsWithInsights;
      chk.postsFailed = postsFailed;
      chk.apiCallCount = apiCallCount;
      props.setProperty(POST_CHK_KEY, JSON.stringify(chk));

      ScriptApp.newTrigger('resumePostInsightsFetch')
        .timeBased()
        .after(45 * 1000)
        .create();

      return { paused: true, currentIndex: currentIndex };
    }

    const chunk = posts.slice(currentIndex, currentIndex + POST_BATCH_SIZE);
    const requests = [];
    const requestContexts = [];

    chunk.forEach(post => {
      const pid = post.id;
      const tok = cfg.pageAccessToken;

      requests.push({ url: `${FB_BASE_URL}/${pid}/insights?metric=post_clicks,post_media_view,post_impressions_unique,post_impressions_paid_unique,post_impressions_organic_unique,post_video_views_unique,post_video_views_organic_unique,post_video_views_paid_unique&period=lifetime&access_token=${tok}`, muteHttpExceptions: true });
      requestContexts.push({ postId: pid, type: 'insights' });

      requests.push({ url: `${FB_BASE_URL}/${pid}?fields=comments.summary(true),reactions.summary(true),shares&access_token=${tok}`, muteHttpExceptions: true });
      requestContexts.push({ postId: pid, type: 'summary' });

      requests.push({ url: `${FB_BASE_URL}/${pid}/reactions?summary=total_count&limit=0&access_token=${tok}`, muteHttpExceptions: true });
      requestContexts.push({ postId: pid, type: 'reactions_total' });

      reactionTypes.forEach(rType => {
        requests.push({ url: `${FB_BASE_URL}/${pid}/reactions?type=${rType}&summary=total_count&limit=0&access_token=${tok}`, muteHttpExceptions: true });
        requestContexts.push({ postId: pid, type: `reaction_${rType}` });
      });
    });

    const chunkInsights = {};
    const chunkSummary = {};
    const chunkReactions = {};
    chunk.forEach(p => {
      chunkInsights[p.id] = { clicks:0, media_view:0, post_impressions_unique:0, post_impressions_paid_unique:0, post_impressions_organic_unique:0, post_video_views_unique:0, post_video_views_organic_unique:0, post_video_views_paid_unique:0 };
      chunkSummary[p.id] = { comments:0, likes:0, shares:0 };
      chunkReactions[p.id] = { reactions_total_count:0, reaction_LIKE:0, reaction_LOVE:0, reaction_WOW:0, reaction_HAHA:0, reaction_SAD:0, reaction_ANGRY:0, reaction_THANKFUL:0, reaction_PRIDE:0, reaction_CARE:0, reaction_FIRE:0, reaction_HUNDRED:0 };
    });

    try {
      const responses = UrlFetchApp.fetchAll(requests);
      apiCallCount += requests.length;

      responses.forEach((res, idx) => {
        const ctx = requestContexts[idx];
        let data;
        try { data = JSON.parse(res.getContentText()); } catch(e) { return; }
        if (data.error) {
          if (ctx.type === 'insights' || ctx.type === 'summary') {
            errorsList.push(`Post ${ctx.postId} ${ctx.type}: ${data.error.message}`);
            postsFailed++;
          }
          return;
        }

        if (ctx.type === 'insights' && data.data) {
          data.data.forEach(item => {
            const val = (item.values && item.values[0]) ? (item.values[0].value || 0) : 0;
            const ins = chunkInsights[ctx.postId];
            if (item.name === 'post_clicks') ins.clicks = val;
            if (item.name === 'post_media_view') ins.media_view = val;
            if (item.name === 'post_impressions_unique') ins.post_impressions_unique = val;
            if (item.name === 'post_impressions_paid_unique') ins.post_impressions_paid_unique = val;
            if (item.name === 'post_impressions_organic_unique') ins.post_impressions_organic_unique = val;
            if (item.name === 'post_video_views_unique') ins.post_video_views_unique = val;
            if (item.name === 'post_video_views_organic_unique') ins.post_video_views_organic_unique = val;
            if (item.name === 'post_video_views_paid_unique') ins.post_video_views_paid_unique = val;
          });
        } else if (ctx.type === 'summary') {
          chunkSummary[ctx.postId] = {
            comments: data.comments && data.comments.summary ? data.comments.summary.total_count : 0,
            likes: data.reactions && data.reactions.summary ? data.reactions.summary.total_count : 0,
            shares: data.shares ? data.shares.count : 0
          };
          postsWithInsights++;
        } else if (ctx.type === 'reactions_total') {
          chunkReactions[ctx.postId].reactions_total_count = data.summary && data.summary.total_count ? data.summary.total_count : 0;
        } else if (ctx.type.startsWith('reaction_')) {
          const rType = ctx.type.replace('reaction_', '');
          chunkReactions[ctx.postId][`reaction_${rType}`] = data.summary && data.summary.total_count ? data.summary.total_count : 0;
        }
      });
    } catch(e) {
      Logger.log(`[PostChk] fetchAll error: ${e.message}`);
      errorsList.push(`Batch fetchAll error: ${e.message}`);
    }

    appendBatchToChkResults(chunk, chunkInsights, chunkSummary, chunkReactions, ss);

    currentIndex += POST_BATCH_SIZE;
    Logger.log(`[PostChk] Processed ${Math.min(currentIndex, posts.length)}/${posts.length} posts`);
    Utilities.sleep(POST_BATCH_SLEEP);
  }

  Logger.log(`[PostChk] All posts processed. Finalising.`);
  finalizePostInsights(cfg, ss);

  props.deleteProperty(POST_CHK_KEY);

  return { done: true, postsWithInsights, postsFailed, apiCallCount, errorsList };
}

/**
 * Appends a processed batch row to _CHK_RESULTS sheet.
 */
function appendBatchToChkResults(chunk, chunkInsights, chunkSummary, chunkReactions, ss) {
  const sheet = ss.getSheetByName(CHK_RESULTS_SHEET);
  if (!sheet) return;
  const rows = chunk.map(p => [
    p.id,
    JSON.stringify(chunkInsights[p.id]),
    JSON.stringify(chunkSummary[p.id]),
    JSON.stringify(chunkReactions[p.id])
  ]);
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
}

/**
 * Trigger handler: resumes batch loop after a time-limit pause.
 */
function resumePostInsightsFetch() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'resumePostInsightsFetch') {
      ScriptApp.deleteTrigger(t);
    }
  });

  Logger.log('[PostChk] resumePostInsightsFetch triggered.');
  processPostsBatchLoop(new Date());
}

/**
 * Reads from _CHK_RESULTS + _CHK_POSTS, builds final rows and writes to Posts_Performance.
 */
function finalizePostInsights(cfg, ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();

  const postsSheet = ss.getSheetByName(CHK_POSTS_SHEET);
  const resultsSheet = ss.getSheetByName(CHK_RESULTS_SHEET);
  if (!postsSheet || !resultsSheet) {
    Logger.log('[PostChk] Temp sheets not found for finalize. Aborting.');
    return;
  }

  const totalPosts = postsSheet.getLastRow();
  const postRaw = postsSheet.getRange(1, 2, totalPosts, 1).getValues();
  const posts = postRaw.map(r => {
    const p = JSON.parse(r[0]);
    p.attachments = (p.att_type || p.att_media || p.att_sub)
      ? { data: [{ type: p.att_type, media_type: p.att_media, subattachments: p.att_sub ? { data: [{}] } : null }] }
      : null;
    return p;
  });

  const resultsLastRow = resultsSheet.getLastRow();
  const insightsMap = new Map();
  const summaryMap = new Map();
  const reactionsMap = new Map();

  if (resultsLastRow > 1) {
    const resultsData = resultsSheet.getRange(2, 1, resultsLastRow - 1, 4).getValues();
    resultsData.forEach(row => {
      const pid = row[0];
      try { insightsMap.set(pid, JSON.parse(row[1])); } catch(e) {}
      try { summaryMap.set(pid, JSON.parse(row[2])); } catch(e) {}
      try { reactionsMap.set(pid, JSON.parse(row[3])); } catch(e) {}
    });
  }

  const postsData = processPostsData(posts, insightsMap, summaryMap, reactionsMap);
  writePostsToSheet(postsData, cfg.postsSheet || 'Posts_Performance', cfg.isIncremental || false);

  try { ss.deleteSheet(ss.getSheetByName(CHK_POSTS_SHEET)); } catch(e) {}
  try { ss.deleteSheet(ss.getSheetByName(CHK_RESULTS_SHEET)); } catch(e) {}

  Logger.log(`[PostChk] Finalised. Wrote ${postsData.length} rows to ${cfg.postsSheet || 'Posts_Performance'}.`);
}

// ============================================
// SCHEDULER LOGIC
// ============================================

function stopAutomation(silent = false) {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'autoSyncTask') {
      ScriptApp.deleteTrigger(t);
    }
  });
  PropertiesService.getScriptProperties().deleteProperty('SYNC_INTERVAL');
  if (!silent) {
    SpreadsheetApp.getUi().alert("❌ Auto sync disabled.");
  }
}

/**
 * Monthly Full Fetch Task
 */
function monthlyFullFetchTask() {
  const confRows = getAllConfigRows();
  if (!confRows || confRows.length === 0) {
    Logger.log("No System Config found. Skipping monthly fetch.");
    return;
  }
  
  const activePostRows = confRows.filter(r => 
    r.module === 'post_performance' && 
    (r.auto_sync === true || String(r.auto_sync).toUpperCase() === 'TRUE')
  );

  if (activePostRows.length === 0) {
    Logger.log("No active post_performance syncs found. Skipping.");
    return;
  }
  
  const props = PropertiesService.getScriptProperties();

  activePostRows.forEach(r => {
    if(props.getProperty('POST_CHK_KEY')) {
      Logger.log(`[MonthlyFullFetch] Previous post sync check point is still active. Skipping new trigger for Fanpage ${r.fanpage_name || r.fanpage_id}.`);
      return;
    }
    
    const endD = new Date();
    const pageToken = props.getProperty(`PAGE_TOKEN_${r.fanpage_id}`) || getPageAccessToken();
    
    const pConfig = {
      pageId: r.fanpage_id,
      pageName: r.fanpage_name || '',
      pageAccessToken: pageToken,
      dateStart: '2020-01-01',
      dateEnd: formatDate(endD),
      importPageInsights: false,
      importAudienceCity: false,
      importAudienceCountry: false,
      importPostInsights: true,
      postsSheet: r.sheet_name,
      isIncremental: true,
      isAutoSync: true
    };
    
    Logger.log(`[MonthlyFullFetch] Launching Full Data Fetch for Posts: 2020-01-01 to ${pConfig.dateEnd} on Fanpage ${r.fanpage_name || r.fanpage_id}`);
    
    try {
      importPageAndPostInsights(pConfig);
      
      const nextDate = new Date();
      nextDate.setMonth(nextDate.getMonth() + 1);
      upsertConfigRow(r.fanpage_id, 'post_performance', r.sheet_name, {
        next_full_fetch: formatDateTime(nextDate)
      });
      
    } catch (e) {
      Logger.log(`[MonthlyFullFetch] Error on Fanpage ${r.fanpage_name || r.fanpage_id}: ${e.message}`);
    }
  });
}
