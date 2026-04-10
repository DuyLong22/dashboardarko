/************** MENU UI **************/

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('TikTok Insight')
    .addItem('Refresh ngay', 'menuRefreshNow')
    .addItem('Tạo auto-trigger', 'menuCreateAutoTrigger')
    .addItem('Xem trigger', 'menuShowTriggers')
    .addItem('Xem access token', 'menuShowAccessToken')
    .addItem('Clear trigger', 'menuClearTriggers')
    .addToUi();
}

/************** SHEET & TOKEN LOGIC **************/

function renewTiktokShortTermToken() {
  var sheetName = 'Tiktok_Insight_Refresh_Access_Token';
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  
  // Nếu chưa có sheet -> tạo mới
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  
  var lastRow = sheet.getLastRow();
  
  // Nếu sheet chưa có header => tạo header
  if (lastRow === 0) {
    sheet.appendRow([
      'timestamp_vn',
      'request_id',
      'access_token',
      'expires_in',
      'expires_in (VN)',
      'open_id',
      'refresh_token',
      'refresh_token_expires_in',
      'refresh_token_expires_in (VN)',
      'scope',
      'token_type'
    ]);
    lastRow = 1;
  }
  
  // Lấy refresh_token mới nhất (dòng cuối cùng)
  var lastDataRow = sheet.getLastRow();
  var refreshTokenColIndex = 7; // cột 'refresh_token' theo header mới
  var latestRefreshToken = null;
  
  if (lastDataRow > 1) {
    latestRefreshToken = sheet.getRange(lastDataRow, refreshTokenColIndex).getValue();
  }
  
  // Nếu chưa có dòng dữ liệu hoặc refresh_token trống -> dùng hard-code lần đầu
  if (!latestRefreshToken) {
    latestRefreshToken = 'rft.IFXHQCHVz0OT4W0RPpQ5AQUH2ex2kUFEGYqCPkATf7XPzT2WynwXLX0RLBrF!6512.va';
  }
  
  var url = 'https://business-api.tiktok.com/open_api/v1.3/tt_user/oauth2/refresh_token/';
  
  var payload = {
    client_id: '7579866372591583249',
    client_secret: '0509befa4ca15178e6d0ac43dabdc32507b0c085',
    grant_type: 'refresh_token',
    refresh_token: latestRefreshToken
  };
  
  var options = {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    payload: JSON.stringify(payload)
  };
  
  var response = UrlFetchApp.fetch(url, options);
  var bodyText = response.getContentText();
  var body = JSON.parse(bodyText);
  
  Logger.log(body);
  
  if (body.code !== 0 || !body.data) {
    Logger.log('Error code: ' + body.code + ' message: ' + body.message);
    SpreadsheetApp.getUi().alert('Lỗi renew token: ' + body.code + ' - ' + body.message);
    return;
  }
  
  var data = body.data;
  var now = new Date(); // giờ VN (theo timezone của Spreadsheet)
  
  // Tính thời điểm hết hạn access_token (VN)
  var expiresIn = data.expires_in; // giây
  var expiresInMs = expiresIn * 1000;
  var accessTokenExpireTimeVN = new Date(now.getTime() + expiresInMs);
  
  // Tính thời điểm hết hạn refresh_token (VN)
  var refreshTokenExpiresIn = data.refresh_token_expires_in; // giây
  var refreshTokenExpiresInMs = refreshTokenExpiresIn * 1000;
  var refreshTokenExpireTimeVN = new Date(now.getTime() + refreshTokenExpiresInMs);
  
  // Ghi 1 dòng dữ liệu mới
  sheet.appendRow([
    now,                         // timestamp_vn
    body.request_id,             // request_id
    data.access_token,           // access_token
    expiresIn,                   // expires_in
    accessTokenExpireTimeVN,     // expires_in (VN)
    data.open_id,                // open_id
    data.refresh_token,          // refresh_token
    refreshTokenExpiresIn,       // refresh_token_expires_in
    refreshTokenExpireTimeVN,    // refresh_token_expires_in (VN)
    data.scope,                  // scope
    data.token_type              // token_type
  ]);
  
  // Sau khi renew xong thì cập nhật trigger mới dựa trên dòng vừa ghi
  createOrUpdateTokenRefreshTrigger();
}

function createOrUpdateTokenRefreshTrigger() {
  var sheetName = 'Tiktok_Insight_Refresh_Access_Token';
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    return;
  }
  
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    // chưa có dữ liệu token
    return;
  }
  
  // Lấy timestamp_vn và expires_in từ dòng cuối
  var range = sheet.getRange(lastRow, 1, 1, 4);
  var values = range.getValues()[0];
  
  var timestamp = values[0];   // timestamp_vn (Date object)
  var expiresIn = values[3];   // expires_in (số giây)
  
  if (!timestamp || !expiresIn) {
    return;
  }
  
  var expiresInMs = expiresIn * 1000;
  var twoHoursMs = 2 * 60 * 60 * 1000;
  
  // Thời điểm access_token hết hạn
  var expireTime = new Date(timestamp.getTime() + expiresInMs);
  // Thời điểm trigger cần chạy: trước expire 2 tiếng
  var triggerTime = new Date(expireTime.getTime() - twoHoursMs);
  
  // Nếu triggerTime đã ở quá khứ -> đặt 5 phút nữa
  var now = new Date();
  if (triggerTime.getTime() <= now.getTime()) {
    triggerTime = new Date(now.getTime() + 5 * 60 * 1000);
  }
  
  // Xóa các trigger cũ của hàm renewTiktokShortTermToken
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'renewTiktokShortTermToken') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  
  // Tạo trigger mới cho hàm renewTiktokShortTermToken
  ScriptApp.newTrigger('renewTiktokShortTermToken')
    .timeBased()
    .at(triggerTime)
    .create();
}

/************** MENU HANDLERS **************/

// 1) Nút "Refresh ngay"
function menuRefreshNow() {
  renewTiktokShortTermToken();
  SpreadsheetApp.getUi().alert('Đã chạy \"Refresh ngay\". Kiểm tra sheet Tiktok_Insight_Refresh_Access_Token để xem token mới.');
}

// 2) Nút "Tạo auto-trigger"
function menuCreateAutoTrigger() {
  createOrUpdateTokenRefreshTrigger();
  SpreadsheetApp.getUi().alert('Đã tạo/cập nhật auto-trigger cho hàm renewTiktokShortTermToken.');
}

// 3) Nút "Xem trigger"
function menuShowTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  if (triggers.length === 0) {
    SpreadsheetApp.getUi().alert('Hiện không có trigger nào.');
    return;
  }
  
  var msg = 'Danh sách trigger hiện có:\n';
  triggers.forEach(function(tr) {
    msg += '- Function: ' + tr.getHandlerFunction();
    try {
      var evType = tr.getEventType();
      msg += ' | EventType: ' + evType;
    } catch (e) {
      // Một số trigger không có event type (tùy loại), có thể bỏ qua
    }
    msg += '\n';
  });
  
  SpreadsheetApp.getUi().alert(msg);
}

// 4) Nút "Xem access token" (dòng cuối cùng)
function menuShowAccessToken() {
  var sheetName = 'Tiktok_Insight_Refresh_Access_Token';
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert('Chưa có access token nào trong sheet ' + sheetName + '.');
    return;
  }
  
  var lastRow = sheet.getLastRow();
  var accessTokenColIndex = 3; // cột 'access_token'
  var expiresInVNColIndex = 5; // cột 'expires_in (VN)'
  
  var accessToken = sheet.getRange(lastRow, accessTokenColIndex).getValue();
  var expireVN = sheet.getRange(lastRow, expiresInVNColIndex).getValue();
  
  var msg = 'Access token hiện tại:\n' + accessToken + '\n\nHết hạn (VN): ' + expireVN;
  SpreadsheetApp.getUi().alert(msg);
}

// 5) Nút "Clear trigger"
function menuClearTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(tr) {
    ScriptApp.deleteTrigger(tr);
  });
  SpreadsheetApp.getUi().alert('Đã xóa toàn bộ trigger của project.');
}

