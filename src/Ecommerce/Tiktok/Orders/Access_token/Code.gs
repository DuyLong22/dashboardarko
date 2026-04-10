function RefreshTiktokAccessTokenToSheet() {
  var APP_KEY = '6icoqpi3murfg';
  var APP_SECRET = '98aa9b06cfe35b217ab124f72166dd98c853dbf4';
  
  // ========= LẤY REFRESH_TOKEN MỚI NHẤT TỪ SHEET =========
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = 'RefreshAccessToken';
  var sheet = ss.getSheetByName(sheetName);
  var REFRESH_TOKEN;

  if (sheet && sheet.getLastRow() > 1) {
    // cột refresh_token = G (column 7)
    var lastRow = sheet.getLastRow();
    REFRESH_TOKEN = sheet.getRange(lastRow, 7).getValue(); // col 7 = G
  } else {
    throw new Error('Không tìm thấy refresh_token trong sheet RefreshAccessToken');
  }

  var endpoint = 'https://auth.tiktok-shops.com/api/v2/token/refresh';

  var params = {
    app_key: APP_KEY,
    app_secret: APP_SECRET,
    refresh_token: REFRESH_TOKEN,
    grant_type: 'refresh_token'
  };

  var query = Object.keys(params)
    .map(function(k) {
      return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]);
    })
    .join('&');

  var url = endpoint + '?' + query;

  var options = {
    method: 'get',
    muteHttpExceptions: true,
  };

  var response = UrlFetchApp.fetch(url, options);
  var body = response.getContentText();
  var json = JSON.parse(body);

  // Lấy hoặc tạo sheet "RefreshAccessToken" (đã lấy ở trên)
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  // Tạo header nếu sheet đang trống
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 14).setValues([[
      'code',
      'message',
      'request_id',
      'access_token',
      'access_token_expire_in',
      'access_token_expire_in (VN)',
      'refresh_token',
      'refresh_token_expire_in',
      'refresh_token_expire_in (VN)',
      'open_id',
      'seller_name',
      'seller_base_region',
      'user_type',
      'granted_scopes'
    ]]);
  }

  // Hàm convert UNIX timestamp (giây) -> chuỗi datetime VN định dạng mm/dd/yyyy hh:mm:ss
  function formatUnixToVNDateTime(ts) {
    if (!ts) return '';
    var date = new Date(ts * 1000); // UNIX giây -> ms
    // Nếu timezone của file đã set là GMT+7 (VN) thì không cần +7 nữa.
    // Nếu muốn cưỡng bức GMT+7 thì bỏ comment 2 dòng bên dưới:
    // var tzOffset = 7 * 60 * 60 * 1000;
    // date = new Date(date.getTime() + tzOffset);

    var month = ('0' + (date.getMonth() + 1)).slice(-2);
    var day = ('0' + date.getDate()).slice(-2);
    var year = date.getFullYear();
    var hours = ('0' + date.getHours()).slice(-2);
    var minutes = ('0' + date.getMinutes()).slice(-2);
    var seconds = ('0' + date.getSeconds()).slice(-2);

    return month + '/' + day + '/' + year + ' ' + hours + ':' + minutes + ':' + seconds;
  }

  // Nếu API trả về thành công
  if (json.code === 0) {
    var data = json.data || {};

    var accessToken = data.access_token || '';
    var accessTokenExpireIn = data.access_token_expire_in || '';
    var refreshToken = data.refresh_token || '';
    var refreshTokenExpireIn = data.refresh_token_expire_in || '';
    var openId = data.open_id || '';
    var sellerName = data.seller_name || '';
    var sellerBaseRegion = data.seller_base_region || '';
    var userType = data.user_type || '';
    var grantedScopes = (data.granted_scopes || []).join(', ');

    var accessTokenExpireVN = formatUnixToVNDateTime(accessTokenExpireIn);
    var refreshTokenExpireVN = formatUnixToVNDateTime(refreshTokenExpireIn);

    // Ghi vào dòng mới (log lịch sử)
    var nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, 1, 14).setValues([[
      json.code,
      json.message || '',
      json.request_id || '',
      accessToken,
      accessTokenExpireIn,
      accessTokenExpireVN,
      refreshToken,
      refreshTokenExpireIn,
      refreshTokenExpireVN,
      openId,
      sellerName,
      sellerBaseRegion,
      userType,
      grantedScopes
    ]]);

  } else {
    // Ghi lỗi (code, message, request_id) để debug
    var nextRowErr = sheet.getLastRow() + 1;
    sheet.getRange(nextRowErr, 1, 1, 3).setValues([[
      json.code || '',
      json.message || '',
      json.request_id || ''
    ]]);
  }
  
  // ========= SAU KHI REFRESH XONG: TỰ ĐỘNG SET TRIGGER LẦN TIẾP =========
  deleteRefreshTriggers();     // xóa các trigger cũ của hàm này (nếu có)
  createAutoRefreshTrigger();  // tạo trigger mới dựa trên access_token_expire_in (VN) mới nhất
}

function createAutoRefreshTrigger() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('RefreshAccessToken');
  if (!sheet || sheet.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert('Chưa có dữ liệu access_token_expire_in (VN) để tạo trigger.');
    return;
  }

  // Lấy toàn bộ cột F (access_token_expire_in VN), từ row 2 trở đi
  var lastRow = sheet.getLastRow();
  var values = sheet.getRange(2, 6, lastRow - 1, 1).getValues(); // col 6 = F
  
  // Tìm giá trị mới nhất (date gần nhất trong tương lai)
  var maxDate = null;
  values.forEach(function(r) {
    var val = r[0];
    var d = null;
    
    // Parse chuỗi mm/dd/yyyy hh:mm:ss thành Date object
    if (typeof val === 'string' && val.trim() !== '') {
      // Format: mm/dd/yyyy hh:mm:ss
      var parts = val.split(' ');
      if (parts.length === 2) {
        var datePart = parts[0]; // mm/dd/yyyy
        var timePart = parts[1]; // hh:mm:ss
        
        var dateFields = datePart.split('/');
        var timeFields = timePart.split(':');
        
        if (dateFields.length === 3 && timeFields.length === 3) {
          var month = parseInt(dateFields[0]) - 1; // JS months are 0-indexed
          var day = parseInt(dateFields[1]);
          var year = parseInt(dateFields[2]);
          var hour = parseInt(timeFields[0]);
          var minute = parseInt(timeFields[1]);
          var second = parseInt(timeFields[2]);
          
          d = new Date(year, month, day, hour, minute, second);
        }
      }
    } else if (val instanceof Date) {
      d = val;
    }
    
    if (d && !isNaN(d.getTime())) {
      if (!maxDate || d > maxDate) maxDate = d;
    }
  });

  if (!maxDate) {
    SpreadsheetApp.getUi().alert('Không tìm thấy giá trị ngày hợp lệ ở cột F (access_token_expire_in VN).');
    return;
  }

  // Trừ 5 phút
  var runAt = new Date(maxDate.getTime() - 5 * 60 * 1000);

  // Tạo trigger mới (1 lần)
  ScriptApp.newTrigger('RefreshTiktokAccessTokenToSheet')
    .timeBased()
    .at(runAt)
    .create();

  SpreadsheetApp.getUi().alert('✅ Đã tạo trigger TikTok chạy lúc: ' + runAt);
}

function deleteRefreshTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'RefreshTiktokAccessTokenToSheet') {
      ScriptApp.deleteTrigger(t);
    }
  });
}

function clearTiktokTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  var count = 0;
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'RefreshTiktokAccessTokenToSheet') {
      ScriptApp.deleteTrigger(t);
      count++;
    }
  });
  SpreadsheetApp.getUi().alert('✅ Đã xóa ' + count + ' trigger TikTok.');
}

function showCurrentTiktokTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  var tiktokTriggers = [];
  
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'RefreshTiktokAccessTokenToSheet') {
      tiktokTriggers.push(t);
    }
  });
  
  var msg = '📋 Danh sách TikTok triggers:\n\n';
  if (tiktokTriggers.length === 0) {
    msg += 'Không có trigger TikTok nào.';
  } else {
    tiktokTriggers.forEach(function(t, i) {
      msg += (i + 1) + '. func: ' + t.getHandlerFunction();
      
      if (t.getEventType() === ScriptApp.EventType.CLOCK) {
        msg += ' (time-based)';
      }
      msg += '\n';
    });
  }
  SpreadsheetApp.getUi().alert(msg);
}

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('🎵 TikTok Token')
    .addItem('🔄 Refresh ngay', 'RefreshTiktokAccessTokenToSheet')
    .addItem('⏰ Tạo auto-trigger (5 phút trước hết hạn)', 'createAutoRefreshTrigger')
    .addItem('👁️ Xem trigger TikTok', 'showCurrentTiktokTriggers')
    .addItem('🗑️ Clear trigger TikTok', 'clearTiktokTriggers')
    .addToUi();
}

