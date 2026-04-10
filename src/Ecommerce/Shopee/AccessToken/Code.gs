function RefreshAccessTokenToSheet() {
  // ========= CONFIG =========
  var PARTNER_ID  = 2014257;
  var PARTNER_KEY = 'shpk686d615367736e734e796251724969594763674d6c56735a6f4c6f69764f';
  var SHOP_ID     = 862437930;
  var MERCHANT_ID = null;
  var USE_SANDBOX = false;

  // ========= LẤY REFRESH_TOKEN MỚI NHẤT TỪ SHEET =========
  var ss = SpreadsheetApp.getActive();
  var sheetName = 'RefreshAccessToken';
  var sheet = ss.getSheetByName(sheetName);
  var REFRESH_TOKEN;

  if (sheet && sheet.getLastRow() > 1) {
    // cột timestamp_call = A, refresh_token = D
    var lastRow = sheet.getLastRow();
    REFRESH_TOKEN = sheet.getRange(lastRow, 4).getValue(); // col 4 = D
  } else {
    throw new Error('Không tìm thấy refresh_token trong sheet RefreshAccessToken');
  }

  // ========= BUILD URL & SIGN =========
  var host = USE_SANDBOX 
    ? 'https://openplatform.sandbox.test-stable.shopee.sg'
    : 'https://partner.shopeemobile.com';
  var path = '/api/v2/auth/access_token/get';
  var timestamp = Math.floor(Date.now() / 1000);

  var baseString = PARTNER_ID.toString() + path + timestamp.toString();
  var sign = Utilities.computeHmacSha256Signature(baseString, PARTNER_KEY);
  var signHex = sign.map(function(b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');

  var url = host + path +
    '?partner_id=' + PARTNER_ID +
    '&timestamp=' + timestamp +
    '&sign=' + signHex;

  var body = {
    partner_id: PARTNER_ID,
    refresh_token: REFRESH_TOKEN
  };
  if (MERCHANT_ID) {
    body.merchant_id = MERCHANT_ID;
  } else {
    body.shop_id = SHOP_ID;
  }

  var options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  };

  var resp = UrlFetchApp.fetch(url, options);
  var json = JSON.parse(resp.getContentText());

  // ========= GHI RA SHEET =========
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'timestamp_call',   // A
      'request_id',       // B
      'error',            // C
      'refresh_token',    // D
      'access_token',     // E
      'expire_in',        // F
      'expire_in_VN',     // G
      'message',          // H
      'merchant_id',      // I
      'shop_id',          // J
      'partner_id',       // K
      'raw_json'          // L
    ]);
    sheet.getRange('A:A').setNumberFormat('mm/dd/yyyy hh:mm:ss');
    sheet.getRange('G:G').setNumberFormat('mm/dd/yyyy hh:mm:ss');
  }

  var nowVN = new Date();
  var expireSeconds = json.expire_in || 0;
  var expireDateVN = new Date(nowVN.getTime() + expireSeconds * 1000);

  sheet.appendRow([
    nowVN,
    json.request_id || '',
    json.error || '',
    json.refresh_token || '',
    json.access_token || '',
    json.expire_in || '',
    expireDateVN,
    json.message || '',
    json.merchant_id || '',
    json.shop_id || '',
    json.partner_id || PARTNER_ID,
    JSON.stringify(json)
  ]);

  // ========= SAU KHI REFRESH XONG: TỰ ĐỘNG SET TRIGGER LẦN TIẾP =========
  deleteRefreshTriggers();     // xóa các trigger cũ của hàm này (nếu có)
  createAutoRefreshTrigger();  // tạo trigger mới dựa trên expire_in_VN mới nhất
}

function createAutoRefreshTrigger() {
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName('RefreshAccessToken');
  if (!sheet || sheet.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert('Chưa có dữ liệu expire_in_VN để tạo trigger.');
    return;
  }

  // Lấy toàn bộ cột G (expire_in_VN), từ row 2 trở đi
  var lastRow = sheet.getLastRow();
  var values = sheet.getRange(2, 7, lastRow - 1, 1).getValues(); // col 7 = G
  var maxDate = null;
  values.forEach(function(r) {
    var d = r[0];
    if (d instanceof Date) {
      if (!maxDate || d > maxDate) maxDate = d;
    }
  });

  if (!maxDate) {
    SpreadsheetApp.getUi().alert('Không tìm thấy giá trị ngày hợp lệ ở cột G.');
    return;
  }

  // trừ 5 phút
  var runAt = new Date(maxDate.getTime() - 5 * 60 * 1000);

  // tạo trigger mới (1 lần)
  ScriptApp.newTrigger('RefreshAccessTokenToSheet')
    .timeBased()
    .at(runAt)
    .create();

  SpreadsheetApp.getUi().alert('Đã tạo trigger chạy lúc: ' + runAt);
}

function deleteRefreshTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'RefreshAccessTokenToSheet') {
      ScriptApp.deleteTrigger(t);
    }
  });
}

function clearAllTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    ScriptApp.deleteTrigger(t);
  });
  SpreadsheetApp.getUi().alert('Đã xóa toàn bộ triggers.');
}

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Shopee Token')
    .addItem('Refresh ngay', 'RefreshAccessTokenToSheet')
    .addItem('Tạo auto-trigger (5 phút trước hết hạn)', 'createAutoRefreshTrigger')
    .addItem('Xem các trigger hiện có', 'showCurrentTriggers')
    .addItem('Clear trigger (xóa tất cả)', 'clearAllTriggers')
    .addToUi();
}

function showCurrentTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  var msg = 'Danh sách triggers:\n';
  if (triggers.length === 0) {
    msg += 'Không có trigger nào.';
  } else {
    triggers.forEach(function(t, i) {
      msg += (i + 1) + '. func: ' + t.getHandlerFunction() + ', type: ' + t.getEventType();

      // Nếu là time-based trigger, cố gắng đọc thông tin thời điểm chạy tiếp theo
      var details = t.getTriggerSourceId ? t.getTriggerSourceId() : '';
      // Apps Script không expose trực tiếp "next run time", nên chỉ hiển thị được loại time-based
      if (t.getEventType() === ScriptApp.EventType.CLOCK) {
        msg += ' (time-based)';  // đánh dấu là trigger thời gian
      }
      msg += '\n';
    });
  }
  SpreadsheetApp.getUi().alert(msg);
}
