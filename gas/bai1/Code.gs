// ============================================================
// BÀI 1: AI Chatbot Lead Collection — Google Apps Script
// Hướng dẫn deploy:
//   1. Mở script.google.com → New project
//   2. Paste toàn bộ nội dung file này vào Code.gs
//   3. Thay SPREADSHEET_ID và SALES_EMAIL bên dưới
//   4. Deploy → New deployment → Web App
//      Execute as: Me | Who has access: Anyone
//   5. Copy URL → paste vào GAS_BACKEND_URL trong index.html
// ============================================================

var SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID'; // Thay bằng ID của Google Sheets
var SALES_EMAIL    = 'YOUR_SALES_EMAIL@gmail.com'; // Email nhận cảnh báo khách "hot"
var SHEET_NAME     = 'Leads';

// ─── Entry points ────────────────────────────────────────────

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var result = saveLead(data);
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService.createTextOutput('OVN Lead API is running.');
}

// ─── Core logic ──────────────────────────────────────────────

function saveLead(data) {
  var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);

  // Tạo sheet Leads nếu chưa có
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  // Tạo header nếu sheet còn trống
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'Thời gian', 'Tên', 'SĐT', 'Email',
      'Nguồn', 'Session ID', 'Lịch sử Chat',
      'Quan tâm', 'Mức độ'
    ]);
    sheet.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#4a90d9').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }

  var sessionId = (data.sessionId || '').toString().trim();
  var timestamp = new Date();

  // Cập nhật gộp nếu cùng Session ID
  if (sessionId) {
    var allData = sheet.getDataRange().getValues();
    for (var i = 1; i < allData.length; i++) {
      if (allData[i][5].toString() === sessionId) {
        sheet.getRange(i + 1, 1, 1, 9).setValues([[
          timestamp,
          data.name        || allData[i][1],
          data.phone       || allData[i][2],
          data.email       || allData[i][3],
          data.source      || allData[i][4],
          sessionId,
          data.chatHistory || allData[i][6],
          data.interest    || allData[i][7],
          data.intent_level|| allData[i][8]
        ]]);

        if (data.intent_level === 'hot') sendHotLeadAlert(data, timestamp);
        return { success: true, action: 'updated', sessionId: sessionId };
      }
    }
  }

  // Thêm dòng mới
  sheet.appendRow([
    timestamp,
    data.name         || '',
    data.phone        || '',
    data.email        || '',
    data.source       || 'OVN Landing Page',
    sessionId,
    data.chatHistory  || '',
    data.interest     || '',
    data.intent_level || ''
  ]);

  // Tô màu dòng "hot"
  if (data.intent_level === 'hot') {
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, 1, 1, 9).setBackground('#ffe0e0');
    sendHotLeadAlert(data, timestamp);
  } else if (data.intent_level === 'warm') {
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, 1, 1, 9).setBackground('#fff9e0');
  }

  return { success: true, action: 'created', sessionId: sessionId };
}

function sendHotLeadAlert(data, timestamp) {
  try {
    var subject = '📢 KHÁCH HÀNG NÓNG - CẦN LIÊN HỆ NGAY!';
    var body =
      '📢 KHÁCH HÀNG NÓNG - CẦN LIÊN HỆ NGAY!\n\n' +
      'Tên: '        + (data.name      || 'Chưa rõ') + '\n' +
      'SĐT: '        + (data.phone     || 'Chưa rõ') + '\n' +
      'Email: '      + (data.email     || 'Chưa rõ') + '\n' +
      'Quan tâm: '   + (data.interest  || 'Chưa rõ') + '\n' +
      'Thời gian: '  + timestamp                      + '\n\n' +
      'Vui lòng liên hệ khách hàng này trong vòng 30 phút!';

    MailApp.sendEmail(SALES_EMAIL, subject, body);
  } catch (err) {
    Logger.log('Lỗi gửi email: ' + err.message);
  }
}
