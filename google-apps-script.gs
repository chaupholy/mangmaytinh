/**
 * Google Apps Script — Nhận kết quả Bài Kiểm Tra Thường Xuyên (40 câu / 45 phút)
 * từ website Ôn tập Mạng Máy Tính (index.html) và ghi tự động vào Google Sheets.
 *
 * HƯỚNG DẪN CÀI ĐẶT NHANH (2 PHÚT):
 * 1. Tạo một file Google Sheets mới (ví dụ: "Ket qua KTTX Mang May Tinh").
 * 2. Chọn menu: Tiện ích mở rộng (Extensions) -> Apps Script.
 * 3. Xóa mã mặc định, dán toàn bộ nội dung file này vào và nhấn Lưu (Ctrl+S).
 * 4. Nhấn nút "Triển khai" (Deploy) -> "Tùy chọn triển khai mới" (New deployment):
 *    - Loại (Select type): Ứng dụng web (Web app)
 *    - Thực thi với tư cách (Execute as): Tôi (Me)
 *    - Ai có quyền truy cập (Who has access): Bất kỳ ai (Anyone)
 * 5. Nhấn "Triển khai" (Deploy), cấp quyền truy cập cho tài khoản Google của bạn.
 * 6. Sao chép "URL ứng dụng web" (dạng https://script.google.com/macros/s/.../exec)
 *    và dán vào hằng số GOOGLE_SHEET_WEBAPP_URL trong file index.html.
 */

const SHEET_NAME = 'KetQua_KTTX';

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    const headers = [
      'Thời gian nộp',
      'Họ và tên',
      'Lớp',
      'Số câu đúng',
      'Tổng số câu',
      'Điểm (/10)',
      'Tỉ lệ (%)',
      'Xếp loại',
      'Thời gian làm bài',
      'Số câu đã chọn',
      'Mã đề',
      'Lý do nộp'
    ];
    sheet.appendRow(headers);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#074f66');
    headerRange.setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const sheet = getOrCreateSheet_();
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');

    const rowData = [
      data.submittedAt || nowStr,
      String(data.studentName || '').trim(),
      String(data.studentClass || '').trim(),
      Number(data.correctCount || 0),
      Number(data.totalQuestions || 40),
      Number(data.score10 || 0),
      Number(data.percent || 0),
      String(data.grade || ''),
      String(data.durationText || ''),
      Number(data.answeredCount || 0),
      String(data.examCode || ''),
      String(data.submitReason || 'Học sinh nộp bài')
    ];

    sheet.appendRow(rowData);
    const lastRow = sheet.getLastRow();

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, row: lastRow }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({
      ok: true,
      service: 'KetQua_KTTX_MangMayTinh',
      message: 'Web App đang hoạt động và sẵn sàng nhận kết quả kiểm tra.'
    }))
    .setMimeType(ContentService.MimeType.JSON);
}
