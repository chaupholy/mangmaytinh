/**
 * Google Apps Script — Nhận kết quả Bài Kiểm Tra Thường Xuyên (40 câu / 45 phút)
 * từ website Mạng Máy Tính (index.html) và tự động tạo/ghi vào từng sheet theo Mã lớp.
 *
 * HƯỚNG DẪN CÀI ĐẶT / CẬP NHẬT NHANH (2 PHÚT):
 * 1. Mở file Google Sheets lưu điểm (ví dụ: "Ket qua KTTX Mang May Tinh").
 * 2. Chọn menu: Tiện ích mở rộng (Extensions) -> Apps Script.
 * 3. Xóa mã mặc định/cũ, dán toàn bộ nội dung file này vào và nhấn Lưu (Ctrl+S).
 * 4. Nếu triển khai LẦN ĐẦU:
 *    - Nhấn "Triển khai" (Deploy) -> "Tùy chọn triển khai mới" (New deployment):
 *      + Loại (Select type): Ứng dụng web (Web app)
 *      + Thực thi với tư cách (Execute as): Tôi (Me)
 *      + Ai có quyền truy cập (Who has access): Bất kỳ ai (Anyone)
 *    - Nhấn "Triển khai" (Deploy), cấp quyền truy cập và sao chép URL (/exec)
 *      dán vào hằng số GOOGLE_SHEET_WEBAPP_URL trong file index.html.
 * 5. Nếu CẬP NHẬT trên bản triển khai đã có (giữ nguyên URL cũ):
 *    - Nhấn "Triển khai" (Deploy) -> "Quản lý các bản triển khai" (Manage deployments)
 *    - Chọn biểu tượng chỉnh sửa (cây bút) -> Phiên bản: "Phiên bản mới" (New version) -> "Triển khai" (Deploy).
 */

const DEFAULT_SHEET_NAME = 'ChuaPhanLop';
const HEADERS = [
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

/**
 * Chuẩn hóa mã lớp thành tên sheet hợp lệ trong Google Sheets:
 * - Bỏ tiền tố "Lớp" / "Lop" nếu học sinh nhập thừa
 * - Bỏ khoảng trắng và chuyển chữ IN HOA (vd: "thu1 k18" -> "THU1K18")
 * - Loại bỏ các ký tự Google Sheets cấm trong tên sheet: : \ / ? * [ ]
 */
function normalizeClassSheetName_(rawClass) {
  let name = String(rawClass || '')
    .trim()
    .replace(/^(lớp|lop)\s*[:\-]?\s*/i, '')
    .replace(/\s+/g, '')
    .replace(/[:\\/?*\[\]]+/g, '-')
    .replace(/^'+|'+$/g, '')
    .toUpperCase();

  if (!name) {
    return DEFAULT_SHEET_NAME;
  }
  if (name.length > 100) {
    name = name.slice(0, 100);
  }
  return name;
}

function initSheetHeader_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#074f66');
    headerRange.setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
}

function getOrCreateClassSheet_(rawClass) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetName = normalizeClassSheetName_(rawClass);
  const targetLower = targetName.toLowerCase();

  // Tìm sheet lớp đã tồn tại (không phân biệt hoa/thường để tránh lỗi trùng tên)
  const sheets = ss.getSheets();
  let sheet = null;
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().trim().toLowerCase() === targetLower) {
      sheet = sheets[i];
      break;
    }
  }

  if (!sheet) {
    // Nếu file mới chỉ có 1 sheet trống mặc định (Sheet1 / Trang tính1), đổi tên luôn thành mã lớp đầu tiên
    if (
      sheets.length === 1 &&
      sheets[0].getLastRow() === 0 &&
      /^(sheet\s*1|trang tính\s*1)$/i.test(sheets[0].getName().trim())
    ) {
      sheet = sheets[0];
      sheet.setName(targetName);
    } else {
      sheet = ss.insertSheet(targetName);
    }
  }

  initSheetHeader_(sheet);
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const rawClass = String(data.studentClass || '').trim();
    const sheet = getOrCreateClassSheet_(rawClass);
    const classCode = rawClass ? sheet.getName() : '';
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');

    const rowData = [
      data.submittedAt || nowStr,
      String(data.studentName || '').trim(),
      classCode,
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
      .createTextOutput(JSON.stringify({
        ok: true,
        sheet: sheet.getName(),
        row: lastRow
      }))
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
      mode: 'per-class-sheet',
      message: 'Web App đang hoạt động và tự động ghi kết quả vào từng sheet theo mã lớp.'
    }))
    .setMimeType(ContentService.MimeType.JSON);
}
