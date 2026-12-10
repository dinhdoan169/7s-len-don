/**
 * Apps Script nhận đơn từ ứng dụng "Lên đơn lẻ 7senses" và ghi vào Google Sheet.
 * Cài đặt: Tiện ích mở rộng → Apps Script → dán file này → Triển khai → Ứng dụng web
 * (Thực thi với: Tôi, Quyền truy cập: Bất kỳ ai) → copy URL /exec vào app.
 */
// Mỗi chi nhánh một tab: đơn HN vào tab "Hà Nội", đơn SG vào tab "Sài Gòn".
const SHEET_BY_BRANCH = { HN: 'Hà Nội', SG: 'Sài Gòn' };
const STATUSES = ['Đơn mới', 'Đã bọc', 'Đã ship'];
const HEADERS = ['Trạng thái', 'Mã đơn', 'Thời gian', 'Chi nhánh', 'Nhân viên', 'Sản phẩm', 'Phạm vi', 'SĐT', 'Địa chỉ',
  'Thông điệp ẩn', 'Thiệp', 'Vận chuyển', 'Tiền hàng (K)', 'Phí ship (K)', 'Tổng (K)',
  'Thanh toán', 'Thu COD 1 phần (K)', 'Ghi chú', 'Nội dung copy'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.test) return json({ ok: true, test: true });
    if (d.action === 'setStatus') return setStatus_(d);
    const name = SHEET_BY_BRANCH[d.branch];
    if (!name) return json({ ok: false, error: 'Chi nhánh không hợp lệ: ' + d.branch });
    const sh = getSheet_(name);
    // Chống ghi trùng khi app gửi lại (retry) cùng một mã đơn.
    const last = sh.getLastRow();
    if (last > 1) {
      const ids = sh.getRange(2, 2, last - 1, 1).getValues().flat();
      if (ids.indexOf(d.id) !== -1) return json({ ok: true, duplicate: true });
    }
    sh.appendRow([STATUSES[0], d.id, d.createdAt, d.branch, d.staff, d.productInfo, d.destination, "'" + (d.phone || ''), d.address,
      d.hiddenMessage, d.card, d.shipType, d.amount, d.shipFee, d.total,
      d.paymentType, d.paymentPartAmount, d.notes, d.text]);
    // Đảm bảo ô trạng thái của dòng mới luôn có danh sách chọn (kể cả khi vượt dòng 1000).
    sh.getRange(sh.getLastRow(), 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build());
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// GET ?action=list   → các đơn chưa "Đã ship" của cả 2 tab (dùng chung cho mọi máy).
// GET ?action=status → { maDon: trạng thái } (bản app cũ dùng).
const STATUS_LOOKBACK = 1000; // số dòng cuối mỗi tab được đọc
function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action !== 'status' && action !== 'list') return json({ ok: true, app: '7senses' });
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const statuses = {}, orders = [];
  Object.keys(SHEET_BY_BRANCH).forEach(function (b) {
    const sh = ss.getSheetByName(SHEET_BY_BRANCH[b]);
    if (!sh) return;
    const last = sh.getLastRow();
    if (last < 2) return;
    const start = Math.max(2, last - STATUS_LOOKBACK + 1);
    // Cột: A Trạng thái, B Mã đơn, C Thời gian, D Chi nhánh, F Sản phẩm, G Phạm vi, H SĐT, I Địa chỉ, S Nội dung copy
    sh.getRange(start, 1, last - start + 1, HEADERS.length).getDisplayValues().forEach(function (r) {
      if (!r[1]) return;
      statuses[r[1]] = r[0];
      if (r[0] === STATUSES[2]) return;
      orders.push({ status: r[0], id: r[1], createdAt: r[2], branch: r[3] || b,
        text: r[18] || [r[5], r[6], r[7], r[8]].filter(String).join('\n') });
    });
  });
  return action === 'list' ? json({ ok: true, orders: orders }) : json({ ok: true, statuses: statuses });
}

// Đổi trạng thái 1 đơn theo mã đơn (cột B) → ghi vào cột A.
function setStatus_(d) {
  if (STATUSES.indexOf(d.status) === -1) return json({ ok: false, error: 'Trạng thái không hợp lệ: ' + d.status });
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const names = d.branch && SHEET_BY_BRANCH[d.branch] ? [SHEET_BY_BRANCH[d.branch]]
    : Object.keys(SHEET_BY_BRANCH).map(function (b) { return SHEET_BY_BRANCH[b]; });
  for (let i = 0; i < names.length; i++) {
    const sh = ss.getSheetByName(names[i]);
    if (!sh || sh.getLastRow() < 2) continue;
    const ids = sh.getRange(2, 2, sh.getLastRow() - 1, 1).getDisplayValues().flat();
    const idx = ids.indexOf(String(d.id));
    if (idx !== -1) { sh.getRange(idx + 2, 1).setValue(d.status); return json({ ok: true }); }
  }
  return json({ ok: false, error: 'Không tìm thấy đơn ' + d.id });
}

function getSheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#f2f2f7');
  }
  return sh;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
