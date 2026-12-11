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
  'Thanh toán', 'Thu COD 1 phần (K)', 'Ghi chú', 'Nội dung copy', 'ID hệ thống', 'Thời gian ship', 'Bill'];
const BILLS = ['Chưa bill', 'Đã bill'];
// Cột (tính từ 1): A Trạng thái, B Mã đơn ("HN5"/"SG5"), S Nội dung copy, T ID hệ thống (mã duy nhất do app tạo),
// U Thời gian ship, V Bill (Chưa bill / Đã bill).
const COL_CODE = 2, COL_TEXT = 19, COL_ID = 20, COL_SHIP = 21, COL_BILL = 22;
const TZ = 'Asia/Ho_Chi_Minh';
const MAX_CODE = 99; // HN1 → HN99 rồi quay lại HN1 (SG tương tự), đếm riêng từng chi nhánh

// Mã tiếp theo = số của dòng cuối có mã "HN5"/"SG5" (hoặc mã cũ "Đơn 5") + 1, quá 99 thì về 1.
function nextCode_(sh, branch) {
  const last = sh.getLastRow();
  if (last >= 2) {
    const codes = sh.getRange(2, COL_CODE, last - 1, 1).getDisplayValues().flat();
    for (let i = codes.length - 1; i >= 0; i--) {
      const m = String(codes[i]).match(/^(?:HN|SG)(\d+)$|^Đơn (\d+)$/);
      if (m) return branch + (Number(m[1] || m[2]) % MAX_CODE + 1);
    }
  }
  return branch + '1';
}
// Chèn mã vào dòng đầu nội dung copy: "🟢 ĐƠN SG – ..." → "🟢 SG5 – ..." (mã cũ "Đơn 5" → "🟢 Đơn 5 SG – ...")
function withCode_(text, code) {
  return String(text || '').replace(/^(\S+) ĐƠN (HN|SG)/, /^Đơn/.test(code) ? '$1 ' + code + ' $2' : '$1 ' + code);
}
// Ghi / xoá "Thời gian ship" (cột U) theo trạng thái của dòng. Trả về thời gian ship dạng chữ (hoặc '').
function markShip_(sh, row, status) {
  const cell = sh.getRange(row, COL_SHIP);
  if (status !== STATUSES[2]) { cell.clearContent(); return ''; }
  if (cell.getValue() instanceof Date) return fmtTime_(cell.getValue());
  const now = new Date();
  cell.setValue(now).setNumberFormat('HH:mm dd/MM/yyyy');
  return fmtTime_(now);
}
function fmtTime_(d) { return Utilities.formatDate(d, TZ, 'HH:mm:ss dd/MM/yyyy'); }

// Nhân viên đổi trạng thái trực tiếp trên Sheet → tự ghi "Thời gian ship".
function onEdit(e) {
  const sh = e.range.getSheet();
  const isBranch = Object.keys(SHEET_BY_BRANCH).some(function (b) { return SHEET_BY_BRANCH[b] === sh.getName(); });
  if (!isBranch || e.range.getColumn() > 1 || e.range.getLastColumn() < 1) return;
  if (sh.getRange(1, COL_SHIP).getValue() !== HEADERS[COL_SHIP - 1]) sh.getRange(1, COL_SHIP).setValue(HEADERS[COL_SHIP - 1]);
  for (let r = Math.max(2, e.range.getRow()); r <= e.range.getLastRow(); r++) markShip_(sh, r, sh.getRange(r, 1).getDisplayValue());
}

// Tìm dòng theo ID hệ thống (cột T); dòng cũ chưa có cột T thì so với cột B.
function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const rows = sh.getRange(2, 1, last - 1, COL_ID).getDisplayValues();
  for (let i = 0; i < rows.length; i++) {
    if (rows[i][COL_ID - 1] === String(id) || (!rows[i][COL_ID - 1] && rows[i][COL_CODE - 1] === String(id))) return i + 2;
  }
  return -1;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.test) return json({ ok: true, test: true });
    if (d.action === 'setStatus') return setStatus_(d);
    if (d.action === 'update') return updateOrder_(d);
    if (d.action === 'delete') return deleteOrder_(d);
    if (d.action === 'setBill') return setBill_(d);
    const name = SHEET_BY_BRANCH[d.branch];
    if (!name) return json({ ok: false, error: 'Chi nhánh không hợp lệ: ' + d.branch });
    const sh = getSheet_(name);
    // Chống ghi trùng khi app gửi lại (retry) cùng một đơn.
    const dup = findRow_(sh, d.id);
    if (dup !== -1) return json({ ok: true, duplicate: true, code: sh.getRange(dup, COL_CODE).getDisplayValue() });
    const code = nextCode_(sh, d.branch);
    sh.appendRow([STATUSES[0], code, d.createdAt, d.branch, d.staff, d.productInfo, d.destination, "'" + (d.phone || ''), d.address,
      d.hiddenMessage, d.card, d.shipType, d.amount, d.shipFee, d.total,
      d.paymentType, d.paymentPartAmount, d.notes, withCode_(d.text, code), d.id, '', BILLS[0]]);
    // Đảm bảo ô trạng thái của dòng mới luôn có danh sách chọn (kể cả khi vượt dòng 1000).
    sh.getRange(sh.getLastRow(), 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build());
    sh.getRange(sh.getLastRow(), COL_BILL).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(BILLS, true).setAllowInvalid(false).build());
    return json({ ok: true, code: code });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// GET ?action=list   → các đơn chưa "Đã ship" + đơn "Đã ship" trong hôm nay, của cả 2 tab (dùng chung cho mọi máy).
// GET ?action=status → { maDon: trạng thái } (bản app cũ dùng).
const STATUS_LOOKBACK = 1000; // số dòng cuối mỗi tab được đọc
function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action !== 'status' && action !== 'list') return json({ ok: true, app: '7senses' });
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const statuses = {}, orders = [];
  const today = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy');
  Object.keys(SHEET_BY_BRANCH).forEach(function (b) {
    const sh = ss.getSheetByName(SHEET_BY_BRANCH[b]);
    if (!sh) return;
    const last = sh.getLastRow();
    if (last < 2) return;
    const start = Math.max(2, last - STATUS_LOOKBACK + 1);
    const range = sh.getRange(start, 1, last - start + 1, HEADERS.length);
    const raw = range.getValues();
    range.getDisplayValues().forEach(function (r, i) {
      const v = raw[i];
      const id = r[COL_ID - 1] || r[COL_CODE - 1];
      if (!id) return;
      statuses[id] = r[0];
      const shipped = v[COL_SHIP - 1] instanceof Date ? fmtTime_(v[COL_SHIP - 1]) : '';
      if (r[0] === STATUSES[2] && shipped.slice(-10) !== today) return; // đã ship từ hôm trước → không trả về
      orders.push({ status: r[0], id: id, shippedAt: shipped, bill: r[COL_BILL - 1] || BILLS[0], code: r[COL_CODE - 1], createdAt: r[2], branch: r[3] || b,
        text: r[COL_TEXT - 1] || [r[5], r[6], r[7], r[8]].filter(String).join('\n'),
        // các trường để app điền sẵn khi bấm "Sửa"
        f: { productInfo: r[5], destination: r[6], phone: r[7], address: r[8], hiddenMessage: r[9], card: r[10],
             shipType: r[11], amount: v[12], shipFee: v[13], paymentType: r[15], paymentPartAmount: v[16], notes: r[17] } });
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
    if (!sh) continue;
    const row = findRow_(sh, d.id);
    if (row !== -1) {
      sh.getRange(row, 1).setValue(d.status);
      if (sh.getRange(1, COL_SHIP).getValue() !== HEADERS[COL_SHIP - 1]) sh.getRange(1, COL_SHIP).setValue(HEADERS[COL_SHIP - 1]);
      return json({ ok: true, shippedAt: markShip_(sh, row, d.status) });
    }
  }
  return json({ ok: false, error: 'Không tìm thấy đơn ' + d.id });
}

// Sửa đơn: ghi đè các cột F → S (Sản phẩm … Nội dung copy) của đúng dòng, giữ nguyên trạng thái, số đơn, thời gian.
function updateOrder_(d) {
  const name = SHEET_BY_BRANCH[d.branch];
  const sh = name && SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  const row = sh ? findRow_(sh, d.id) : -1;
  if (row === -1) return json({ ok: false, error: 'Không tìm thấy đơn để sửa' });
  const code = sh.getRange(row, COL_CODE).getDisplayValue();
  sh.getRange(row, 6, 1, COL_TEXT - 5).setValues([[d.productInfo, d.destination, "'" + (d.phone || ''), d.address,
    d.hiddenMessage, d.card, d.shipType, d.amount, d.shipFee, d.total,
    d.paymentType, d.paymentPartAmount, d.notes, withCode_(d.text, code)]]);
  return json({ ok: true, code: code });
}

// Đổi Chưa bill / Đã bill (cột V).
function setBill_(d) {
  if (BILLS.indexOf(d.bill) === -1) return json({ ok: false, error: 'Giá trị bill không hợp lệ: ' + d.bill });
  const name = SHEET_BY_BRANCH[d.branch];
  const sh = name && SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  const row = sh ? findRow_(sh, d.id) : -1;
  if (row === -1) return json({ ok: false, error: 'Không tìm thấy đơn ' + d.id });
  if (sh.getRange(1, COL_BILL).getValue() !== HEADERS[COL_BILL - 1]) sh.getRange(1, COL_BILL).setValue(HEADERS[COL_BILL - 1]);
  sh.getRange(row, COL_BILL).setValue(d.bill);
  return json({ ok: true, bill: d.bill });
}

// Xoá đơn: xoá hẳn dòng của đơn trên tab chi nhánh.
function deleteOrder_(d) {
  const name = SHEET_BY_BRANCH[d.branch];
  const sh = name && SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  const row = sh ? findRow_(sh, d.id) : -1;
  if (row === -1) return json({ ok: false, error: 'Không tìm thấy đơn để xoá' });
  sh.deleteRow(row);
  return json({ ok: true, deleted: true });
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
