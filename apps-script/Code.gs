/**
 * Apps Script nhận đơn từ ứng dụng "Lên đơn lẻ 7senses" và ghi vào Google Sheet.
 * Cài đặt: Tiện ích mở rộng → Apps Script → dán file này → Triển khai → Ứng dụng web
 * (Thực thi với: Tôi, Quyền truy cập: Bất kỳ ai) → copy URL /exec vào app.
 *
 * Các cột được tìm THEO TÊN TIÊU ĐỀ ở dòng 1, nên có thể kéo / sắp xếp lại thứ tự cột trên Sheet
 * thoải mái — chỉ cần giữ nguyên tên tiêu đề.
 */
// Mỗi chi nhánh một tab: đơn HN vào tab "Hà Nội", đơn SG vào tab "Sài Gòn".
const SHEET_BY_BRANCH = { HN: 'Hà Nội', SG: 'Sài Gòn' };
const STATUSES = ['Đơn mới', 'Đã bọc', 'Đã ship'];
const BILLS = ['Chưa bill', 'Đã bill'];
// Thứ tự cột khi tạo tab mới (tab đã có thì đọc theo tên tiêu đề, không phụ thuộc thứ tự).
const HEADERS = ['Trạng thái', 'Mã đơn', 'Bill', 'Thời gian', 'Chi nhánh', 'Nhân viên', 'Sản phẩm', 'Phạm vi', 'SĐT', 'Địa chỉ',
  'Thông điệp ẩn', 'Thiệp', 'Vận chuyển', 'Tiền hàng (K)', 'Phí ship (K)', 'Tổng (K)',
  'Thanh toán', 'Thu COD 1 phần (K)', 'Ghi chú', 'Nội dung copy', 'ID hệ thống', 'Thời gian ship', 'Ngày giao', 'Ghi chú xử lý'];
const H = {
  status: 'Trạng thái', code: 'Mã đơn', bill: 'Bill', createdAt: 'Thời gian', branch: 'Chi nhánh', staff: 'Nhân viên',
  productInfo: 'Sản phẩm', destination: 'Phạm vi', phone: 'SĐT', address: 'Địa chỉ', hiddenMessage: 'Thông điệp ẩn',
  card: 'Thiệp', shipType: 'Vận chuyển', amount: 'Tiền hàng (K)', shipFee: 'Phí ship (K)', total: 'Tổng (K)',
  paymentType: 'Thanh toán', paymentPartAmount: 'Thu COD 1 phần (K)', notes: 'Ghi chú', text: 'Nội dung copy',
  id: 'ID hệ thống', shippedAt: 'Thời gian ship', deliveryDate: 'Ngày giao', procNote: 'Ghi chú xử lý'
};
const TZ = 'Asia/Ho_Chi_Minh';
// Mật khẩu app: mọi yêu cầu từ app phải kèm đúng mật khẩu này. Để trống '' = không khoá.
// (Mật khẩu thật chỉ dán khi triển khai, không lưu lên GitHub.)
const APP_PASSWORD = '';
function authed_(k) { return !APP_PASSWORD || String(k || '') === APP_PASSWORD; }
const DENIED = { ok: false, auth: false, error: 'Sai mật khẩu' };
const MAX_CODE = 99; // HN1 → HN99 rồi quay lại HN1 (SG tương tự), đếm riêng từng chi nhánh

// Vị trí cột (tính từ 1) theo tên tiêu đề. Thiếu cột nào thì tự thêm vào cuối.
function cols_(sh) {
  const width = Math.max(sh.getLastColumn(), 1);
  const head = sh.getRange(1, 1, 1, width).getDisplayValues()[0].map(function (s) { return String(s).trim(); });
  const c = {};
  Object.keys(H).forEach(function (k) {
    let i = head.indexOf(H[k]);
    if (i === -1) { head.push(H[k]); i = head.length - 1; sh.getRange(1, i + 1).setValue(H[k]).setFontWeight('bold'); }
    c[k] = i + 1;
  });
  c.width = head.length;
  return c;
}

// Mã tiếp theo = số của dòng cuối có mã "HN5"/"SG5" (hoặc mã cũ "Đơn 5") + 1, quá 99 thì về 1.
function nextCode_(sh, c, branch) {
  const last = sh.getLastRow();
  if (last >= 2) {
    const codes = sh.getRange(2, c.code, last - 1, 1).getDisplayValues().flat();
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
// Ghi / xoá "Thời gian ship" theo trạng thái của dòng. Trả về thời gian ship dạng chữ (hoặc '').
function markShip_(sh, c, row, status) {
  const cell = sh.getRange(row, c.shippedAt);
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
  if (!isBranch || e.range.getLastRow() < 2) return;
  const c = cols_(sh);
  if (e.range.getColumn() > c.status || e.range.getLastColumn() < c.status) return;
  for (let r = Math.max(2, e.range.getRow()); r <= e.range.getLastRow(); r++) markShip_(sh, c, r, sh.getRange(r, c.status).getDisplayValue());
}

// Tìm dòng theo ID hệ thống; dòng cũ chưa có ID thì so với Mã đơn.
function findRow_(sh, c, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const rows = sh.getRange(2, 1, last - 1, c.width).getDisplayValues();
  for (let i = 0; i < rows.length; i++) {
    const rid = rows[i][c.id - 1];
    if (rid === String(id) || (!rid && rows[i][c.code - 1] === String(id))) return i + 2;
  }
  return -1;
}
function branchSheet_(branch) {
  const name = SHEET_BY_BRANCH[branch];
  return name ? SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name) : null;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (!authed_(d.key)) return json(DENIED);
    if (d.test) return json({ ok: true, test: true });
    if (d.action === 'setStatus') return setStatus_(d);
    if (d.action === 'update') return updateOrder_(d);
    if (d.action === 'delete') return deleteOrder_(d);
    if (d.action === 'setBill') return setBill_(d);
    if (d.action === 'setNote') return setNote_(d);
    const name = SHEET_BY_BRANCH[d.branch];
    if (!name) return json({ ok: false, error: 'Chi nhánh không hợp lệ: ' + d.branch });
    const sh = getSheet_(name), c = cols_(sh);
    // Chống ghi trùng khi app gửi lại (retry) cùng một đơn.
    const dup = findRow_(sh, c, d.id);
    if (dup !== -1) return json({ ok: true, duplicate: true, code: sh.getRange(dup, c.code).getDisplayValue() });
    const code = nextCode_(sh, c, d.branch);
    const vals = {
      status: STATUSES[0], code: code, bill: BILLS[0], createdAt: d.createdAt, branch: d.branch, staff: d.staff,
      productInfo: d.productInfo, destination: d.destination, phone: "'" + (d.phone || ''), address: d.address,
      hiddenMessage: d.hiddenMessage, card: d.card, shipType: d.shipType, amount: d.amount, shipFee: d.shipFee, total: d.total,
      paymentType: d.paymentType, paymentPartAmount: d.paymentPartAmount, notes: d.notes, text: withCode_(d.text, code),
      id: d.id, shippedAt: '', deliveryDate: d.deliveryDate ? "'" + d.deliveryDate : ''
    };
    const row = new Array(c.width).fill('');
    Object.keys(vals).forEach(function (k) { row[c[k] - 1] = vals[k] == null ? '' : vals[k]; });
    sh.appendRow(row);
    const r = sh.getLastRow();
    // Đảm bảo ô trạng thái / bill của dòng mới luôn có danh sách chọn.
    sh.getRange(r, c.status).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build());
    sh.getRange(r, c.bill).setDataValidation(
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
  if (action !== 'status' && action !== 'list' && action !== 'shipped') return json({ ok: true, app: '7senses' });
  if (!authed_(e.parameter.key)) return json(DENIED);
  if (action === 'shipped') return shippedList_(e.parameter);
  const statuses = {}, orders = [];
  const today = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy');
  eachOrder_(STATUS_LOOKBACK, function (o) {
    statuses[o.id] = o.status;
    if (o.status === STATUSES[2] && o.shippedAt.slice(-10) !== today) return; // đã ship từ hôm trước → không trả về
    orders.push(o);
  });
  return action === 'list' ? json({ ok: true, orders: orders }) : json({ ok: true, statuses: statuses });
}

// Đọc từng đơn ở cả 2 tab (lookback: số dòng cuối mỗi tab; 0 = toàn bộ).
function eachOrder_(lookback, fn) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEET_BY_BRANCH).forEach(function (b) {
    const sh = ss.getSheetByName(SHEET_BY_BRANCH[b]);
    if (!sh) return;
    const last = sh.getLastRow();
    if (last < 2) return;
    const c = cols_(sh);
    const start = lookback ? Math.max(2, last - lookback + 1) : 2;
    const range = sh.getRange(start, 1, last - start + 1, c.width);
    const raw = range.getValues();
    range.getDisplayValues().forEach(function (r, i) {
      const v = raw[i], g = function (k) { return r[c[k] - 1]; }, gv = function (k) { return v[c[k] - 1]; };
      const id = g('id') || g('code');
      if (!id) return;
      fn({ status: g('status'), id: id, shippedAt: gv('shippedAt') instanceof Date ? fmtTime_(gv('shippedAt')) : '',
        bill: g('bill') || BILLS[0], note: g('procNote'), code: g('code'), createdAt: g('createdAt'), branch: g('branch') || b,
        text: g('text') || [g('productInfo'), g('destination'), g('phone'), g('address')].filter(String).join('\n'),
        // các trường để app điền sẵn khi bấm "Sửa"
        f: { productInfo: g('productInfo'), destination: g('destination'), phone: g('phone'), address: g('address'),
             hiddenMessage: g('hiddenMessage'), card: g('card'), shipType: g('shipType'), amount: gv('amount'),
             shipFee: gv('shipFee'), paymentType: g('paymentType'), paymentPartAmount: gv('paymentPartAmount'), notes: g('notes'),
             deliveryDate: g('deliveryDate') } });
    });
  });
}

// Đơn đã ship trong khoảng ngày ?from=dd/MM/yyyy&to=dd/MM/yyyy (theo cột "Thời gian ship").
function shippedList_(p) {
  const key = function (s) { const m = String(s || '').match(/(\d{2})\/(\d{2})\/(\d{4})/); return m ? m[3] + m[2] + m[1] : ''; };
  const today = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy');
  const from = key(p.from || p.date || today), to = key(p.to || p.date || p.from || today);
  const orders = [];
  eachOrder_(0, function (o) {
    if (o.status !== STATUSES[2] || !o.shippedAt) return;
    const k = key(o.shippedAt);
    if (k >= from && k <= to) orders.push(o);
  });
  return json({ ok: true, shipped: true, orders: orders });
}

// Đổi trạng thái 1 đơn → ghi vào cột Trạng thái (và Thời gian ship).
function setStatus_(d) {
  if (STATUSES.indexOf(d.status) === -1) return json({ ok: false, error: 'Trạng thái không hợp lệ: ' + d.status });
  const branches = d.branch && SHEET_BY_BRANCH[d.branch] ? [d.branch] : Object.keys(SHEET_BY_BRANCH);
  for (let i = 0; i < branches.length; i++) {
    const sh = branchSheet_(branches[i]);
    if (!sh) continue;
    const c = cols_(sh), row = findRow_(sh, c, d.id);
    if (row !== -1) {
      sh.getRange(row, c.status).setValue(d.status);
      return json({ ok: true, shippedAt: markShip_(sh, c, row, d.status) });
    }
  }
  return json({ ok: false, error: 'Không tìm thấy đơn ' + d.id });
}

// Sửa đơn: ghi đè nội dung đơn của đúng dòng, giữ nguyên trạng thái, mã đơn, bill, thời gian.
function updateOrder_(d) {
  const sh = branchSheet_(d.branch);
  const c = sh ? cols_(sh) : null, row = sh ? findRow_(sh, c, d.id) : -1;
  if (row === -1) return json({ ok: false, error: 'Không tìm thấy đơn để sửa' });
  const code = sh.getRange(row, c.code).getDisplayValue();
  const vals = {
    productInfo: d.productInfo, destination: d.destination, phone: "'" + (d.phone || ''), address: d.address,
    hiddenMessage: d.hiddenMessage, card: d.card, shipType: d.shipType, amount: d.amount, shipFee: d.shipFee, total: d.total,
    paymentType: d.paymentType, paymentPartAmount: d.paymentPartAmount, notes: d.notes, text: withCode_(d.text, code),
    deliveryDate: d.deliveryDate ? "'" + d.deliveryDate : ''
  };
  Object.keys(vals).forEach(function (k) { sh.getRange(row, c[k]).setValue(vals[k] == null ? '' : vals[k]); });
  return json({ ok: true, code: code });
}

// Đổi Chưa bill / Đã bill.
function setBill_(d) {
  if (BILLS.indexOf(d.bill) === -1) return json({ ok: false, error: 'Giá trị bill không hợp lệ: ' + d.bill });
  const sh = branchSheet_(d.branch);
  const c = sh ? cols_(sh) : null, row = sh ? findRow_(sh, c, d.id) : -1;
  if (row === -1) return json({ ok: false, error: 'Không tìm thấy đơn ' + d.id });
  sh.getRange(row, c.bill).setValue(d.bill);
  return json({ ok: true, bill: d.bill });
}

// Ghi chú của người xử lý đơn (cột "Ghi chú xử lý"); note rỗng = xoá ghi chú.
function setNote_(d) {
  const sh = branchSheet_(d.branch);
  const c = sh ? cols_(sh) : null, row = sh ? findRow_(sh, c, d.id) : -1;
  if (row === -1) return json({ ok: false, error: 'Không tìm thấy đơn ' + d.id });
  const note = String(d.note || '').slice(0, 500);
  sh.getRange(row, c.procNote).setValue(note);
  return json({ ok: true, note: note });
}

// Xoá đơn: xoá hẳn dòng của đơn trên tab chi nhánh.
function deleteOrder_(d) {
  const sh = branchSheet_(d.branch);
  const row = sh ? findRow_(sh, cols_(sh), d.id) : -1;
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
