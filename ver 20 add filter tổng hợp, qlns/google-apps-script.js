// ================================================================
//  IT Asset Manager — Google Apps Script Backend
//  Phiên bản: 2.4  (auto-fix sai header, robust column mapping, thêm thuongHieu/modelSerial/nguyenGia)
// ================================================================
//
//  HƯỚNG DẪN CÀI ĐẶT:
//  1. Extensions > Apps Script > xóa code cũ > dán code này vào
//  2. Save (Ctrl+S)
//  3. Deploy > Manage deployments > chọn deployment cũ > Edit > New version > Deploy
//
//  Phiên bản này tự động phát hiện và sửa tab 'employees' nếu
//  bị tạo nhầm cột (không cần xóa tab tay nữa).
// ================================================================

const ASSET_COLS = [
  'id', 'type', 'itemId', 'createdAt',
  'userName', 'pcName', 'tenThietBi', 'description',
  'boPhan', 'loai', 'ngayMua', 'baoHanh',
  'congTy', 'trangThai', 'ghiChu',
  'thuongHieu', 'modelSerial', 'nguyenGia'
];

const HIST_COLS = [
  'id', 'assetId', 'itemId', 'assetName', 'assetType',
  'fromUser', 'toUser', 'fromDept', 'toDept',
  'action', 'date', 'notes', 'employeeId', 'createdAt'
];

const EMP_COLS = [
  'id', 'name', 'email', 'boPhan', 'chucVu',
  'trangThai', 'ngayVao', 'ngayNghi', 'ghiChu', 'createdAt'
];

// ── Entry point ──────────────────────────────────────────────
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // Nếu có tham số ?d=... thì đây là thao tác ghi
    if (e.parameter && e.parameter.d) {
      const req = JSON.parse(decodeURIComponent(e.parameter.d));
      handleWrite(ss, req);
      return respond({ ok: true });
    }

    // Không có tham số → trả về toàn bộ dữ liệu
    return respond({
      ok:        true,
      assets:    readSheet(ss, 'assets',    ASSET_COLS),
      history:   readSheet(ss, 'history',   HIST_COLS),
      employees: readSheet(ss, 'employees', EMP_COLS),
    });

  } catch (err) {
    return respond({ ok: false, error: err.toString() });
  }
}

// ── Xử lý ghi (add / update / delete) ───────────────────────
function handleWrite(ss, req) {
  const { action, sheet, payload } = req;

  let cols;
  if      (sheet === 'assets')    cols = ASSET_COLS;
  else if (sheet === 'history')   cols = HIST_COLS;
  else if (sheet === 'employees') cols = EMP_COLS;
  else                            cols = ASSET_COLS;

  if (action === 'add')    addRow(ss, sheet, payload, cols);
  if (action === 'update') updateRow(ss, sheet, payload, cols);
  if (action === 'delete') deleteRow(ss, sheet, payload.id);
}

// ── Đọc dữ liệu từ sheet ─────────────────────────────────────
function readSheet(ss, name, cols) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() <= 1) return [];

  const data = sh.getDataRange().getValues();
  const hdrs = data[0].map(String);

  return data.slice(1)
    .filter(row => row[0] !== '' && row[0] !== null)
    .map(row => {
      const obj = {};
      hdrs.forEach((h, i) => {
        obj[h] = (row[i] !== '' && row[i] !== null && row[i] !== undefined)
          ? String(row[i])
          : null;
      });
      return obj;
    });
}

// ── Tạo/lấy sheet, tự động fix nếu header sai ───────────────
function getOrCreate(ss, name, cols) {
  let sh = ss.getSheetByName(name);

  if (sh) {
    // Kiểm tra header thực tế
    const lastCol = sh.getLastColumn();
    if (lastCol > 0) {
      const hdrs = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
      // Đếm số cột đúng bị thiếu trong header hiện tại
      const missing = cols.filter(c => !hdrs.includes(c)).length;
      // Nếu thiếu hơn một nửa → header sai hoàn toàn → tự fix
      if (missing > cols.length / 2) {
        sh.clearContents();
        writeHeader(sh, cols);
      }
    }
    return sh;
  }

  // Sheet chưa tồn tại → tạo mới
  sh = ss.insertSheet(name);
  writeHeader(sh, cols);
  return sh;
}

function writeHeader(sh, cols) {
  sh.appendRow(cols);
  const r = sh.getRange(1, 1, 1, cols.length);
  r.setFontWeight('bold').setBackground('#c9daf8').setHorizontalAlignment('center');
  sh.setFrozenRows(1);
  for (let i = 1; i <= cols.length; i++) sh.setColumnWidth(i, 140);
}

// ── CRUD ─────────────────────────────────────────────────────

// addRow: luôn đọc header thực tế từ sheet để ghi đúng cột
function addRow(ss, name, data, cols) {
  const sh = getOrCreate(ss, name, cols);
  const hdrs = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  sh.appendRow(hdrs.map(h => (data[h] != null ? String(data[h]) : '')));
}

// updateRow: tìm theo id rồi ghi đúng theo header thực tế
function updateRow(ss, name, data, cols) {
  const sh = getOrCreate(ss, name, cols);
  if (sh.getLastRow() <= 1) return;

  const allVals = sh.getDataRange().getValues();
  const hdrs    = allVals[0].map(String);
  const idIdx   = hdrs.indexOf('id');
  if (idIdx < 0) return;

  for (let i = 1; i < allVals.length; i++) {
    if (String(allVals[i][idIdx]) === String(data.id)) {
      sh.getRange(i + 1, 1, 1, hdrs.length)
        .setValues([hdrs.map(h => (data[h] != null ? String(data[h]) : ''))]);
      return;
    }
  }
  // Không tìm thấy id → thêm mới
  sh.appendRow(hdrs.map(h => (data[h] != null ? String(data[h]) : '')));
}

function deleteRow(ss, name, id) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() <= 1) return;

  const vals  = sh.getDataRange().getValues();
  const idIdx = vals[0].map(String).indexOf('id');
  if (idIdx < 0) return;

  for (let i = vals.length - 1; i >= 1; i--) {
    if (String(vals[i][idIdx]) === String(id)) {
      sh.deleteRow(i + 1);
      return;
    }
  }
}

// ── Trả về JSON response ─────────────────────────────────────
function respond(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
