/**
 * TRƯỞNG THÔN SỐ – Sổ quản lý thôn trên điện thoại
 * Google Apps Script + Google Sheet
 * Phát triển bởi Bùi Thanh Hải
 */

const SCHEMA = {
  HoDan:    ['id','maHo','chuHo','to','diaChi','dienThoai','phanLoai','tamTru','ghiChu','trau','bo','lon','de','ga','vit','giaSucKhac'],
  NhanKhau: ['id','maHo','hoTen','gioiTinh','namSinh','quanHe','ngheNghiep','trangThai','dienThoai','trinhDo','chuyenMon','dangHoc','ngayMat','khoiHoc','lopHoc','namHoc','danToc','truongHoc','diaChiTruong'],
  KhoanThu: ['id','ten','mucThu','nam','mienHoNgheo'],
  ThuQuy:   ['id','khoanId','maHo','soTien','ngay','nguoiThu'],
  ThuChi:   ['id','loai','ngay','noiDung','soTien'],
  CuocHop:  ['id','ngay','gio','diaDiem','noiDung','coMat','tanThanh','khongTanThanh','bienBan','trangThai'],
  ThongBao: ['id','ngay','tieuDe','noiDung'],
  VanBan:   ['id','soKyHieu','ngay','coQuan','trichYeu','hanXuLy','trangThai'],
  BieuQuyet:['id','hopId','cauHoi','trangThai','taoLuc'],
  Phieu:    ['id','bqId','maHo','luaChon','thoiGian']
};

/* ---------- Khởi tạo ---------- */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SCHEMA).forEach(name => {
    let sh = ss.getSheetByName(name) || ss.insertSheet(name);
    const cols = SCHEMA[name];
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#d9ead3');
    sh.getRange(1, 1, sh.getMaxRows(), cols.length).setNumberFormat('@'); // lưu dạng chữ, tránh lỗi ngày
    sh.setFrozenRows(1);
  });
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('PIN')) p.setProperty('PIN', '123456');
  if (!p.getProperty('TEN_THON')) p.setProperty('TEN_THON', 'Thôn 5');
  if (!p.getProperty('KHOA_SO')) p.setProperty('KHOA_SO', '');
}

/* ---------- Web app ---------- */
function doGet(e) {
  const t = HtmlService.createTemplateFromFile('Index');
  t.view = (e && e.parameter && e.parameter.view) || '';
  t.b = (e && e.parameter && e.parameter.b) || '';
  return t.evaluate()
    .setTitle('Trưởng thôn số')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function checkPin_(pin) {
  if (String(pin) !== PropertiesService.getScriptProperties().getProperty('PIN'))
    throw new Error('Sai mã PIN');
}

function sheet_(name) {
  if (!SCHEMA[name]) throw new Error('Bảng không hợp lệ: ' + name);
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Chưa chạy hàm setup()');
  return sh;
}

function readSheet_(name) {
  const sh = sheet_(name), cols = SCHEMA[name];
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, cols.length).getDisplayValues()
    .filter(r => r[0] !== '')
    .map(r => { const o = {}; cols.forEach((c, i) => o[c] = r[i]); return o; });
}

/* Dân xem thông báo – không cần PIN */
function publicData() {
  const p = PropertiesService.getScriptProperties();
  return { tenThon: p.getProperty('TEN_THON'), thongBao: readSheet_('ThongBao').reverse() };
}

function login(pin, user) {
  const u = PropertiesService.getScriptProperties().getProperty('USER') || 'admin';
  if (String(user || '').trim().toLowerCase() !== u.toLowerCase()) throw new Error('Sai tên đăng nhập hoặc mật khẩu');
  checkPin_(pin);
  return loadAll(pin);
}

function loadAll(pin) {
  checkPin_(pin);
  const p = PropertiesService.getScriptProperties();
  const data = { tenThon: p.getProperty('TEN_THON'), khoaSo: p.getProperty('KHOA_SO') || '' };
  Object.keys(SCHEMA).forEach(n => data[n] = readSheet_(n));
  return data;
}

function newId_() {
  return Utilities.getUuid().slice(0, 8);
}

function assertNotLocked_(name, obj) {
  const khoa = PropertiesService.getScriptProperties().getProperty('KHOA_SO');
  if (khoa && (name === 'ThuQuy' || name === 'ThuChi') && obj && obj.ngay && obj.ngay <= khoa)
    throw new Error('Sổ quỹ đã khóa đến ngày ' + khoa + ', không sửa được');
}

/* Thêm hoặc sửa 1 dòng */
function upsert(pin, name, obj) {
  checkPin_(pin);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    assertNotLocked_(name, obj);
    const sh = sheet_(name), cols = SCHEMA[name];
    if (!obj.id) obj.id = newId_();
    const row = cols.map(c => obj[c] == null ? '' : String(obj[c]));
    const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]) : [];
    const idx = ids.indexOf(obj.id);
    if (idx >= 0) sh.getRange(idx + 2, 1, 1, cols.length).setValues([row]);
    else sh.appendRow(row);
    return obj;
  } finally { lock.releaseLock(); }
}

/* Xóa theo id */
function removeRow(pin, name, id) {
  checkPin_(pin);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(name);
    if (sh.getLastRow() < 2) return true;
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, SCHEMA[name].length).getDisplayValues();
    for (let i = 0; i < vals.length; i++) {
      if (vals[i][0] === id) {
        if (name === 'ThuQuy' || name === 'ThuChi') {
          const ngay = vals[i][SCHEMA[name].indexOf('ngay')];
          assertNotLocked_(name, { ngay });
        }
        sh.deleteRow(i + 2);
        return true;
      }
    }
    return false;
  } finally { lock.releaseLock(); }
}

/* Nhập nhiều dòng (từ Excel). mode = 'append' | 'replace' */
function bulkInsert(pin, name, rows, mode) {
  checkPin_(pin);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = sheet_(name), cols = SCHEMA[name];
    if (mode === 'replace' && sh.getLastRow() > 1)
      sh.getRange(2, 1, sh.getLastRow() - 1, cols.length).clearContent();
    if (!rows.length) return 0;
    const values = rows.map(o => { if (!o.id) o.id = newId_(); return cols.map(c => o[c] == null ? '' : String(o[c])); });
    const start = Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(start, 1, values.length, cols.length).setNumberFormat('@').setValues(values);
    return values.length;
  } finally { lock.releaseLock(); }
}

/* Thu quỹ: đánh dấu đã/ chưa đóng cho 1 hộ */
function toggleThu(pin, khoanId, maHo, soTien, ngay, nguoiThu) {
  checkPin_(pin);
  const ds = readSheet_('ThuQuy').filter(r => r.khoanId === khoanId && r.maHo === maHo);
  if (ds.length) { ds.forEach(r => removeRow(pin, 'ThuQuy', r.id)); return null; }
  return upsert(pin, 'ThuQuy', { khoanId, maHo, soTien, ngay, nguoiThu });
}

function setConfig(pin, key, value) {
  checkPin_(pin);
  if (['TEN_THON', 'KHOA_SO', 'PIN', 'USER'].indexOf(key) < 0) throw new Error('Không hợp lệ');
  PropertiesService.getScriptProperties().setProperty(key, String(value));
  return true;
}

function getUrl() {
  return ScriptApp.getService().getUrl();
}

/* ---------- API JSON cho app điện thoại ---------- */
const API_FN = { voteInfo, castVote, ketQua, dongBieuQuyet, publicData, login, loadAll, upsert, removeRow, bulkInsert, toggleThu, setConfig, getUrl };
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = API_FN[req.fn];
    if (!fn) throw new Error('Hàm không hợp lệ');
    out = { ok: true, data: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Biểu quyết bằng QR ---------- */
const LUA_CHON = ['Tán thành', 'Không tán thành', 'Không ý kiến'];

/* Dân mở link từ QR: lấy câu hỏi + danh sách hộ (chỉ tên, tổ – không lộ SĐT) */
function voteInfo(bqId) {
  const bq = readSheet_('BieuQuyet').find(b => b.id === bqId);
  if (!bq) throw new Error('Không tìm thấy phiếu biểu quyết');
  const hop = readSheet_('CuocHop').find(h => h.id === bq.hopId) || {};
  return {
    tenThon: PropertiesService.getScriptProperties().getProperty('TEN_THON'),
    cauHoi: bq.cauHoi, trangThai: bq.trangThai, cuocHop: hop.noiDung || '', luaChon: LUA_CHON,
    hoDan: readSheet_('HoDan').map(h => ({ maHo: h.maHo, chuHo: h.chuHo, to: h.to, canSdt: !!String(h.dienThoai).replace(/\D/g, '') }))
  };
}

/* Mỗi hộ 1 phiếu; bỏ lại thì phiếu sau thay phiếu trước (khi còn mở) */
function castVote(bqId, maHo, sdt3, luaChon) {
  if (LUA_CHON.indexOf(luaChon) < 0) throw new Error('Lựa chọn không hợp lệ');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const bq = readSheet_('BieuQuyet').find(b => b.id === bqId);
    if (!bq) throw new Error('Không tìm thấy phiếu biểu quyết');
    if (bq.trangThai !== 'Mở') throw new Error('Biểu quyết đã đóng');
    const ho = readSheet_('HoDan').find(h => h.maHo === maHo);
    if (!ho) throw new Error('Không tìm thấy hộ');
    const sdt = String(ho.dienThoai).replace(/\D/g, '');
    if (sdt && sdt.slice(-3) !== String(sdt3).trim())
      throw new Error('3 số cuối điện thoại không đúng với sổ hộ');
    const sh = sheet_('Phieu'), cols = SCHEMA.Phieu;
    const now = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
    const cu = readSheet_('Phieu').find(p => p.bqId === bqId && p.maHo === maHo);
    const obj = { id: cu ? cu.id : newId_(), bqId, maHo, luaChon, thoiGian: now };
    const row = cols.map(c => obj[c]);
    if (cu) {
      const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]);
      sh.getRange(ids.indexOf(cu.id) + 2, 1, 1, cols.length).setValues([row]);
    } else sh.appendRow(row);
    return { daDoi: !!cu, luaChon };
  } finally { lock.releaseLock(); }
}

function ketQua(pin, bqId) {
  checkPin_(pin);
  return readSheet_('Phieu').filter(p => p.bqId === bqId);
}

/* Đóng biểu quyết: cộng kết quả vào cuộc họp, ghi vào biên bản, hộ đã bỏ phiếu tính là có mặt */
function dongBieuQuyet(pin, bqId) {
  checkPin_(pin);
  const bq = readSheet_('BieuQuyet').find(b => b.id === bqId);
  bq.trangThai = 'Đóng'; upsert(pin, 'BieuQuyet', bq);
  const phieu = readSheet_('Phieu').filter(p => p.bqId === bqId);
  const dem = {}; LUA_CHON.forEach(c => dem[c] = phieu.filter(p => p.luaChon === c).length);
  const hop = readSheet_('CuocHop').find(h => h.id === bq.hopId);
  if (hop) {
    const cm = new Set(String(hop.coMat).split(',').filter(Boolean));
    phieu.forEach(p => cm.add(p.maHo));
    hop.coMat = [...cm].join(',');
    hop.tanThanh = String(dem['Tán thành']); hop.khongTanThanh = String(dem['Không tán thành']);
    hop.bienBan = (hop.bienBan ? hop.bienBan + '\n' : '') +
      `Biểu quyết: "${bq.cauHoi}" – ${phieu.length} hộ bỏ phiếu: Tán thành ${dem['Tán thành']}, Không tán thành ${dem['Không tán thành']}, Không ý kiến ${dem['Không ý kiến']}. ` +
      (dem['Tán thành'] * 2 > phieu.length ? 'THÔNG QUA.' : 'KHÔNG THÔNG QUA.');
    upsert(pin, 'CuocHop', hop);
  }
  return { dem, tong: phieu.length };
}
