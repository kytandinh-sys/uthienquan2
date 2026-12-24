/** @OnlyCurrentDoc */
// Thu chi 4 đơn vị: nhân viên nhập bằng mã riêng của đơn vị, chủ xem báo cáo tổng.
// Script gắn trong file Sheets "Thu chi - Công ty Một Mình Tao", chỉ dùng đúng file này.
const DV = { q1: 'Út Hiền Quán 1', q2: 'Út Hiền Quán 2', gd: 'Gia Dụng 79', bds: 'Bất động sản' };
const HEAD = ['ID', 'Ngày', 'Loại', 'Đơn vị', 'Hạng mục', 'Số tiền', 'Nguồn tiền', 'Nội dung', 'Lô / công trình',
  'Đối tác', 'Trạng thái', 'Hạn', 'Trả cho khoản', 'Người nhập', 'Tạo lúc', 'Sửa lúc'];
const C = { id: 0, ngay: 1, loai: 2, dv: 3, muc: 4, tien: 5, nguon: 6, nd: 7, lo: 8, dt: 9, tt: 10, han: 11, goc: 12, nguoi: 13, tao: 14, sua: 15 };
const TZ = 'Asia/Ho_Chi_Minh';
// Bảng "Gia Dụng 79 - Báo cáo ngày": chủ dán công thức IMPORTRANGE vào tab này để tự lấy số.
const GD_TAB = 'BaoCaoGD';
const GIO_SUA = 24; // nhân viên được sửa / xóa khoản mình đơn vị trong 24 giờ

function props_() { return PropertiesService.getScriptProperties(); }
function rnd_(n) { // số ngẫu nhiên n chữ số từ UUID
  let s = '';
  while (s.length < n) s += parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 10), 16) % 10;
  return s;
}

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (head) {
      sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
      sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  }
  return sh;
}
function so_() {
  const had = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ThuChi');
  const sh = sheet_('ThuChi', HEAD);
  if (!had) sh.getRange(1, C.tien + 1, sh.getMaxRows(), 1).setNumberFormat('#,##0');
  return sh;
}

// Chạy 1 lần sau khi dán code. Mã xem ở Nhật ký thực thi, hoặc trong app mục "Mã nhân viên".
function setup() {
  const p = props_();
  if (!p.getProperty('SECRET')) p.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  Object.keys(DV).forEach(k => { if (!p.getProperty('PIN_' + k)) p.setProperty('PIN_' + k, newPin_(6)); });
  if (!p.getProperty('PIN_chu')) p.setProperty('PIN_chu', newPin_(8));
  so_(); sheet_('NhatKy', ['Lúc', 'Người', 'Việc', 'ID', 'Trước đó']); sheet_(GD_TAB);
  Logger.log('Mã chủ: ' + p.getProperty('PIN_chu'));
  Object.keys(DV).forEach(k => Logger.log(DV[k] + ': ' + p.getProperty('PIN_' + k)));
}
function newPin_(n) {
  const all = props_().getProperties();
  const used = Object.keys(all).filter(k => k.indexOf('PIN_') === 0).map(k => all[k]);
  let x; do { x = rnd_(n); } while (used.indexOf(x) >= 0);
  return x;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Thu chi')
    .setFaviconUrl('https://raw.githubusercontent.com/kytandinh-sys/uthienquan2/c471a33de8f6e6e644061d90cdb0a2c31346ee98/thu-chi/icon.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- đăng nhập ---------- */
function sign_(role) {
  const p = props_();
  const b = Utilities.computeHmacSha256Signature(role + ':' + p.getProperty('PIN_' + role), p.getProperty('SECRET'));
  return role + '.' + Utilities.base64EncodeWebSafe(b);
}
function role_(token) {
  const r = String(token || '').split('.')[0];
  if ((r === 'chu' || DV[r]) && sign_(r) === token) return r;
  throw new Error('HET_PHIEN');
}
function login(pin) {
  const cache = CacheService.getScriptCache(), bad = Number(cache.get('bad') || 0);
  if (bad >= 40) throw new Error('Sai mã quá nhiều lần. Chờ 10 phút rồi thử lại.');
  const all = props_().getProperties();
  const role = ['chu'].concat(Object.keys(DV)).filter(k => all['PIN_' + k] && all['PIN_' + k] === String(pin).trim())[0];
  if (!role) {
    cache.put('bad', String(bad + 1), 600);
    Utilities.sleep(1200);
    throw new Error('Mã không đúng. Kiểm tra lại với anh Ký.');
  }
  return { token: sign_(role), role: role };
}

/* ---------- đọc ---------- */
function s_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v).trim();
}
function rows_(sh) {
  const n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, HEAD.length).getValues();
}
function obj_(r) {
  const o = {};
  Object.keys(C).forEach(k => { o[k] = k === 'tien' || k === 'tao' || k === 'sua' ? Number(r[C[k]]) || 0 : s_(r[C[k]]); });
  return o;
}
function load(token, fromYear) {
  const role = role_(token), from = (Number(fromYear) || 2000) + '-01-01';
  const rows = rows_(so_()).map(obj_).filter(o => (o.tt === 'Xong' || o.tt === 'Nợ') &&
    (role === 'chu' || o.dv === role) && (o.ngay >= from || o.tt === 'Nợ'));
  const out = { role: role, rows: rows, now: Date.now() };
  if (role === 'chu') { out.gd = gd_(from); out.url = SpreadsheetApp.getActiveSpreadsheet().getUrl(); }
  return out;
}
function gd_(from) { // số báo cáo ngày Gia Dụng 79, dò cột theo tên tiêu đề
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(GD_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues();
  const h = v.findIndex(r => s_(r[0]) === 'Ngày');
  if (h < 0) return [];
  const col = t => v[h].findIndex(x => s_(x).indexOf(t) === 0);
  const k = { dt: col('Doanh thu'), lg: col('Lợi nhuận gộp'), ship: col('Phí ship'), kg: col('Phí khai giá'), qc: col('Chi phí QC (') };
  if (Object.keys(k).some(x => k[x] < 0)) return [];
  const num = x => typeof x === 'number' ? Math.round(x) : 0;
  return v.slice(h + 1).filter(r => r[0] instanceof Date).map(r => ({
    ngay: s_(r[0]), dt: num(r[k.dt]), von: num(r[k.dt]) - num(r[k.lg]), ship: num(r[k.ship]), kg: num(r[k.kg]), qc: num(r[k.qc])
  })).filter(o => o.ngay >= from && (o.dt || o.qc || o.ship));
}

/* ---------- ghi ---------- */
function t_(v, n) {
  const s = s_(v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n);
  return /^[=+\-@']/.test(s) ? ' ' + s : s; // chặn chèn công thức vào Sheets
}
function day_(v, must) {
  const s = s_(v);
  if (!s && !must) return '';
  if (!/^20\d\d-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.test(s)) throw new Error('Ngày không hợp lệ');
  return s;
}
function money_(v) {
  const n = Math.round(Number(v));
  if (!(n > 0 && n < 1e13)) throw new Error('Số tiền không hợp lệ');
  return n;
}
function lock_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return fn(); } finally { SpreadsheetApp.flush(); l.releaseLock(); }
}
function find_(sh, id) {
  const n = sh.getLastRow();
  if (n < 2 || !id) return null;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === id) {
    return { row: i + 2, o: obj_(sh.getRange(i + 2, 1, 1, HEAD.length).getValues()[0]) };
  }
  return null;
}
function put_(sh, row, o) {
  sh.getRange(row, 1, 1, HEAD.length).setValues([Object.keys(C).map(k => typeof o[k] === 'string' ? t_(o[k], 300) : o[k])]);
}
function log_(nguoi, viec, o) {
  sheet_('NhatKy').appendRow([Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'), t_(nguoi, 40), viec, o.id, JSON.stringify(o)]);
}
function may_(role, f) {
  if (!f) throw new Error('Không tìm thấy khoản này');
  if (role === 'chu') return;
  if (f.o.dv !== role) throw new Error('Không tìm thấy khoản này');
  if (Date.now() - f.o.tao > GIO_SUA * 3600e3) throw new Error('Khoản nhập quá ' + GIO_SUA + ' giờ, chỉ anh Ký sửa hoặc xóa được.');
}
// Cộng / trừ lại khoản nợ gốc khi khoản trả nợ bị sửa, xóa, khôi phục
function debt_(sh, goc, delta) {
  if (!goc || !delta) return;
  const f = find_(sh, goc);
  if (!f || f.o.tt === 'Xóa') return;
  const left = f.o.tien + delta;
  if (left < 0) throw new Error('Số trả lớn hơn số còn nợ');
  f.o.tien = left; f.o.tt = left ? 'Nợ' : 'Đã trả'; f.o.sua = Date.now();
  put_(sh, f.row, f.o);
}

function rec_(role, r, nguoi) {
  const id = s_(r.id);
  if (!/^[\w-]{8,40}$/.test(id)) throw new Error('Thiếu mã khoản');
  const dv = role === 'chu' ? s_(r.dv) : role;
  if (!DV[dv]) throw new Error('Chọn đơn vị');
  if (['Thu', 'Chi'].indexOf(r.loai) < 0) throw new Error('Chọn thu hoặc chi');
  const o = { id: id, ngay: day_(r.ngay, true), loai: r.loai, dv: dv, muc: t_(r.muc, 40), tien: money_(r.tien),
    nguon: r.nguon === 'Chuyển khoản' ? 'Chuyển khoản' : 'Tiền mặt', nd: t_(r.nd, 200), lo: t_(r.lo, 60), dt: t_(r.dt, 60),
    tt: r.tt === 'Nợ' ? 'Nợ' : 'Xong', han: r.tt === 'Nợ' ? day_(r.han) : '', goc: '', nguoi: t_(nguoi, 40), tao: Date.now(), sua: 0 };
  if (!o.muc) throw new Error('Chọn hạng mục');
  if (o.tt === 'Nợ') o.nguon = '';
  return o;
}
function save(token, r, nguoi) {
  const role = role_(token), o = rec_(role, r, nguoi), id = o.id;
  return lock_(() => {
    const sh = so_(), f = find_(sh, id);
    if (!f) { put_(sh, sh.getLastRow() + 1, o); return o; }
    may_(role, f);
    if (f.o.tt !== 'Xong' && f.o.tt !== 'Nợ') throw new Error('Khoản này đã xóa hoặc đã trả xong');
    o.tao = f.o.tao; o.nguoi = f.o.nguoi; o.goc = f.o.goc; o.sua = Date.now();
    if (o.goc) { o.tt = 'Xong'; o.loai = f.o.loai; o.dv = f.o.dv; debt_(sh, o.goc, f.o.tien - o.tien); }
    log_(nguoi, 'Sửa', f.o);
    put_(sh, f.row, o);
    return o;
  });
}
// Nhập từ file hoặc ảnh: ghi cả loạt, bấm lại không bị ghi 2 lần
function saveMany(token, list, nguoi) {
  const role = role_(token);
  if (!Array.isArray(list) || !list.length || list.length > 500) throw new Error('Mỗi lần nhập tối đa 500 khoản');
  const recs = list.map((r, i) => {
    try { return rec_(role, r, nguoi); } catch (e) { throw new Error('Dòng ' + (i + 1) + ': ' + e.message); }
  });
  return lock_(() => {
    const sh = so_(), n = sh.getLastRow(), have = {};
    if (n > 1) sh.getRange(2, 1, n - 1, 1).getValues().forEach(r => { have[r[0]] = 1; });
    const add = recs.filter(o => !have[o.id] && (have[o.id] = 1));
    if (add.length) {
      if (n + add.length > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), n + add.length - sh.getMaxRows() + 200);
      sh.getRange(n + 1, 1, add.length, HEAD.length).setValues(add.map(o => Object.keys(C).map(k => o[k])));
    }
    return add.length;
  });
}
function del(token, id, nguoi) {
  const role = role_(token);
  return lock_(() => {
    const sh = so_(), f = find_(sh, s_(id));
    may_(role, f);
    if (f.o.tt !== 'Xong' && f.o.tt !== 'Nợ') return true;
    log_(nguoi, 'Xóa', f.o);
    debt_(sh, f.o.goc, f.o.tien);
    f.o.han = f.o.tt === 'Nợ' ? 'nợ ' + f.o.han : f.o.han;
    f.o.tt = 'Xóa'; f.o.sua = Date.now();
    put_(sh, f.row, f.o);
    return true;
  });
}
function restore(token, id, nguoi) {
  const role = role_(token);
  return lock_(() => {
    const sh = so_(), f = find_(sh, s_(id));
    may_(role, f);
    if (f.o.tt !== 'Xóa') return true;
    debt_(sh, f.o.goc, -f.o.tien);
    const no = f.o.han.indexOf('nợ') === 0;
    f.o.tt = no ? 'Nợ' : 'Xong';
    if (no) f.o.han = f.o.han.slice(2).trim();
    put_(sh, f.row, f.o);
    log_(nguoi, 'Khôi phục', f.o);
    return true;
  });
}
// Trả / thu một phần hoặc hết khoản nợ: sinh 1 khoản thu chi thật, giảm số còn nợ
function pay(token, goc, id, tien, ngay, nguon, nguoi) {
  const role = role_(token);
  tien = money_(tien); ngay = day_(ngay, true); id = s_(id);
  if (!/^[\w-]{8,40}$/.test(id)) throw new Error('Thiếu mã khoản');
  return lock_(() => {
    const sh = so_();
    if (find_(sh, id)) return true; // bấm lại khi mạng chập chờn
    const f = find_(sh, s_(goc));
    if (!f || (role !== 'chu' && f.o.dv !== role) || f.o.tt !== 'Nợ') throw new Error('Khoản nợ này không còn');
    if (tien > f.o.tien) throw new Error('Số trả lớn hơn số còn nợ');
    const o = Object.assign({}, f.o, { id: id, ngay: ngay, tien: tien, tt: 'Xong', han: '', goc: f.o.id,
      nguon: nguon === 'Chuyển khoản' ? 'Chuyển khoản' : 'Tiền mặt', nguoi: t_(nguoi, 40), tao: Date.now(), sua: 0 });
    put_(sh, sh.getLastRow() + 1, o);
    debt_(sh, f.o.id, -tien);
    return true;
  });
}

/* ---------- mã nhân viên (chỉ chủ) ---------- */
function codes(token) {
  if (role_(token) !== 'chu') throw new Error('Chỉ anh Ký xem được');
  const p = props_();
  return Object.keys(DV).map(k => ({ dv: k, pin: p.getProperty('PIN_' + k) }));
}
function newCode(token, dv) {
  if (role_(token) !== 'chu' || !DV[dv]) throw new Error('Chỉ anh Ký đổi được');
  props_().setProperty('PIN_' + dv, newPin_(6));
  return codes(token);
}

/* ---------- AI quét ảnh ---------- */
// Khóa Gemini do chủ tự dán trong app. Trang của nhân viên gọi thẳng Google nên máy đã đăng nhập đọc được khóa:
// chỉ dùng khóa của dự án miễn phí, không gắn thẻ thanh toán.
function aiKey(token) { role_(token); return props_().getProperty('AI_KEY') || ''; }
function setAiKey(token, key) {
  if (role_(token) !== 'chu') throw new Error('Chỉ anh Ký đổi được');
  const k = String(key || '').trim();
  if (k && !/^[\w.\-]{20,200}$/.test(k)) throw new Error('Khóa không đúng dạng');
  if (k) props_().setProperty('AI_KEY', k); else props_().deleteProperty('AI_KEY');
  return !!k;
}
