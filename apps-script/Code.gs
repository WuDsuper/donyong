/** แอปจองข้าวดอนยาง : ส่วนหลังบ้านบน Google Sheet
 *  1) วางไฟล์นี้เป็น Code.gs และไฟล์ Index.html ใน Apps Script ที่ผูกกับ Google Sheet
 *  2) เรียกฟังก์ชัน setup หนึ่งครั้ง แล้วดูรหัสครูใน Execution log
 *  3) Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone */
const COLS = ['code', 'at', 'name', 'phone', 'ship', 'addr', 'note', 'items', 'total', 'status', 'fee'];
const LOGC = ['id', 'date', 'stage', 'who', 'text', 'link'];
const STATUS = ['รอยืนยัน', 'ยืนยันแล้ว', 'ชำระแล้ว', 'ส่งมอบแล้ว', 'ยกเลิก'];

function setup() {
  sheet_('จอง', COLS); sheet_('บันทึกนา', LOGC);
  const p = PropertiesService.getScriptProperties();
  p.setProperty('SHEET', SpreadsheetApp.getActive().getId());
  if (!p.getProperty('PIN')) p.setProperty('PIN', String(Math.floor(100000 + Math.random() * 900000)));
  if (!p.getProperty('CFG')) p.setProperty('CFG', JSON.stringify({
    season: 'รอบนาปี 2570', stage: 0, due: '', sample: true, url: '',
    pay: 'หลังจอง ครูจะโทรยืนยันและแจ้งวิธีชำระเงิน ยังไม่ต้องโอนเงินตอนนี้',
    products: [
      { id: 'rice', name: 'ข้าวสารปลอดสาร ถุง 1 กก.', desc: 'ข้าวจากแปลงนาโรงเรียน พร้อม QR Code เล่าเรื่องบนถุง', price: 60, quota: 200, on: true },
      { id: 'snack', name: 'ข้าวแต๋นฝีมือนักเรียน', desc: 'ขนมจากกิจกรรม 1 ห้องเรียน 1 อาชีพ', price: 35, quota: 100, on: true },
      { id: 'plot', name: 'เจ้าของแปลงนาร่วม', desc: 'มีป้ายชื่อครอบครัวในแปลง มาดำนาและเก็บเกี่ยวด้วยกัน เปิดในระยะต่อไป', price: 500, quota: 10, on: false }]
  }));
  Logger.log('รหัสครู: ' + p.getProperty('PIN') + '  เปลี่ยนได้ที่ Project Settings > Script Properties > PIN');
}

/** เมนูใน Google Sheet (รีเฟรชชีตหลังวางโค้ด) */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('จองข้าวดอนยาง').addItem('ดูรหัสครู', 'menuPin').addItem('เปลี่ยนรหัสครู', 'menuNewPin').addSeparator()
    .addItem('เติมข้อมูลตัวอย่าง', 'seedDemo').addItem('ลบข้อมูลตัวอย่าง', 'clearDemo').addToUi();
}
function menuPin() { SpreadsheetApp.getUi().alert('รหัสครู: ' + (prop_('PIN') || 'ยังไม่มี ให้เรียกฟังก์ชัน setup ก่อน')); }
function menuNewPin() {
  const ui = SpreadsheetApp.getUi(), r = ui.prompt('รหัสครูใหม่', 'ตัวเลข 6 หลักขึ้นไป', ui.ButtonSet.OK_CANCEL), v = r.getResponseText().trim();
  if (r.getSelectedButton() !== ui.Button.OK) return;
  if (!/^\d{6,}$/.test(v)) return ui.alert('ต้องเป็นตัวเลขอย่างน้อย 6 หลัก');
  PropertiesService.getScriptProperties().setProperty('PIN', v); ui.alert('เปลี่ยนรหัสแล้ว');
}

function doGet(e) {
  const page = ['home', 'book', 'track', 'story', 'class', 'admin'].indexOf(e.parameter.p) >= 0 ? e.parameter.p : 'home';
  const boot = JSON.stringify({ url: ScriptApp.getService().getUrl(), page: page });
  const html = HtmlService.createHtmlOutputFromFile('Index').getContent().replace('window.BOOT=null', function () { return 'window.BOOT=' + boot; });
  return HtmlService.createHtmlOutput(html).setTitle('จองข้าวดอนยาง').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** รับคำสั่งจากหน้าเว็บที่อยู่บน GitHub Pages */
function doPost(e) {
  let r;
  try { const q = JSON.parse(e.postData.contents); r = api(q.f, q.a || [], q.pin); } catch (err) { r = { error: 'คำขอไม่ถูกต้อง' }; }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

function api(name, args, pin) {
  try {
    const open = { boot: boot_, book: book_, track: track_ };
    const admin = { login: function () { return true; }, orders: orders_, status: status_, drop: drop_, edit: edit_, seed: seedDemo, unseed: clearDemo, log: log_, unlog: unlog_, save: save_ };
    const has = function (o) { return Object.prototype.hasOwnProperty.call(o, name); };
    if (has(open)) return { ok: open[name].apply(null, args) };
    if (!has(admin)) throw new Error('ไม่รู้จักคำสั่งนี้');
    checkPin_(pin);
    return { ok: admin[name].apply(null, args) };
  } catch (err) { return { error: err.message }; }
}

function checkPin_(pin) {
  const c = CacheService.getScriptCache(), n = Number(c.get('bad') || 0), real = prop_('PIN');
  if (n >= 10) throw new Error('ใส่รหัสผิดหลายครั้ง รอ 10 นาทีแล้วลองใหม่');
  if (!real || String(pin) !== real) { c.put('bad', String(n + 1), 600); throw new Error('รหัสครูไม่ถูกต้อง'); }
}
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function sheet_(name, cols) {
  const id = prop_('SHEET'), ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.getRange(1, 1, s.getMaxRows(), cols.length).setNumberFormat('@'); s.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold'); s.setFrozenRows(1); }
  if (s.getLastColumn() < cols.length) s.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
  return s;
}
function rows_(name, cols) {
  const s = sheet_(name, cols), n = s.getLastRow() - 1;
  return n < 1 ? [] : s.getRange(2, 1, n, cols.length).getDisplayValues().map(function (r) { const o = {}; cols.forEach(function (c, i) { o[c] = r[i]; }); return o; });
}
function append_(name, cols, o) {
  const s = sheet_(name, cols), r = s.getLastRow() + 1;
  if (r > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 100);
  // นำหน้าด้วย ' เพื่อเก็บเป็นข้อความ เลข 0 หน้าเบอร์ไม่หาย และไม่ถูกตีความเป็นสูตร
  s.getRange(r, 1, 1, cols.length).setValues([cols.map(function (c) { return "'" + String(o[c] == null ? '' : o[c]); })]);
}
function locked_(f) { const l = LockService.getScriptLock(); l.waitLock(20000); try { const r = f(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); } }
function text_(v, n) { return String(v == null ? '' : v).trim().slice(0, n); }
function orders_() { return rows_('จอง', COLS).map(function (o) { o.items = JSON.parse(o.items || '{}'); o.total = Number(o.total); o.fee = Number(o.fee) || 0; o.at = /^\d+$/.test(o.at) ? Number(o.at) : new Date(o.at.replace(' ', 'T') + ':00+07:00').getTime(); return o; }); }
function taken_() { const t = {}; orders_().forEach(function (o) { if (o.status !== 'ยกเลิก') Object.keys(o.items).forEach(function (k) { t[k] = (t[k] || 0) + o.items[k]; }); }); return t; }
function cfg_() { return JSON.parse(prop_('CFG')); }
function pub_(o) { return { code: o.code, name: o.name, items: o.items, total: o.total, fee: o.fee, status: o.status, ship: o.ship }; }

function boot_() { return { ver: 2, cfg: cfg_(), taken: taken_(), logs: rows_('บันทึกนา', LOGC).map(function (l) { l.stage = Number(l.stage); return l; }) }; }
/** ตรวจข้อมูล คิดราคาและค่าส่งฝั่งเซิร์ฟเวอร์ taken = จำนวนที่ถูกจองไปแล้ว */
function build_(o, taken, before) {
  const cfg = cfg_(), items = {}; let goods = 0, n = 0;
  cfg.products.forEach(function (p) {
    const q = Math.floor(Number((o.items || {})[p.id]) || 0);
    if (q <= 0) return;
    if (!p.on && !(before || {})[p.id]) throw new Error(p.name + ' ยังไม่เปิดจอง');
    if (q > p.quota - (taken[p.id] || 0) && q > ((before || {})[p.id] || 0)) throw new Error(p.name + ' เหลือไม่พอ ลดจำนวนแล้วลองใหม่');
    items[p.id] = q; goods += q * p.price; if (p.id !== 'plot') n += q;
  });
  const phone = String(o.phone || '').replace(/\D/g, ''), name = text_(o.name, 80), home = o.ship === 'จัดส่งถึงบ้าน', addr = text_(o.addr, 300);
  if (!Object.keys(items).length || !name || !/^0\d{8,9}$/.test(phone) || (home && !addr)) throw new Error('ข้อมูลการจองไม่ครบ');
  const s = cfg.ship || { base: 50, more: 10, free: 0 };
  const fee = !home || !n || (s.free && goods >= s.free) ? 0 : s.base + (n - 1) * s.more;
  return { name: name, phone: phone, ship: home ? o.ship : 'รับที่โรงเรียน', addr: addr, note: text_(o.note, 200), items: items, fee: fee, total: goods + fee };
}
function now_() { return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm'); }
function put_(r) { append_('จอง', COLS, Object.assign({}, r, { items: JSON.stringify(r.items) })); }
function book_(o) {
  return locked_(function () {
    const r = build_(o, taken_()), abc = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', used = orders_().map(function (x) { return x.code; }); let code;
    do { code = 'DY'; for (let i = 0; i < 5; i++) code += abc.charAt(Math.floor(Math.random() * abc.length)); } while (used.indexOf(code) >= 0);
    r.code = code; r.at = now_(); r.status = STATUS[0]; put_(r);
    return pub_(r);
  });
}
function edit_(code, o) {
  return locked_(function () {
    const old = orders_().filter(function (x) { return x.code === String(code); })[0]; if (!old) throw new Error('ไม่พบรายการ');
    const taken = taken_(); if (old.status !== 'ยกเลิก') Object.keys(old.items).forEach(function (k) { taken[k] -= old.items[k]; });
    const r = build_(o, taken, old.items), row = find_('จอง', COLS, code), s = sheet_('จอง', COLS);
    r.items = JSON.stringify(r.items);
    Object.keys(r).forEach(function (k) { s.getRange(row, COLS.indexOf(k) + 1).setValue("'" + r[k]); });
    return true;
  });
}

/** ข้อมูลตัวอย่าง รหัสขึ้นต้นด้วย DEMO ลบออกได้ด้วย clearDemo */
function seedDemo() {
  return locked_(function () {
    if (orders_().some(function (o) { return /^DEMO/.test(o.code); })) return true;
    const S = STATUS, H = 'จัดส่งถึงบ้าน', P = 'รับที่โรงเรียน', A = 'ที่อยู่ตัวอย่าง';
    const none = {};
    [['2026-12-14 09:10', P, { rice: 5 }, S[3]], ['2026-12-15 13:25', P, { rice: 10, snack: 2 }, S[2]], ['2026-12-16 10:40', H, { rice: 3 }, S[2]],
      ['2026-12-17 16:05', H, { rice: 2, snack: 4 }, S[1]], ['2026-12-18 08:30', P, { snack: 6 }, S[1]], ['2026-12-19 19:15', H, { rice: 10 }, S[0]],
      ['2026-12-20 11:50', P, { rice: 2 }, S[4]], ['2026-12-21 14:20', P, { rice: 4, snack: 1 }, S[0]]].forEach(function (d, i) {
      const r = build_({ name: 'ผู้จองตัวอย่าง ' + (i + 1), phone: '055555000' + (i + 1), ship: d[1], addr: d[1] === H ? A : '', items: d[2], note: '' }, none, d[2]);
      r.code = 'DEMO0' + (i + 1); r.at = d[0]; r.status = d[3]; put_(r);
    });
    [['2026-12-15', 0, 'ตัวอย่าง: วันนี้เราเปิดรับจองข้าวรอบใหม่ พวกเราช่วยกันคิดต้นทุนต่อถุงและออกแบบฉลาก'], ['2026-12-18', 0, 'ตัวอย่าง: พวกเรานำฟางและแกลบมาทำปุ๋ยหมัก เตรียมไว้ใช้ในแปลงนา']].forEach(function (l, i) {
      append_('บันทึกนา', LOGC, { id: 'demo-' + (i + 1), date: l[0], stage: l[1], who: 'นักเรียนตัวอย่าง', text: l[2], link: '' });
    });
    return true;
  });
}
function clearDemo() {
  return locked_(function () {
    [['จอง', COLS, /^DEMO/], ['บันทึกนา', LOGC, /^demo-/]].forEach(function (x) {
      const s = sheet_(x[0], x[1]), ids = rows_(x[0], x[1]).map(function (r) { return r[x[1][0]]; });
      for (let i = ids.length - 1; i >= 0; i--) if (x[2].test(ids[i])) s.deleteRow(i + 2);
    });
    return true;
  });
}
function track_(code, last) { const o = orders_().filter(function (x) { return x.code === String(code) && x.phone.slice(-4) === String(last); })[0]; return o ? pub_(o) : null; }
function find_(name, cols, key) { const i = rows_(name, cols).map(function (r) { return r[cols[0]]; }).indexOf(String(key)); if (i < 0) throw new Error('ไม่พบรายการ'); return i + 2; }
function status_(code, st) { if (STATUS.indexOf(st) < 0) throw new Error('สถานะไม่ถูกต้อง'); return locked_(function () { sheet_('จอง', COLS).getRange(find_('จอง', COLS, code), COLS.indexOf('status') + 1).setValue(st); return true; }); }
function drop_(code) { return locked_(function () { sheet_('จอง', COLS).deleteRow(find_('จอง', COLS, code)); return true; }); }
function log_(l) { return locked_(function () { if (!/^\d{4}-\d\d-\d\d$/.test(l.date)) throw new Error('วันที่ไม่ถูกต้อง'); append_('บันทึกนา', LOGC, { id: Utilities.getUuid(), date: l.date, stage: Number(l.stage) || 0, who: text_(l.who, 60), text: text_(l.text, 1500), link: text_(l.link, 400) }); return true; }); }
function unlog_(id) { return locked_(function () { sheet_('บันทึกนา', LOGC).deleteRow(find_('บันทึกนา', LOGC, id)); return true; }); }
function save_(c) { PropertiesService.getScriptProperties().setProperty('CFG', JSON.stringify(c)); return true; }
