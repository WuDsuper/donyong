/** แอปจองข้าวดอนยาง : ส่วนหลังบ้านบน Google Sheet
 *  1) วางไฟล์นี้เป็น Code.gs และไฟล์ Index.html ใน Apps Script ที่ผูกกับ Google Sheet
 *  2) เรียกฟังก์ชัน setup หนึ่งครั้ง แล้วดูรหัสครูใน Execution log
 *  3) Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone */
const COLS = ['code', 'at', 'name', 'phone', 'ship', 'addr', 'note', 'items', 'total', 'status'];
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
    const admin = { login: function () { return true; }, orders: orders_, status: status_, drop: drop_, log: log_, unlog: unlog_, save: save_ };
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
function orders_() { return rows_('จอง', COLS).map(function (o) { o.items = JSON.parse(o.items || '{}'); o.total = Number(o.total); o.at = Number(o.at); return o; }); }
function taken_() { const t = {}; orders_().forEach(function (o) { if (o.status !== 'ยกเลิก') Object.keys(o.items).forEach(function (k) { t[k] = (t[k] || 0) + o.items[k]; }); }); return t; }
function cfg_() { return JSON.parse(prop_('CFG')); }
function pub_(o) { return { code: o.code, name: o.name, items: o.items, total: o.total, status: o.status, ship: o.ship }; }

function boot_() { return { cfg: cfg_(), taken: taken_(), logs: rows_('บันทึกนา', LOGC).map(function (l) { l.stage = Number(l.stage); return l; }) }; }
function book_(o) {
  return locked_(function () {
    const taken = taken_(), items = {}; let total = 0;
    cfg_().products.forEach(function (p) {
      const q = Math.floor(Number((o.items || {})[p.id]) || 0);
      if (q <= 0) return;
      if (!p.on) throw new Error(p.name + ' ยังไม่เปิดจอง');
      if (q > p.quota - (taken[p.id] || 0)) throw new Error(p.name + ' เหลือไม่พอ ลดจำนวนแล้วลองใหม่');
      items[p.id] = q; total += q * p.price;
    });
    const phone = String(o.phone || '').replace(/\D/g, ''), name = text_(o.name, 80);
    if (!Object.keys(items).length || !name || !/^0\d{8,9}$/.test(phone)) throw new Error('ข้อมูลการจองไม่ครบ');
    const ship = o.ship === 'จัดส่งถึงบ้าน' ? o.ship : 'รับที่โรงเรียน', abc = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
    const used = orders_().map(function (x) { return x.code; }); let code;
    do { code = 'DY'; for (let i = 0; i < 5; i++) code += abc.charAt(Math.floor(Math.random() * abc.length)); } while (used.indexOf(code) >= 0);
    const r = { code: code, at: Date.now(), name: name, phone: phone, ship: ship, addr: text_(o.addr, 300), note: text_(o.note, 200), items: items, total: total, status: STATUS[0] };
    append_('จอง', COLS, Object.assign({}, r, { items: JSON.stringify(items) }));
    return pub_(r);
  });
}
function track_(code, last) { const o = orders_().filter(function (x) { return x.code === String(code) && x.phone.slice(-4) === String(last); })[0]; return o ? pub_(o) : null; }
function find_(name, cols, key) { const i = rows_(name, cols).map(function (r) { return r[cols[0]]; }).indexOf(String(key)); if (i < 0) throw new Error('ไม่พบรายการ'); return i + 2; }
function status_(code, st) { if (STATUS.indexOf(st) < 0) throw new Error('สถานะไม่ถูกต้อง'); return locked_(function () { sheet_('จอง', COLS).getRange(find_('จอง', COLS, code), COLS.indexOf('status') + 1).setValue(st); return true; }); }
function drop_(code) { return locked_(function () { sheet_('จอง', COLS).deleteRow(find_('จอง', COLS, code)); return true; }); }
function log_(l) { return locked_(function () { if (!/^\d{4}-\d\d-\d\d$/.test(l.date)) throw new Error('วันที่ไม่ถูกต้อง'); append_('บันทึกนา', LOGC, { id: Utilities.getUuid(), date: l.date, stage: Number(l.stage) || 0, who: text_(l.who, 60), text: text_(l.text, 1500), link: text_(l.link, 400) }); return true; }); }
function unlog_(id) { return locked_(function () { sheet_('บันทึกนา', LOGC).deleteRow(find_('บันทึกนา', LOGC, id)); return true; }); }
function save_(c) { PropertiesService.getScriptProperties().setProperty('CFG', JSON.stringify(c)); return true; }
