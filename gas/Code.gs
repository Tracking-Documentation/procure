/**
 * ระบบจองวันลงนามสัญญาออนไลน์ (ใช้คู่กับ "ระบบพิจารณาผล - ต่อรอง/ปรับลดราคา - เรียกลงนามสัญญา")
 * วิธีติดตั้ง: ดูไฟล์ README ในโฟลเดอร์ gas หรือคู่มือในแอป หน้าตั้งค่า
 *
 * ขั้นตอนเดียวที่ต้องแก้ในไฟล์นี้: เปลี่ยน ADMIN_KEY ด้านล่างเป็นรหัสลับของหน่วยงาน
 * (ยาวอย่างน้อย 16 ตัวอักษร ผสมตัวอักษรและตัวเลข · ถ้าสั้นกว่านี้ ระบบจะปิดการใช้รหัสนี้ ใช้ได้เฉพาะบัญชีผู้ใช้)
 * ห้ามนำไฟล์ที่ใส่รหัสจริงแล้วขึ้น GitHub · ใส่รหัสจริงเฉพาะใน Apps Script เท่านั้น
 * (ต้องตรงกับช่อง "รหัสเจ้าหน้าที่" ในหน้าตั้งค่าของแอป · ใช้ตอนสร้างบัญชีผู้ดูแลระบบครั้งแรกด้วย)
 *
 * ไฟล์นี้ยังเป็นเซิร์ฟเวอร์บัญชีผู้ใช้และข้อมูลกลาง: ชีต users (รหัสผ่านเก็บแบบแฮช อ่านย้อนกลับไม่ได้)
 * และชีต store (ข้อมูลโครงการที่ทุกคนใช้ร่วมกัน) · ห้ามแชร์ Google Sheet นี้ให้คนที่ไม่ใช่ผู้ดูแล
 */
const ADMIN_KEY = 'เปลี่ยนเป็นรหัสลับของหน่วยงาน';

const TZ = 'Asia/Bangkok';
const ROOT_FOLDER = 'เอกสารจองลงนามสัญญา';
const MAX_FILE_MB = 10;
/* ลบไฟล์เอกสารที่บริษัทแนบตอนจองอัตโนมัติ เมื่อเก่ากว่าจำนวนวันนี้ (0 = ไม่ลบ) · กำหนดตามที่หน่วยงานเห็นชอบ แล้วรัน setupPurgeTrigger ครั้งเดียว */
const FILE_RETAIN_DAYS = 0;
const KEY_MAX_FAILS = 10, KEY_LOCK_SEC = 900;
/* หลักประกันสัญญา ตามระเบียบกระทรวงการคลังว่าด้วยการจัดซื้อจัดจ้างและการบริหารพัสดุภาครัฐ พ.ศ. 2560 ข้อ 167 */
/* หนังสือค้ำประกันต้องขอจากธนาคาร/บริษัทเงินทุนก่อน จึงแนบภายหลังได้ */
const SEC_LATER = ['หนังสือค้ำประกันของธนาคารภายในประเทศ', 'หนังสือค้ำประกันอิเล็กทรอนิกส์ (e-Guarantee)', 'หนังสือค้ำประกันของบริษัทเงินทุนหรือบริษัทเงินทุนหลักทรัพย์'];
const SEC_TYPES = ['เงินสด', 'เช็คหรือดราฟท์ที่ธนาคารเซ็นสั่งจ่าย', 'หนังสือค้ำประกันของธนาคารภายในประเทศ', 'หนังสือค้ำประกันอิเล็กทรอนิกส์ (e-Guarantee)', 'หนังสือค้ำประกันของบริษัทเงินทุนหรือบริษัทเงินทุนหลักทรัพย์', 'พันธบัตรรัฐบาลไทย'];
const COLS = {
  projects: ['projectId', 'token', 'name', 'contractor', 'inviteNo', 'office', 'dates', 'slotStart', 'slotEnd', 'slotMinutes', 'docs', 'note', 'updatedAt', 'secAmount', 'stamp', 'duration', 'warrantyYears', 'extraDays', 'beneficiary'],
  bookings: ['bookingId', 'projectId', 'date', 'time', 'company', 'contactName', 'phone', 'email', 'poa', 'signerName', 'signerSurname', 'signerPosition', 'files', 'status', 'contractNo', 'confirmed', 'createdAt', 'updatedAt', 'seq', 'secType', 'delivery', 'source'],
  audit: ['time', 'username', 'event', 'detail', 'ok'],
  settings: ['key', 'value'],
  users: ['username', 'name', 'role', 'active', 'salt', 'hash', 'ver', 'createdAt', 'lastLogin', 'email', 'mfa'],
  store: ['id', 'rev', 'deleted', 'updatedAt', 'updatedBy', 'name', 'parts']
};

/* ---------------- sheets ---------------- */
function book_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  if (!id) {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (!active) throw new Error('เปิด Apps Script จากเมนู ส่วนขยาย ของ Google Sheet แล้วกด Run ฟังก์ชัน setup ก่อน');
    id = active.getId();
    props.setProperty('SHEET_ID', id);
  }
  return SpreadsheetApp.openById(id);
}
function sheet_(name) {
  const ss = book_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1000, 30).setNumberFormat('@');
    sh.getRange(1, 1, 1, COLS[name].length).setValues([COLS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {
    const n = COLS[name].length, h = sh.getRange(1, 1, 1, n).getValues()[0];
    if (h.join('|') !== COLS[name].join('|')) sh.getRange(1, 1, 1, n).setValues([COLS[name]]).setFontWeight('bold');
  }
  return sh;
}
function norm_(v, k) {
  if (v instanceof Date) {
    if (k === 'time') return Utilities.formatDate(v, TZ, 'HH:mm');
    if (k === 'date') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
    return Utilities.formatDate(v, TZ, "yyyy-MM-dd'T'HH:mm:ss");
  }
  return v === null || v === undefined ? '' : String(v);
}
function rows_(name) {
  const sh = sheet_(name);
  const v = sh.getDataRange().getValues();
  const h = v.shift() || [];
  return v.filter(r => r.some(c => c !== '')).map((r, i) => {
    const o = { _row: i + 2 };
    h.forEach((k, j) => o[k] = norm_(r[j], k));
    return o;
  });
}
function write_(name, obj) {
  const sh = sheet_(name);
  const row = COLS[name].map(k => obj[k] === undefined ? '' : String(obj[k]));
  if (obj._row) sh.getRange(obj._row, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}
function settings_() {
  const o = { contractFormat: '{n}/{yyyy}', contractStart: '1', contractFY: String(fiscalYear_(today_())) };
  rows_('settings').forEach(r => { if (r.key) o[r.key] = r.value; });
  return o;
}
function setSetting_(key, value) {
  const r = rows_('settings').find(x => x.key === key);
  write_('settings', { _row: r ? r._row : undefined, key: key, value: value });
}

/* ---------------- helpers ---------------- */
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }
function fiscalYear_(iso) { const y = +iso.slice(0, 4), m = +iso.slice(5, 7); return y + 543 + (m >= 10 ? 1 : 0); }
function json_(obj, cb) {
  const s = JSON.stringify(obj);
  if (cb && /^[\w.$]+$/.test(cb)) return ContentService.createTextOutput(cb + '(' + s + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
}
function uid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function times_(p) {
  const toMin = t => { const m = String(t || '').match(/(\d{1,2})[.:](\d{2})/); return m ? (+m[1]) * 60 + (+m[2]) : null; };
  const a = toMin(p.slotStart) ?? 540, b = toMin(p.slotEnd) ?? 930, step = +p.slotMinutes || 30;
  const out = [];
  for (let t = a; t <= b; t += step) out.push(String(Math.floor(t / 60)).padStart(2, '0') + ':' + String(t % 60).padStart(2, '0'));
  return out;
}
function activeBookings_() { return rows_('bookings').filter(b => b.status !== 'ยกเลิก'); }
function project_(projectId, token) {
  const p = rows_('projects').find(x => x.projectId === projectId);
  if (!p || (token !== undefined && p.token !== token)) throw new Error('ลิงก์จองไม่ถูกต้องหรือหมดอายุ กรุณาติดต่อเจ้าหน้าที่');
  p.dates = p.dates ? JSON.parse(p.dates) : [];
  p.docs = p.docs ? JSON.parse(p.docs) : [];
  return p;
}

function formatNo_(f, n, fy) {
  return String(f || '{n}/{yyyy}').replace(/\{(n+)\}/g, (m, k) => String(n).padStart(k.length, '0')).replace(/\{yyyy\}/g, fy).replace(/\{yy\}/g, String(fy).slice(-2));
}
/* เลขที่สัญญา: เรียงตามวันเวลาที่นัดลงนาม เลขที่ยืนยันแล้วไม่เปลี่ยน */
function renumber_() {
  const st = settings_();
  const list = activeBookings_();
  const byFY = {};
  list.forEach(b => { if (!b.date) return; const fy = fiscalYear_(b.date); (byFY[fy] = byFY[fy] || []).push(b); });
  Object.keys(byFY).forEach(fy => {
    const arr = byFY[fy].sort((x, y) => (x.date + x.time).localeCompare(y.date + y.time) || x.createdAt.localeCompare(y.createdAt));
    const used = new Set(arr.filter(b => b.confirmed === 'Y' && b.seq !== '').map(b => +b.seq));
    let n = String(fy) === String(st.contractFY) ? (+st.contractStart || 1) : 1;
    arr.forEach(b => {
      if (b.confirmed === 'Y') return;
      while (used.has(n)) n++;
      const no = formatNo_(st.contractFormat, n, fy);
      if (b.contractNo !== no || String(b.seq) !== String(n)) { b.contractNo = no; b.seq = n; write_('bookings', b); }
      n++;
    });
  });
}

/* ---------------- บัญชีผู้ใช้ (ผู้ดูแลสร้างให้) ---------------- */
const SESSION_DAYS = 7;
const ROLES = ['admin', 'editor', 'viewer', 'exec']; // exec = ผู้บริหาร: ดูอย่างเดียว และแอปบังคับมุมมองผู้บริหาร
function secret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('AUTH_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('AUTH_SECRET', s); }
  return s;
}
function b64_(bytes) { return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, ''); }
function hashPw_(pw, salt) {
  let h = Utilities.computeHmacSha256Signature(String(pw), salt + '|' + secret_());
  for (let i = 0; i < 300; i++) h = Utilities.computeHmacSha256Signature(h, Utilities.newBlob(salt).getBytes());
  return 'h' + b64_(h);
}
/* บันทึกการเข้าใช้งาน (audit) — ชีต audit: เวลา · ผู้ใช้ · เหตุการณ์ · รายละเอียด · ผล */
function audit_(user, ev, detail, ok) {
  try {
    const sh = sheet_('audit');
    sh.appendRow([now_(), String(user || ''), ev, String(detail || '').slice(0, 300), ok === false ? 'N' : 'Y']);
    if (sh.getLastRow() > 5000) sh.deleteRows(2, sh.getLastRow() - 5000);
  } catch (e) {}
}
function normUser_(u) { return String(u || '').trim().toLowerCase(); }
function users_() { return rows_('users'); }
function findUser_(u) { u = normUser_(u); return users_().find(x => normUser_(x.username) === u); }
function setPw_(user, pw) {
  pw = String(pw || '');
  /* นโยบายรหัสผ่าน: อย่างน้อย 8 ตัว มีทั้งตัวอักษรและตัวเลข และต้องไม่เหมือนชื่อผู้ใช้ */
  if (pw.length < 8 || !/[A-Za-zก-๙]/.test(pw) || !/[0-9]/.test(pw)) throw new Error('รหัสผ่านต้องยาวอย่างน้อย 8 ตัว และมีทั้งตัวอักษรและตัวเลข');
  if (normUser_(pw) === normUser_(user.username) || /^(12345678|password1|qwerty12)/i.test(pw)) throw new Error('รหัสผ่านเดาง่ายเกินไป');
  user.salt = 's' + Utilities.getUuid().replace(/-/g, '');
  user.hash = hashPw_(pw, user.salt);
  user.ver = String((+user.ver || 0) + 1);
}
/**
 * กู้รหัสผ่านผู้ดูแลระบบ (กรณีลืมรหัส) — รันจากหน้าแก้ไข Apps Script เท่านั้น ไม่มีทางเรียกจากเว็บ
 * วิธีใช้: เปิด Apps Script ของชีตระบบ → ด้านบนเลือกฟังก์ชัน resetAdminPassword → กด "เรียกใช้"
 *          → ดูรหัสชั่วคราวในช่อง "บันทึกการดำเนินการ" → เข้าสู่ระบบแล้วเปลี่ยนรหัสผ่านทันที
 * ทำได้เฉพาะเจ้าของบัญชี Google ที่ติดตั้งสคริปต์ · ทุกเครื่องที่ล็อกอินบัญชีนั้นไว้จะถูกออกจากระบบ
 * RESET_USER = ชื่อผู้ใช้ที่จะกู้ (ว่าง = ผู้ดูแลระบบทุกบัญชี)
 */
const RESET_USER = '';
function resetAdminPassword() {
  const L = users_().filter(u => u.role === 'admin' && (!RESET_USER || normUser_(u.username) === normUser_(RESET_USER)));
  if (!L.length) { Logger.log('ไม่พบบัญชีผู้ดูแลระบบ'); return; }
  L.forEach(u => {
    const tmp = 'Tmp-' + Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    setPw_(u, tmp); u.active = 'Y'; u.mfa = ''; write_('users', u); // ปิดยืนยัน 2 ชั้นด้วย เผื่อเข้าอีเมลไม่ได้
    Logger.log('ชื่อผู้ใช้: ' + u.username + '   รหัสผ่านชั่วคราว: ' + tmp);
  });
  CacheService.getScriptCache().removeAll(L.map(u => 'fail:' + normUser_(u.username)));
  Logger.log('เข้าสู่ระบบด้วยรหัสชั่วคราว แล้วเปลี่ยนรหัสผ่านทันที (ปุ่มชื่อผู้ใช้ในแอป → เปลี่ยนรหัสผ่าน)');
}
/* ---------- ยืนยันตัวตน 2 ชั้นทางอีเมล (รหัส OTP 6 หลัก อายุ 10 นาที ผิดได้ 5 ครั้ง) ---------- */
const OTP_MIN = 10, DEVICE_DAYS = 30;
function maskMail_(m) { m = String(m || ''); const [a, b] = m.split('@'); return b ? a.slice(0, 2) + '***@' + b : '***'; }
function otpHash_(code, salt) { return b64_(Utilities.computeHmacSha256Signature(String(code) + '|' + salt, secret_())); }
function otpSend_(to, code, why, subj) {
  const html = '<div style="font-family:Tahoma,sans-serif;font-size:15px;line-height:1.7"><p>' + why + '</p><p style="font-size:30px;font-weight:700;letter-spacing:6px;margin:12px 0">' + code + '</p>' +
    '<p>รหัสนี้ใช้ได้ ' + OTP_MIN + ' นาที และใช้ได้ครั้งเดียว · ห้ามบอกรหัสนี้กับผู้อื่น เจ้าหน้าที่จะไม่ขอรหัสนี้จากคุณ</p>' +
    '<p style="color:#a00">ถ้าคุณไม่ได้เป็นคนเข้าสู่ระบบ ให้เปลี่ยนรหัสผ่านทันทีและแจ้งผู้ดูแลระบบ</p></div>';
  MailApp.sendEmail({ to: to, subject: (subj || 'รหัสยืนยันเข้าสู่ระบบ') + ': ' + code, htmlBody: html, name: 'ระบบติดตามงานจ้างก่อสร้าง' });
}
function otpNew_(key, extra, to, why, subj) {
  const c = CacheService.getScriptCache();
  if (c.get(key + ':sent')) throw new Error('เพิ่งส่งรหัสไปแล้ว กรุณารอสักครู่แล้วลองใหม่');
  const code = String(Math.floor(100000 + Math.random() * 900000)), salt = Utilities.getUuid();
  const rec = Object.assign({ cid: (extra && extra.cid) || Utilities.getUuid().slice(0, 12), h: otpHash_(code, salt), s: salt, n: 0 }, extra || {});
  c.put(key, JSON.stringify(rec), OTP_MIN * 60); c.put(key + ':sent', '1', 45);
  otpSend_(to, code, why, subj);
  return rec;
}
function otpCheck_(key, cid, code) {
  const c = CacheService.getScriptCache(); const raw = c.get(key);
  if (!raw) throw new Error('รหัสยืนยันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
  const rec = JSON.parse(raw);
  if (cid && rec.cid !== cid) throw new Error('รหัสยืนยันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
  if (rec.n >= 5) { c.remove(key); throw new Error('กรอกรหัสยืนยันผิดหลายครั้ง กรุณาเข้าสู่ระบบใหม่'); }
  if (otpHash_(String(code || '').replace(/\D/g, ''), rec.s) !== rec.h) { rec.n++; c.put(key, JSON.stringify(rec), OTP_MIN * 60); Utilities.sleep(800); throw new Error('รหัสยืนยันไม่ถูกต้อง (เหลือ ' + (5 - rec.n) + ' ครั้ง)'); }
  c.remove(key); return rec;
}
function makeDev_(u) {
  const payload = ['dev', normUser_(u.username), u.ver, Date.now() + DEVICE_DAYS * 864e5].join('|');
  const p64 = b64_(Utilities.newBlob(payload).getBytes());
  return p64 + '.' + b64_(Utilities.computeHmacSha256Signature(p64, secret_()));
}
function devOk_(dev, u) {
  try {
    const t = String(dev || '').split('.'); if (t.length !== 2 || b64_(Utilities.computeHmacSha256Signature(t[0], secret_())) !== t[1]) return false;
    const p = Utilities.newBlob(Utilities.base64DecodeWebSafe(t[0] + '==='.slice((t[0].length + 3) % 4))).getDataAsString().split('|');
    return p[0] === 'dev' && p[1] === normUser_(u.username) && p[2] === String(u.ver) && +p[3] > Date.now();
  } catch (e) { return false; }
}
function makeToken_(u) {
  const payload = [normUser_(u.username), u.ver, Date.now() + SESSION_DAYS * 864e5].join('|');
  const p64 = b64_(Utilities.newBlob(payload).getBytes());
  return p64 + '.' + b64_(Utilities.computeHmacSha256Signature(p64, secret_()));
}
function auth_(token) {
  const bad = () => { const e = new Error('กรุณาเข้าสู่ระบบใหม่'); e.relogin = true; return e; };
  const t = String(token || '').split('.');
  if (t.length !== 2 || b64_(Utilities.computeHmacSha256Signature(t[0], secret_())) !== t[1]) throw bad();
  const parts = Utilities.newBlob(Utilities.base64DecodeWebSafe(t[0] + '==='.slice((t[0].length + 3) % 4))).getDataAsString().split('|');
  if (+parts[2] < Date.now()) throw bad();
  const u = findUser_(parts[0]);
  if (!u || u.active !== 'Y' || String(u.ver) !== parts[1]) throw bad();
  return u;
}
function pubUser_(u) { return { username: u.username, name: u.name, role: u.role, active: u.active === 'Y', email: u.email || '', mfa: u.mfa === 'Y', lastLogin: u.lastLogin, createdAt: u.createdAt }; }
function needAdmin_(u) { if (u.role !== 'admin') throw new Error('เฉพาะผู้ดูแลระบบ'); }
function needEdit_(u) { if (u.role === 'viewer' || u.role === 'exec') throw new Error('บัญชีนี้ดูได้อย่างเดียว ไม่มีสิทธิ์แก้ไข'); }

/* ---------------- ข้อมูลกลาง (โครงการ + ค่าตั้งค่าที่ใช้ร่วมกัน) ---------------- */
const CHUNK = 45000;
function storeSheet_() { return sheet_('store'); }
function storeRows_() {
  const sh = storeSheet_(); const v = sh.getDataRange().getValues(); v.shift();
  return v.map((r, i) => ({ _row: i + 2, id: String(r[0]), rev: +r[1] || 0, deleted: r[2] === 'Y', updatedAt: norm_(r[3]), updatedBy: String(r[4]), name: String(r[5]), parts: +r[6] || 0, raw: r })).filter(x => x.id);
}
function storeData_(x) { let s = ''; for (let i = 0; i < x.parts; i++) s += String(x.raw[7 + i]).slice(1); return s ? JSON.parse(s) : null; }
function nextRev_() { const p = PropertiesService.getScriptProperties(); const n = (+p.getProperty('DATA_REV') || 0) + 1; p.setProperty('DATA_REV', String(n)); return n; }
/* ใช้หลังกู้ชีตฐานข้อมูลจาก “ประวัติเวอร์ชัน” ของ Google Sheet: เลือกฟังก์ชันนี้แล้วกด Run หนึ่งครั้ง
   ให้ทุกโครงการได้เลขรุ่นใหม่ ทุกเครื่องจะดึงข้อมูลที่กู้คืนกลับไปเอง */
function refreshAllRevs() {
  const sh = storeSheet_(); const rows = storeRows_(); let n = 0;
  rows.forEach(x => { if (x.deleted) return; sh.getRange(x._row, 2).setNumberFormat('@').setValue(String(nextRev_())); n++; });
  Logger.log('อัปเดตเลขรุ่นแล้ว ' + n + ' รายการ');
}
function storeWrite_(old, id, data, deleted, user) {
  const sh = storeSheet_();
  const json = deleted ? '' : JSON.stringify(data);
  const chunks = []; for (let i = 0; i < json.length; i += CHUNK) chunks.push('~' + json.slice(i, i + CHUNK));
  const rev = nextRev_();
  const row = [id, rev, deleted ? 'Y' : '', now_(), user.username, deleted ? '' : String((data && data.name) || '').slice(0, 200), chunks.length].concat(chunks);
  const r = old ? old._row : sh.getLastRow() + 1;
  /* ลบแบบเก็บข้อมูลไว้ (soft delete): ทำเครื่องหมายลบ แต่ไม่ล้างข้อมูลเดิม ผู้ดูแลระบบกู้คืนได้จาก “ตั้งค่า › โครงการที่ถูกลบ” */
  if (deleted && old) { sh.getRange(r, 1, 1, 5).setNumberFormat('@').setValues([[id, rev, 'Y', now_(), user.username].map(String)]); return rev; }
  const width = Math.max(row.length, old ? 7 + old.parts : 0);
  if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
  while (row.length < width) row.push('');
  sh.getRange(r, 1, 1, width).setNumberFormat('@').setValues([row.map(String)]);
  return rev;
}
function handleAuth_(d) {
  const a = d.action;
  if (a === 'auth.init') {
    keyCheck_(d.key);
    if (users_().some(u => u.role === 'admin' && u.active === 'Y')) throw new Error('มีบัญชีผู้ดูแลระบบอยู่แล้ว ให้เข้าสู่ระบบด้วยบัญชีนั้น');
    const username = normUser_(d.username);
    if (!/^[a-z0-9._-]{3,32}$/.test(username)) throw new Error('ชื่อผู้ใช้ใช้ a-z 0-9 . _ - ยาว 3-32 ตัว');
    const u = Object.assign(findUser_(username) || {}, { username: username, name: d.name || username, role: 'admin', active: 'Y', createdAt: now_() });
    setPw_(u, d.password); write_('users', u);
    return { ok: true };
  }
  if (a === 'auth.login') {
    const username = normUser_(d.username), cache = CacheService.getScriptCache(), ck = 'fail:' + username;
    const fails = +cache.get(ck) || 0, gfails = +cache.get('gfail') || 0;
    if (fails >= 5) { audit_(username, 'login', 'ถูกล็อก (ผิดเกิน 5 ครั้ง)', false); throw new Error('กรอกรหัสผิดหลายครั้ง กรุณารอ 10 นาทีแล้วลองใหม่'); }
    /* ป้องกันการสุ่มรหัสหลายบัญชีพร้อมกัน: ผิดรวมทั้งระบบเกิน 30 ครั้งใน 15 นาที ปิดการเข้าสู่ระบบชั่วคราว */
    if (gfails >= 30) { audit_(username, 'login', 'ระบบปิดการเข้าสู่ระบบชั่วคราว (พยายามผิดจำนวนมาก)', false); throw new Error('ระบบปิดการเข้าสู่ระบบชั่วคราวเพื่อความปลอดภัย กรุณารอ 15 นาที'); }
    const u = findUser_(username);
    if (!u || u.active !== 'Y' || hashPw_(d.password, u.salt) !== u.hash) {
      cache.put(ck, String(fails + 1), 600); cache.put('gfail', String(gfails + 1), 900);
      audit_(username, 'login', u ? 'รหัสผ่านไม่ถูกต้อง' : 'ไม่มีชื่อผู้ใช้นี้', false); Utilities.sleep(1200);
      throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
    }
    cache.remove(ck);
    if (u.mfa === 'Y' && !devOk_(d.device, u)) {
      if (!u.email) throw new Error('บัญชีนี้เปิดยืนยันตัวตน 2 ชั้นแต่ยังไม่มีอีเมล กรุณาติดต่อผู้ดูแลระบบ');
      const rec = otpNew_('otp:' + username, null, u.email, 'รหัสยืนยันการเข้าสู่ระบบของบัญชี ' + u.username);
      audit_(username, 'login', 'รหัสผ่านถูกต้อง · ส่งรหัสยืนยันทางอีเมลแล้ว');
      return { ok: true, mfa: true, challenge: rec.cid, to: maskMail_(u.email) };
    }
    u.lastLogin = now_(); write_('users', u); audit_(username, 'login', 'เข้าสู่ระบบสำเร็จ' + (u.mfa === 'Y' ? ' (เครื่องที่จำไว้)' : ''));
    return { ok: true, token: makeToken_(u), user: pubUser_(u), days: SESSION_DAYS };
  }
  if (a === 'auth.verify' || a === 'auth.resend') {
    const username = normUser_(d.username), u = findUser_(username);
    if (!u || u.active !== 'Y' || u.mfa !== 'Y') throw new Error('กรุณาเข้าสู่ระบบใหม่');
    if (a === 'auth.resend') {
      const raw = CacheService.getScriptCache().get('otp:' + username); if (!raw || JSON.parse(raw).cid !== d.challenge) throw new Error('รหัสยืนยันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
      otpNew_('otp:' + username, { cid: d.challenge }, u.email, 'รหัสยืนยันการเข้าสู่ระบบของบัญชี ' + u.username);
      return { ok: true, to: maskMail_(u.email) };
    }
    try { otpCheck_('otp:' + username, d.challenge, d.code); } catch (e) { audit_(username, 'login', 'รหัสยืนยัน 2 ชั้น: ' + e.message, false); throw e; }
    u.lastLogin = now_(); write_('users', u); audit_(username, 'login', 'เข้าสู่ระบบสำเร็จ (ยืนยัน 2 ชั้น)' + (d.remember ? ' · จำเครื่องนี้ ' + DEVICE_DAYS + ' วัน' : ''));
    return { ok: true, token: makeToken_(u), user: pubUser_(u), days: SESSION_DAYS, device: d.remember ? makeDev_(u) : '' };
  }
  const me = auth_(d.token);
  /* ยืนยันรหัสผ่านซ้ำระหว่างใช้งาน (เช่น ปลดล็อกขั้นตอนที่บันทึกแล้ว) ไม่ต้องใช้รหัส 2 ชั้นอีก */
  if (a === 'auth.recheck') {
    if (hashPw_(d.password, me.salt) !== me.hash) { audit_(me.username, 'recheck', 'รหัสผ่านไม่ถูกต้อง', false); Utilities.sleep(800); throw new Error('รหัสผ่านไม่ถูกต้อง'); }
    return { ok: true, token: makeToken_(me), user: pubUser_(me), days: SESSION_DAYS };
  }
  /* แก้ไขข้อมูลที่บันทึกแล้วในนามผู้ใช้คนอื่นบนเครื่องเดียวกัน: ตรวจชื่อผู้ใช้+รหัสผ่านของผู้ที่จะแก้ (ไม่เปลี่ยนการเข้าสู่ระบบของเครื่อง) */
  if (a === 'auth.editas') {
    const username = normUser_(d.username), cache = CacheService.getScriptCache(), ck = 'fail:' + username, fails = +cache.get(ck) || 0;
    if (fails >= 5) { audit_(username, 'editas', 'ถูกล็อก (ผิดเกิน 5 ครั้ง)', false); throw new Error('กรอกรหัสผิดหลายครั้ง กรุณารอ 10 นาทีแล้วลองใหม่'); }
    const u = findUser_(username);
    if (!u || u.active !== 'Y' || hashPw_(d.password, u.salt) !== u.hash) {
      cache.put(ck, String(fails + 1), 600); audit_(username, 'editas', 'ยืนยันเพื่อแก้ไข · รหัสผ่านไม่ถูกต้อง (เครื่องของ ' + me.username + ')', false); Utilities.sleep(800);
      throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
    }
    cache.remove(ck); needEdit_(u);
    audit_(u.username, 'editas', 'ยืนยันตัวตนเพื่อแก้ไข ' + String(d.what || '').replace(/[<>]/g, '').slice(0, 150) + (u.username !== me.username ? ' (บนเครื่องที่เข้าระบบด้วย ' + me.username + ')' : ''));
    return { ok: true, user: pubUser_(u) };
  }
  /* ติดตั้งแอปบนเครื่องใหม่: ตรวจรหัสผ่าน แล้วส่งรหัสติดตั้งไปอีเมลของผู้ดูแลระบบ (บัญชี admin ที่ใช้งานอยู่และมีอีเมล) */
  if (a === 'install.start') {
    if (hashPw_(d.password, me.salt) !== me.hash) { audit_(me.username, 'install', 'ขอติดตั้งแอป · รหัสผ่านไม่ถูกต้อง', false); Utilities.sleep(800); throw new Error('รหัสผ่านไม่ถูกต้อง'); }
    const ad = users_().filter(function (u) { return u.role === 'admin' && u.active === 'Y' && /@/.test(String(u.email || '')); });
    if (!ad.length) throw new Error('ยังไม่มีอีเมลของผู้ดูแลระบบสำหรับส่งรหัสติดตั้ง (จัดการผู้ใช้ → ใส่อีเมลของบัญชีผู้ดูแลระบบ)');
    const dev = String(d.device || '').replace(/[<>]/g, '').slice(0, 160);
    const rec = otpNew_('inst:' + normUser_(me.username), {}, ad.map(function (u) { return u.email; }).join(','),
      'มีคำขอติดตั้งแอปบนเครื่องใหม่ โดยบัญชี <b>' + me.username + '</b> (' + String(me.name || '').replace(/[<>]/g, '') + ')' + (dev ? '<br>อุปกรณ์: ' + dev : '') + '<br>ถ้าอนุมัติ ให้แจ้งรหัสนี้กับผู้ขอเพื่อใช้ติดตั้ง', 'รหัสติดตั้งแอประบบติดตามงานจ้างก่อสร้าง');
    audit_(me.username, 'install', 'ขอรหัสติดตั้งแอป · ส่งไปอีเมลผู้ดูแลระบบ');
    return { ok: true, challenge: rec.cid, to: ad.map(function (u) { return maskMail_(u.email); }).join(', ') };
  }
  if (a === 'install.confirm') {
    otpCheck_('inst:' + normUser_(me.username), d.challenge, d.code);
    audit_(me.username, 'install', 'ติดตั้งแอปบนเครื่องใหม่ (ยืนยันรหัสติดตั้งแล้ว)');
    return { ok: true, token: makeToken_(me), user: pubUser_(me), days: SESSION_DAYS };
  }
  /* เปิดยืนยัน 2 ชั้นด้วยตัวเอง: ส่งรหัสทดสอบไปอีเมลก่อน เพื่อยืนยันว่าอีเมลถูกต้อง (กันล็อกตัวเองออก) */
  if (a === 'auth.mfaStart') {
    const em = String(d.email || '').trim();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)) throw new Error('อีเมลไม่ถูกต้อง');
    const rec = otpNew_('mfaset:' + normUser_(me.username), { email: em }, em, 'รหัสยืนยันเพื่อเปิดใช้การยืนยันตัวตน 2 ชั้นของบัญชี ' + me.username);
    return { ok: true, challenge: rec.cid, to: maskMail_(em) };
  }
  if (a === 'auth.mfaConfirm') {
    const rec = otpCheck_('mfaset:' + normUser_(me.username), d.challenge, d.code);
    me.email = rec.email; me.mfa = 'Y'; write_('users', me); audit_(me.username, 'mfa', 'เปิดยืนยันตัวตน 2 ชั้น (' + maskMail_(rec.email) + ')');
    return { ok: true, user: pubUser_(me), device: makeDev_(me) };
  }
  if (a === 'auth.mfaOff') {
    if (hashPw_(d.password, me.salt) !== me.hash) throw new Error('รหัสผ่านไม่ถูกต้อง');
    me.mfa = ''; write_('users', me); audit_(me.username, 'mfa', 'ปิดยืนยันตัวตน 2 ชั้น');
    return { ok: true, user: pubUser_(me) };
  }
  if (a === 'auth.me') return { ok: true, user: pubUser_(me) };
  if (a === 'auth.changePw') {
    if (hashPw_(d.old, me.salt) !== me.hash) { audit_(me.username, 'changePw', 'รหัสเดิมไม่ถูกต้อง', false); throw new Error('รหัสผ่านเดิมไม่ถูกต้อง'); }
    setPw_(me, d.password); write_('users', me); audit_(me.username, 'changePw', 'เปลี่ยนรหัสผ่าน (ออกจากระบบเครื่องอื่นทั้งหมด)');
    return { ok: true, token: makeToken_(me) };
  }
  if (a === 'users.list') { needAdmin_(me); return { ok: true, users: users_().map(pubUser_) }; }
  if (a === 'users.save') {
    needAdmin_(me);
    const username = normUser_(d.username);
    if (!/^[a-z0-9._-]{3,32}$/.test(username)) throw new Error('ชื่อผู้ใช้ใช้ a-z 0-9 . _ - ยาว 3-32 ตัว');
    if (ROLES.indexOf(d.role) < 0) throw new Error('สิทธิ์ไม่ถูกต้อง');
    let u = findUser_(username);
    if (!u) { if (!d.password) throw new Error('กรุณาตั้งรหัสผ่านเริ่มต้น'); u = { username: username, createdAt: now_(), ver: '0' }; }
    if (normUser_(u.username) === normUser_(me.username) && (d.role !== 'admin' || d.active === false)) throw new Error('ลดสิทธิ์หรือปิดบัญชีของตัวเองไม่ได้');
    const wasActive = u.active;
    u.name = d.name || username; u.role = d.role; u.active = d.active === false ? '' : 'Y';
    if (d.email !== undefined) { const em = String(d.email || '').trim(); if (em && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)) throw new Error('อีเมลไม่ถูกต้อง'); u.email = em; }
    if (d.mfa !== undefined) { if (d.mfa && !u.email) throw new Error('ต้องใส่อีเมลก่อนเปิดยืนยันตัวตน 2 ชั้น'); u.mfa = d.mfa ? 'Y' : ''; }
    if (d.password) { setPw_(u, d.password); CacheService.getScriptCache().remove('fail:' + normUser_(username)); } else if (wasActive === 'Y' && u.active !== 'Y') u.ver = String((+u.ver || 0) + 1);
    write_('users', u); audit_(me.username, 'users.save', u.username + ' · สิทธิ์ ' + u.role + (u.active === 'Y' ? '' : ' · ปิดบัญชี') + (d.password ? ' · ตั้งรหัสใหม่' : ''));
    return { ok: true, users: users_().map(pubUser_) };
  }
  if (a === 'users.delete') {
    needAdmin_(me);
    const u = findUser_(d.username); if (!u) throw new Error('ไม่พบผู้ใช้');
    if (normUser_(u.username) === normUser_(me.username)) throw new Error('ลบบัญชีของตัวเองไม่ได้');
    sheet_('users').deleteRow(u._row); audit_(me.username, 'users.delete', u.username);
    return { ok: true, users: users_().map(pubUser_) };
  }
  /* บังคับออกจากระบบทุกเครื่องของผู้ใช้ (เช่น เครื่องหาย/สงสัยรหัสรั่ว) */
  if (a === 'users.revoke') {
    needAdmin_(me); const u = findUser_(d.username); if (!u) throw new Error('ไม่พบผู้ใช้');
    u.ver = String((+u.ver || 0) + 1); write_('users', u); audit_(me.username, 'users.revoke', u.username);
    return { ok: true, users: users_().map(pubUser_), self: normUser_(u.username) === normUser_(me.username) };
  }
  if (a === 'audit.list') {
    needAdmin_(me); const sh = sheet_('audit'); const n = sh.getLastRow();
    const v = n > 1 ? sh.getRange(Math.max(2, n - 299), 1, Math.min(300, n - 1), 5).getValues() : [];
    return { ok: true, items: v.reverse().map(r => ({ time: norm_(r[0]), user: String(r[1]), event: String(r[2]), detail: String(r[3]), ok: r[4] !== 'N' })) };
  }
  if (a === 'data.trash') { needAdmin_(me); return { ok: true, items: storeRows_().filter(x => x.deleted && x.parts > 0 && x.id !== '__settings').map(x => ({ id: x.id, name: x.name, deletedAt: x.updatedAt, deletedBy: x.updatedBy })) }; }
  if (a === 'data.restore') {
    needAdmin_(me);
    const ids = [].concat(d.ids || d.id || []).map(String); const rows = storeRows_(); const done = [];
    ids.forEach(id => { const x = rows.find(r => r.id === id); if (!x || !x.deleted || !x.parts) return; const data = storeData_(x); if (!data) return; storeWrite_(x, id, data, false, me); done.push(id); });
    audit_(me.username, 'data.restore', done.length + ' โครงการ');
    return { ok: true, restored: done };
  }
  if (a === 'data.pull') {
    const since = +d.since || 0;
    const items = storeRows_().filter(x => x.rev > since).map(x => ({ id: x.id, rev: x.rev, deleted: x.deleted, updatedAt: x.updatedAt, updatedBy: x.updatedBy, data: x.deleted ? null : storeData_(x) }));
    return { ok: true, rev: +PropertiesService.getScriptProperties().getProperty('DATA_REV') || 0, items: items, user: pubUser_(me) };
  }
  if (a === 'data.push') {
    needEdit_(me);
    const all = storeRows_(), out = [];
    (d.items || []).forEach(it => {
      const id = String(it.id || ''); if (!id) return;
      const old = all.find(x => x.id === id);
      const cur = old ? old.rev : 0;
      if (cur !== (+it.baseRev || 0) && !(old && old.deleted && it.deleted)) {
        out.push({ id: id, conflict: true, rev: cur, deleted: old ? old.deleted : true, updatedBy: old ? old.updatedBy : '', data: old && !old.deleted ? storeData_(old) : null });
        return;
      }
      if (!old && it.deleted) { out.push({ id: id, rev: 0, deleted: true }); return; }
      out.push({ id: id, rev: storeWrite_(old, id, it.data, !!it.deleted, me), deleted: !!it.deleted });
    });
    return { ok: true, results: out };
  }
  if (a === 'files.upload') {
    needEdit_(me);
    const bytes = Utilities.base64Decode(String(d.b64 || ''));
    if (!bytes.length) throw new Error('ไฟล์ว่าง');
    if (bytes.length > MAX_FILE_MB * 1024 * 1024) throw new Error('ไฟล์ใหญ่เกิน ' + MAX_FILE_MB + ' MB');
    const root = docRoot_();
    const pid = String(d.projectId || 'อื่นๆ').replace(/[\\/:*?"<>|]/g, '-').slice(0, 80);
    const it = root.getFoldersByName(pid); const folder = it.hasNext() ? it.next() : root.createFolder(pid);
    const name = String(d.name || 'file').slice(0, 150);
    const file = folder.createFile(Utilities.newBlob(bytes, d.mime || 'application/octet-stream', (d.label ? d.label + ' - ' : '') + name));
    return { ok: true, file: { id: file.getId(), name: name, size: bytes.length, mime: d.mime || '', by: me.username, at: now_() } };
  }
  if (a === 'files.get') {
    const file = DriveApp.getFileById(String(d.id || ''));
    if (!inDocRoot_(file)) throw new Error('ไม่พบไฟล์');
    const blob = file.getBlob();
    return { ok: true, name: file.getName(), mime: blob.getContentType(), b64: Utilities.base64Encode(blob.getBytes()) };
  }
  if (a === 'legacy.pull') {
    needEdit_(me);
    let ss;
    try { ss = SpreadsheetApp.openById(LEGACY_SHEET_ID); } catch (e) { throw new Error('เปิดชีตระบบติดตามเดิมไม่ได้ — ให้แชร์ชีตนั้นให้บัญชี Google ที่ Deploy เว็บแอปนี้ (สิทธิ์ผู้มีสิทธิ์อ่านขึ้นไป)'); }
    const mod = DriveApp.getFileById(LEGACY_SHEET_ID).getLastUpdated().getTime();
    if (+d.since && +d.since >= mod) return { ok: true, unchanged: true, modified: mod };
    const tz = ss.getSpreadsheetTimeZone(), out = {};
    ss.getSheets().forEach(sh => {
      const n = sh.getName();
      if (sh.getLastRow() < 1 || sh.getLastColumn() < 1) return;
      if (LEGACY_SHEETS.indexOf(n) < 0) { const h = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getDisplayValues()[0] || []; if (!(h.indexOf('ID') >= 0 && h.indexOf('ชื่อโครงการ') >= 0)) return; }
      out[n] = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues().map(r => r.map(v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v));
    });
    return { ok: true, modified: mod, name: ss.getName(), by: legacyBy_(), sheets: out };
  }
  throw new Error('ไม่รู้จักคำสั่ง');
}
/* ชีตระบบติดตามจัดซื้อจัดจ้างเดิม (ซิงก์โครงการ ID คณะกรรมการ ผู้ควบคุมงาน เข้าแอป) */
/* ผู้แก้ไขชีตเดิมล่าสุด (ระดับไฟล์ จาก Drive API) — ครั้งแรกต้องกด Run ฟังก์ชัน authLegacyBy ในหน้าแก้โค้ด 1 ครั้งเพื่ออนุญาตสิทธิ์ */
function legacyBy_() {
  try {
    const r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + LEGACY_SHEET_ID + '?fields=lastModifyingUser(displayName,emailAddress),modifiedTime&supportsAllDrives=true',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return '';
    const u = (JSON.parse(r.getContentText()).lastModifyingUser) || {};
    return String(u.displayName || u.emailAddress || '');
  } catch (e) { return ''; }
}
function authLegacyBy() { DriveApp.getFileById(LEGACY_SHEET_ID); Logger.log('ผู้แก้ไขชีตเดิมล่าสุด: ' + (legacyBy_() || '(อ่านไม่ได้)')); }
const LEGACY_SHEET_ID = '1HHXkVyUYeQXlM4ZvDzQbxcD1WExjIIIqbh_vnurM0Gc';
const LEGACY_SHEETS = ['รายชื่อกรรมการ', 'ข้อมูลและผลงาน', 'มาตรฐาน'];
/* ไฟล์แนบของโครงการ: เก็บใน Drive โฟลเดอร์ DOC_FOLDER เปิดได้เฉพาะผ่านแอปที่เข้าสู่ระบบแล้ว */
const DOC_FOLDER = 'เอกสารโครงการ (ระบบพิจารณาผล)';
function docRoot_() {
  const props = PropertiesService.getScriptProperties(); const id = props.getProperty('DOC_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(DOC_FOLDER); props.setProperty('DOC_FOLDER_ID', f.getId()); return f;
}
function inDocRoot_(file) {
  const rootId = docRoot_().getId(); const ps = file.getParents();
  while (ps.hasNext()) { const p = ps.next(); if (p.getId() === rootId) return true; const gp = p.getParents(); while (gp.hasNext()) if (gp.next().getId() === rootId) return true; }
  return false;
}
/* เจ้าหน้าที่ที่เข้าสู่ระบบแล้ว ใช้คำสั่งจองลงนามสัญญาได้โดยไม่ต้องรู้ ADMIN_KEY */
function keyStrong_() { return ADMIN_KEY.length >= 16 && ADMIN_KEY !== 'เปลี่ยนเป็นรหัสลับของหน่วยงาน'; }
/* ตรวจรหัสเจ้าหน้าที่ · กรอกผิดเกิน KEY_MAX_FAILS ครั้ง ล็อก KEY_LOCK_SEC วินาที · รหัสสั้นหรือยังไม่เปลี่ยน = ปิดใช้ */
function keyCheck_(key) {
  if (!keyStrong_()) throw new Error('ADMIN_KEY ใน Code.gs สั้นเกินไปหรือยังไม่ได้เปลี่ยน (ต้องยาวอย่างน้อย 16 ตัว) จึงปิดการใช้รหัสเจ้าหน้าที่ · ใช้การเข้าสู่ระบบด้วยบัญชีผู้ใช้แทน');
  const c = CacheService.getScriptCache(), n = +c.get('keyfail') || 0;
  if (n >= KEY_MAX_FAILS) throw new Error('กรอกรหัสเจ้าหน้าที่ผิดหลายครั้ง กรุณารอ 15 นาทีแล้วลองใหม่');
  if (String(key || '') !== ADMIN_KEY) { c.put('keyfail', String(n + 1), KEY_LOCK_SEC); throw new Error('รหัสเจ้าหน้าที่ไม่ถูกต้อง'); }
}
/* เจ้าหน้าที่ที่เข้าสู่ระบบแล้ว ใช้คำสั่งจองลงนามสัญญาได้โดยไม่ต้องรู้ ADMIN_KEY */
function staffOk_(key, token) {
  if (token) { needEdit_(auth_(token)); return; }
  if (key) { keyCheck_(key); return; }
  throw new Error('กรุณาเข้าสู่ระบบ หรือใส่รหัสเจ้าหน้าที่');
}

/* ---------------- web endpoints ---------------- */
function doGet(e) {
  const q = e.parameter || {};
  /* API รับเฉพาะ POST — ไม่รับคำสั่งผ่านลิงก์ (GET/JSONP) เพื่อไม่ให้รหัส/โทเคนติดไปกับ URL หรือถูกเว็บอื่นดึงข้อมูล */
  if (q.action) return json_({ ok: false, error: 'ไม่รองรับการเรียกผ่าน GET · กรุณาอัปเดตแอปเป็นเวอร์ชันล่าสุด' });
  if (q.p && q.t) {
    const t = HtmlService.createTemplateFromFile('Booking');
    t.projectId = q.p; t.token = q.t;
    return t.evaluate().setTitle('จองวันลงนามสัญญา').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutput('<p style="font-family:sans-serif">ระบบจองวันลงนามสัญญา · กรุณาสแกน QR code จากหนังสือเรียกลงนามสัญญา</p>');
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (/^(auth|users|data|files|legacy|audit|install)\./.test(d.action || '')) {
      const write = !/^(auth\.login|auth\.me|auth\.verify|auth\.resend|auth\.recheck|auth\.editas|auth\.mfaStart|users\.list|data\.pull|files\.get|files\.upload|legacy\.pull|audit\.list|install\.start|install\.confirm)$/.test(d.action);
      const lk = write ? LockService.getScriptLock() : null; if (lk) lk.waitLock(25000);
      try { return json_(handleAuth_(d)); }
      catch (err) { return json_({ ok: false, error: String(err.message || err), relogin: !!err.relogin }); }
      finally { if (lk) lk.releaseLock(); }
    }
    /* หน้าจองวันลงนามสัญญาแบบเว็บ (book.html บน GitHub Pages) — เรียกฟังก์ชันเดียวกับ Booking.html โดยตรวจโทเคนของโครงการทุกครั้ง
       ลิงก์จึงไม่ผ่าน script.google.com โดยตรง และไม่ติดปัญหาล็อกอิน Google หลายบัญชี (/u/1/) */
    if (/^book\./.test(d.action || '')) {
      const BOOK_FN = { getBookingInfo: getBookingInfo, uploadFile: uploadFile, submitBooking: submitBooking, attachFiles: attachFiles };
      const fn = BOOK_FN[d.action.slice(5)], args = Array.isArray(d.args) ? d.args : [];
      if (!fn) throw new Error('ไม่รู้จักคำสั่ง');
      if (typeof args[0] !== 'string' || typeof args[1] !== 'string' || !args[1]) throw new Error('ลิงก์จองไม่ถูกต้องหรือหมดอายุ กรุณาติดต่อเจ้าหน้าที่');
      return json_({ ok: true, result: fn.apply(null, args) });
    }
    if (d.action === 'ping' && d.token && !d.key) { auth_(d.token); return json_({ ok: true, settings: settings_() }); }
    staffOk_(d.key, d.token);
    if (d.action === 'ping') return json_({ ok: true, settings: settings_() });
    if (d.action === 'list') {
      const b = rows_('bookings').filter(x => !d.p || x.projectId === d.p).map(x => { delete x._row; x.files = x.files ? JSON.parse(x.files) : []; return x; });
      return json_({ ok: true, bookings: b, settings: settings_() });
    }
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      if (d.action === 'upsertProject') {
        const p = d.project;
        const old = rows_('projects').find(x => x.projectId === p.projectId);
        write_('projects', {
          _row: old ? old._row : undefined, projectId: p.projectId, token: p.token || (old ? old.token : uid_()), name: p.name, contractor: p.contractor,
          inviteNo: p.inviteNo, office: p.office, dates: JSON.stringify(p.dates || []), slotStart: p.slotStart, slotEnd: p.slotEnd,
          slotMinutes: p.slotMinutes, docs: JSON.stringify(p.docs || []), note: p.note || '', updatedAt: now_(), secAmount: p.secAmount || '', stamp: p.stamp || '', duration: p.duration || '', warrantyYears: p.warrantyYears || '', extraDays: p.extraDays === undefined ? '' : p.extraDays, beneficiary: p.beneficiary || ''
        });
        const saved = rows_('projects').find(x => x.projectId === p.projectId);
        return json_({ ok: true, token: saved.token });
      }
      if (d.action === 'settings') {
        ['contractFormat', 'contractStart', 'contractFY'].forEach(k => { if (d[k] !== undefined) setSetting_(k, d[k]); });
        renumber_();
        return json_({ ok: true, settings: settings_() });
      }
      /* เจ้าหน้าที่บันทึก/แก้ไขนัดลงนามเอง (บริษัทติดต่อแขวงฯ โดยตรง) — เลือกวันได้อิสระ เลขที่สัญญาเว้นว่าง = ออกเลขอัตโนมัติตามลำดับวันเวลานัด */
      if (d.action === 'staffBook') {
        const f = d.form || {};
        if (!/^\d{4}-\d{2}-\d{2}$/.test(String(f.date || ''))) throw new Error('กรุณาระบุวันที่ลงนามสัญญา');
        if (!/^\d{1,2}:\d{2}$/.test(String(f.time || ''))) throw new Error('กรุณาระบุเวลา');
        const proj = rows_('projects').find(x => x.projectId === d.projectId);
        const all = activeBookings_();
        let b = all.find(x => x.projectId === d.projectId);
        const clash = all.find(x => x.date === f.date && x.time === f.time && (!b || x.bookingId !== b.bookingId));
        if (clash && !d.force) throw new Error('CLASH:ช่วงเวลานี้มีนัดของโครงการอื่นแล้ว');
        b = Object.assign(b || { bookingId: uid_(), projectId: d.projectId, createdAt: now_(), status: 'จองแล้ว', confirmed: '', files: '[]', source: 'staff' }, {
          date: f.date, time: f.time, company: (proj && proj.contractor) || f.company || '', contactName: f.contactName || '', phone: f.phone || '', email: f.email || '',
          poa: f.poa === 'yes' ? 'มอบอำนาจ' : 'ไม่มอบอำนาจ', signerName: f.signerName || '', signerSurname: f.signerSurname || '', signerPosition: f.signerPosition || '',
          secType: f.secType || '', delivery: f.delivery === 'online' ? 'online' : 'walkin', updatedAt: now_()
        });
        const no = String(f.contractNo || '').trim();
        if (no) { b.contractNo = no; const m = no.match(/\d+/); b.seq = m ? +m[0] : ''; }
        if (no) { b.confirmed = 'Y'; b.status = 'ยืนยันแล้ว'; }
        else { b.confirmed = ''; b.status = 'จองแล้ว'; } // ให้ renumber_ ออกเลขตามลำดับก่อน แล้วค่อยยืนยัน
        write_('bookings', b); renumber_();
        let after = rows_('bookings').find(x => x.bookingId === b.bookingId);
        if (!no && f.confirm) { after.confirmed = 'Y'; after.status = 'ยืนยันแล้ว'; write_('bookings', after); after = rows_('bookings').find(x => x.bookingId === b.bookingId); }
        const mailed = after.confirmed === 'Y' && f.notify ? notify_(after, 'confirm') : false;
        return json_({ ok: true, booking: after, mailed: mailed });
      }
      if (d.action === 'confirm' || d.action === 'unconfirm' || d.action === 'cancel') {
        const b = rows_('bookings').find(x => x.bookingId === d.bookingId);
        if (!b) throw new Error('ไม่พบรายการจอง');
        if (d.action === 'confirm') { b.confirmed = 'Y'; b.status = 'ยืนยันแล้ว'; if (d.contractNo) b.contractNo = d.contractNo; }
        if (d.action === 'unconfirm') { b.confirmed = ''; b.status = 'จองแล้ว'; }
        if (d.action === 'cancel') { b.status = 'ยกเลิก'; b.confirmed = ''; }
        b.updatedAt = now_(); write_('bookings', b); renumber_();
        const after = rows_('bookings').find(x => x.bookingId === d.bookingId);
        const mailed = d.action === 'unconfirm' ? false : notify_(after, d.action);
        return json_({ ok: true, mailed: mailed, email: after.email || '' });
      }
      throw new Error('ไม่รู้จักคำสั่ง');
    } finally { lock.releaseLock(); }
  } catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}

/* ---------------- called from Booking.html ---------------- */
function getBookingInfo(projectId, token) {
  const p = project_(projectId, token);
  const all = activeBookings_();
  const mine = all.find(b => b.projectId === projectId) || null;
  const taken = {};
  all.forEach(b => { if (!mine || b.bookingId !== mine.bookingId) taken[b.date + ' ' + b.time] = true; });
  const t = today_(), nowHM = Utilities.formatDate(new Date(), TZ, 'HH:mm');
  const days = p.dates.filter(d => d >= t).map(d => ({ date: d, times: times_(p).map(tm => ({ time: tm, free: !taken[d + ' ' + tm] && !(d === t && tm <= nowHM) })) }));
  if (mine) mine.files = mine.files ? JSON.parse(mine.files) : [];
  return { project: { name: p.name, contractor: p.contractor, inviteNo: p.inviteNo, office: p.office, docs: p.docs, note: p.note, secAmount: p.secAmount, stamp: p.stamp, duration: p.duration, warrantyYears: p.warrantyYears, extraDays: p.extraDays, beneficiary: p.beneficiary, secTypes: SEC_TYPES, secLater: SEC_LATER }, days: days, booking: mine, maxMB: MAX_FILE_MB };
}

function uploadFile(projectId, token, docKey, fileName, mime, b64) {
  const p = project_(projectId, token);
  /* อนุญาตเฉพาะ PDF และรูปภาพ · จำกัดจำนวนอัปโหลดต่อโครงการ (กันการส่งไฟล์ถล่มระบบ) */
  if (!/^(application\/pdf|image\/(png|jpe?g|gif|webp|heic|heif))$/i.test(String(mime || '')) && !/\.(pdf|png|jpe?g|gif|webp|heic|heif)$/i.test(String(fileName || ''))) throw new Error('แนบได้เฉพาะไฟล์ PDF หรือรูปภาพ');
  const cache = CacheService.getScriptCache(), uk = 'up:' + projectId, nUp = +cache.get(uk) || 0;
  if (nUp >= 60) throw new Error('อัปโหลดไฟล์มากเกินไป กรุณารอ 1 ชั่วโมงแล้วลองใหม่ หรือติดต่อเจ้าหน้าที่');
  cache.put(uk, String(nUp + 1), 3600);
  fileName = String(fileName || 'file').replace(/[\\/:*?"<>|]+/g, '_').slice(0, 120);
  const bytes = Utilities.base64Decode(b64);
  const lim = docKey === 'รวม' ? 20 : MAX_FILE_MB; // ไฟล์เอกสารรวม (แนบรวมเป็นไฟล์เดียว) ได้ถึง 20 MB
  if (bytes.length > lim * 1024 * 1024) throw new Error('ไฟล์ใหญ่เกิน ' + lim + ' MB');
  const it = DriveApp.getFoldersByName(ROOT_FOLDER);
  const root = it.hasNext() ? it.next() : DriveApp.createFolder(ROOT_FOLDER);
  const fname = (p.inviteNo || projectId) + ' ' + String(p.name || '').slice(0, 60);
  const it2 = root.getFoldersByName(fname);
  const folder = it2.hasNext() ? it2.next() : root.createFolder(fname);
  const f = folder.createFile(Utilities.newBlob(bytes, mime || 'application/octet-stream', docKey + ' - ' + fileName));
  return { docKey: docKey, name: fileName, id: f.getId(), url: f.getUrl() };
}

function submitBooking(projectId, token, form) {
  const p = project_(projectId, token);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (!p.dates.includes(form.date)) throw new Error('วันที่นี้ไม่อยู่ในช่วงที่จองได้');
    if (!times_(p).includes(form.time)) throw new Error('เวลานี้จองไม่ได้');
    if (form.date < today_()) throw new Error('วันที่ผ่านมาแล้ว');
    if (!form.contactName || !form.phone) throw new Error('กรุณากรอกชื่อผู้ติดต่อและเบอร์โทร');
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(form.email || '').trim())) throw new Error('กรุณากรอกอีเมลให้ถูกต้อง เพื่อรับแจ้งผลการยืนยันนัด');
    if (form.poa !== 'yes' && (!form.signerName || !form.signerSurname || !form.signerPosition)) throw new Error('ไม่มอบอำนาจ กรุณาระบุชื่อ นามสกุล และตำแหน่งผู้ลงนามในสัญญา');
    const all = activeBookings_();
    let mine = all.find(b => b.projectId === projectId);
    if (mine && mine.confirmed === 'Y' && (mine.date !== form.date || mine.time !== form.time)) throw new Error('เจ้าหน้าที่ยืนยันวันนัดและเลขที่สัญญาแล้ว ถ้าต้องการเปลี่ยนวัน กรุณาติดต่อเจ้าหน้าที่');
    if (all.some(b => b.date === form.date && b.time === form.time && (!mine || b.bookingId !== mine.bookingId))) throw new Error('ช่วงเวลานี้มีผู้จองแล้ว กรุณาเลือกเวลาอื่น');
    const files = (mine && mine.files ? JSON.parse(mine.files) : []).filter(f => !(form.files || []).some(n => n.docKey === f.docKey)).concat(form.files || []);
    if (SEC_TYPES.indexOf(form.secType) < 0) throw new Error('กรุณาเลือกประเภทหลักประกันสัญญา');
    const required = p.docs.filter(d => d.required && (d.key !== 'poa' || form.poa === 'yes') && (d.key !== 'sec' || (form.secType !== 'เงินสด' && SEC_LATER.indexOf(form.secType) < 0)));
    const walkin = form.delivery === 'walkin'; // บริษัทเลือกนำเอกสารมาส่งที่แขวงฯ ด้วยตนเอง
    const missing = walkin ? [] : required.filter(d => !files.some(f => f.docKey === d.key));
    if (missing.length) throw new Error('ยังไม่ได้แนบ: ' + missing.map(d => d.label).join(', '));
    const b = Object.assign(mine || { bookingId: uid_(), projectId: projectId, createdAt: now_(), status: 'จองแล้ว', confirmed: '' }, {
      date: form.date, time: form.time, company: p.contractor, contactName: form.contactName, phone: form.phone, email: form.email || '',
      poa: form.poa === 'yes' ? 'มอบอำนาจ' : 'ไม่มอบอำนาจ', signerName: form.signerName || '', signerSurname: form.signerSurname || '',
      signerPosition: form.signerPosition || '', secType: form.secType, files: JSON.stringify(files), updatedAt: now_(), delivery: walkin ? 'walkin' : 'online', source: (mine && mine.source) || 'online'
    });
    write_('bookings', b);
    renumber_();
    const saved = rows_('bookings').find(x => x.bookingId === b.bookingId);
    if (!mine) notify_(saved, 'booked');
    return { bookingId: saved.bookingId, date: saved.date, time: saved.time, contractNo: saved.contractNo, confirmed: saved.confirmed === 'Y' };
  } finally { lock.releaseLock(); }
}

/* แจ้งบริษัททางอีเมล: booked = รับการจอง, confirm = ยืนยันนัดและเลขที่สัญญา, cancel = ยกเลิก */
function addDays_(iso, n) { const d = new Date(iso + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function addYears_(iso, n) { const y = +iso.slice(0, 4) + n, m = iso.slice(5, 7); let dd = +iso.slice(8, 10); if (m === '02' && dd === 29 && !((y % 4 === 0 && y % 100 !== 0) || y % 400 === 0)) dd = 28; return y + '-' + m + '-' + String(dd).padStart(2, '0'); }
function thDate_(iso) { if (!iso) return ''; const M = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม']; return (+iso.slice(8, 10)) + ' ' + M[+iso.slice(5, 7) - 1] + ' ' + (+iso.slice(0, 4) + 543); }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]); }
function notify_(b, kind) {
  try {
    if (!b || !b.email) return false;
    const p = project_(b.projectId);
    const files = b.files ? JSON.parse(b.files) : [];
    const miss = p.docs.filter(d => d.required && !files.some(f => f.docKey === d.key) && (d.key !== 'poa' || b.poa === 'มอบอำนาจ') && !(d.key === 'sec' && b.secType === 'เงินสด'));
    const dur = +p.duration || 0, wy = p.warrantyYears === '' ? 2 : +p.warrantyYears, ex = p.extraDays === '' ? 30 : +p.extraDays;
    const gTo = dur ? addDays_(addYears_(addDays_(b.date, dur), wy), ex) : '';
    const link = ScriptApp.getService().getUrl() + '?p=' + encodeURIComponent(p.projectId) + '&t=' + p.token;
    const title = { booked: 'ได้รับการจองวันลงนามสัญญาแล้ว (รอเจ้าหน้าที่ยืนยัน)', confirm: 'ยืนยันวันนัดลงนามสัญญาและเลขที่สัญญาแล้ว', cancel: 'ยกเลิกการจองวันลงนามสัญญา' }[kind];
    if (!title) return false;
    const row = (k, v) => v ? '<tr><td style="padding:4px 12px 4px 0;color:#76615f;vertical-align:top;white-space:nowrap">' + k + '</td><td style="padding:4px 0">' + v + '</td></tr>' : '';
    let html = '<div style="font-family:Sarabun,Tahoma,sans-serif;font-size:15px;color:#2a1a1c;max-width:620px">'
      + '<div style="background:#7a1f2b;color:#fff;padding:14px 16px;border-radius:8px 8px 0 0"><b style="font-size:17px">' + title + '</b><br>' + esc_(p.office) + '</div>'
      + '<div style="border:1px solid #e8dcda;border-top:0;padding:14px 16px;border-radius:0 0 8px 8px"><p>เรียน ' + esc_(b.company) + ' (คุณ' + esc_(b.contactName) + ')</p>'
      + (kind === 'cancel' ? '<p>เจ้าหน้าที่ได้ยกเลิกการจองวันลงนามสัญญาของงานด้านล่าง กรุณาเปิดลิงก์เดิมเพื่อจองใหม่ หรือติดต่อเจ้าหน้าที่</p>' : '')
      + '<table style="border-collapse:collapse">' + row('งาน', esc_(p.name)) + row('ประกวดราคา', esc_(p.inviteNo))
      + (kind !== 'cancel' ? row('วันนัดลงนาม', '<b>' + thDate_(b.date) + ' เวลา ' + String(b.time).replace(':', '.') + ' น.</b>') + row('เลขที่สัญญา', '<b>' + esc_(b.contractNo) + '</b>' + (kind === 'confirm' ? '' : ' (เบื้องต้น อาจเปลี่ยนตามลำดับเวลานัด)'))
        + row('ผู้ลงนาม', b.poa === 'มอบอำนาจ' ? 'ผู้รับมอบอำนาจ (ตามหนังสือมอบอำนาจ)' : esc_(b.signerName + ' ' + b.signerSurname + ' ตำแหน่ง ' + b.signerPosition))
        + row('หลักประกันสัญญา', esc_(b.secType) + (p.secAmount ? ' จำนวน ' + Number(p.secAmount).toLocaleString('th-TH') + ' บาท' : ''))
        + row('ระยะค้ำประกัน', gTo ? 'ตั้งแต่ ' + thDate_(b.date) + ' ถึง <b>' + thDate_(gTo) + '</b>' : '') : '')
      + '</table>'
      + (kind !== 'cancel' && miss.length ? '<div style="margin-top:12px;padding:10px 12px;background:#fde6e3;color:#9d2a1f;border-radius:8px"><b>ยังไม่ได้แนบเอกสาร:</b> ' + miss.map(d => esc_(d.label)).join(', ') + '<br>กรุณาแนบผ่านลิงก์ด้านล่างก่อนวันลงนามสัญญา</div>' : '')
      + (kind === 'confirm' ? '<p>กรุณามาลงนามในสัญญาตามวันและเวลาข้างต้น' + (p.note ? ' · ' + esc_(p.note) : '') + '</p>' : '')
      + '<p><a href="' + link + '" style="display:inline-block;background:#7a1f2b;color:#fff;padding:10px 16px;border-radius:8px;text-decoration:none">เปิดหน้าการจอง / แนบเอกสาร</a></p>'
      + '<p style="color:#76615f;font-size:13px">อีเมลนี้ส่งอัตโนมัติจากระบบจองวันลงนามสัญญา ' + esc_(p.office) + ' · หากมีข้อสงสัยกรุณาติดต่อเจ้าหน้าที่</p></div></div>';
    MailApp.sendEmail({ to: b.email, subject: '[' + (p.office || 'จองลงนามสัญญา') + '] ' + title + ' · ' + String(p.name || '').slice(0, 60), htmlBody: html, name: p.office || 'ระบบจองลงนามสัญญา' });
    return true;
  } catch (e) { Logger.log('ส่งอีเมลไม่สำเร็จ: ' + e); return false; }
}

/* แนบเอกสารเพิ่มภายหลัง (เช่น หนังสือค้ำประกันจากธนาคาร) ใช้ได้แม้เจ้าหน้าที่ยืนยันแล้ว */
function attachFiles(projectId, token, newFiles) {
  project_(projectId, token);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const mine = activeBookings_().find(b => b.projectId === projectId);
    if (!mine) throw new Error('ยังไม่มีการจอง');
    const old = mine.files ? JSON.parse(mine.files) : [];
    if (mine.confirmed === 'Y' && (newFiles || []).some(n => old.some(f => f.docKey === n.docKey))) throw new Error('เจ้าหน้าที่ยืนยันการจองแล้ว ไม่สามารถแก้ไขไฟล์ที่แนบไว้ได้ แนบได้เฉพาะเอกสารที่ยังขาด · หากต้องแก้ไข กรุณาติดต่อเจ้าหน้าที่');
    const files = old.filter(f => !(newFiles || []).some(n => n.docKey === f.docKey)).concat(newFiles || []);
    mine.files = JSON.stringify(files); mine.updatedAt = now_(); write_('bookings', mine);
    return files;
  } finally { lock.releaseLock(); }
}

/* Run ครั้งแรกจากหน้า Apps Script เพื่อสร้างชีตและอนุญาตสิทธิ์ */
function setup() {
  sheet_('projects'); sheet_('bookings'); sheet_('settings'); sheet_('users'); sheet_('store'); secret_(); docRoot_();
  Logger.log('โควตาอีเมลวันนี้: ' + MailApp.getRemainingDailyQuota());
  const it = DriveApp.getFoldersByName(ROOT_FOLDER); if (!it.hasNext()) DriveApp.createFolder(ROOT_FOLDER);
  if (!keyStrong_()) Logger.log('คำเตือน: ADMIN_KEY สั้นกว่า 16 ตัวหรือยังไม่ได้เปลี่ยน · การใช้รหัสเจ้าหน้าที่จะถูกปิด');
  Logger.log('พร้อมใช้งาน · ขั้นต่อไป: Deploy > New deployment > Web app');
}

/* ลบ (ย้ายไปถังขยะ) ไฟล์ที่บริษัทแนบตอนจอง ที่เก่ากว่า FILE_RETAIN_DAYS วัน · ข้อมูลการจองในชีตยังอยู่ */
function purgeOldBookingFiles() {
  if (!FILE_RETAIN_DAYS) { Logger.log('FILE_RETAIN_DAYS = 0 · ไม่ลบไฟล์'); return; }
  const cut = Date.now() - FILE_RETAIN_DAYS * 864e5;
  const it = DriveApp.getFoldersByName(ROOT_FOLDER); if (!it.hasNext()) return;
  let n = 0;
  const walk = f => { const fs = f.getFiles(); while (fs.hasNext()) { const x = fs.next(); if (x.getDateCreated().getTime() < cut) { x.setTrashed(true); n++; } } const sub = f.getFolders(); while (sub.hasNext()) walk(sub.next()); };
  walk(it.next());
  Logger.log('ย้ายไฟล์ไปถังขยะ ' + n + ' ไฟล์');
}
/* รันครั้งเดียว: ตั้งให้ purgeOldBookingFiles ทำงานทุกวันเวลาประมาณ 02.00 น. */
function setupPurgeTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'purgeOldBookingFiles').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('purgeOldBookingFiles').timeBased().everyDays(1).atHour(2).create();
  Logger.log('ตั้งเวลาลบไฟล์อัตโนมัติแล้ว');
}
