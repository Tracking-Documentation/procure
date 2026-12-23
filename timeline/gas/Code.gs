/**
 * Timeline จัดซื้อจัดจ้าง (หาผู้รับจ้าง) — เซิร์ฟเวอร์ข้อมูลกลางบน Google Apps Script + Google Sheet
 * Concept Design by Narama Woraklan
 *
 * ติดตั้ง (ครั้งเดียว):
 *  1. สร้าง Google Sheet ใหม่ → ส่วนขยาย › Apps Script
 *  2. วางไฟล์นี้เป็น Code.gs · เพิ่มไฟล์สคริปต์ชื่อ Seed แล้ววางไฟล์ Seed.gs (ข้อมูลตั้งต้น)
 *     เพิ่มไฟล์ HTML ชื่อ Index แล้ววางไฟล์ Index.html (หน้าเว็บ Timeline · เปิด URL /exec แล้วเห็นหน้าเว็บเลย)
 *  3. เลือกฟังก์ชัน setup → Run → อนุญาตสิทธิ์ (สร้างชีตและนำเข้าข้อมูลเดิม)
 *  4. Deploy › New deployment › Web app · Execute as: Me · Who has access: Anyone → คัดลอก URL /exec
 *  5. ส่ง URL ให้ผู้ดูแลหน้าเว็บใส่ในหน้า Timeline (หรือเปิดหน้าเว็บด้วย ?api=URL ครั้งแรก)
 *  แก้โค้ดภายหลัง: Deploy › Manage deployments › Edit › Version: New version (URL เดิม)
 *
 * สิทธิ์ (ตรวจที่เซิร์ฟเวอร์ ไม่ใช่แค่ล็อกหน้าจอ):
 *  - ทุกคนที่มีลิงก์อ่านได้ ไม่ต้องล็อกอิน
 *  - รหัสผู้ปรับแผน: แก้แผน โครงการ วันหยุด และบันทึกผลได้ทุกช่อง
 *  - รหัสผู้บันทึกผล: บันทึกผลได้เฉพาะช่องใน PROG_FIELDS
 *  เปลี่ยนรหัส: Run ฟังก์ชัน setPasswords (แก้ค่าในฟังก์ชันก่อน) แล้วแจ้งผู้ใช้
 */
const TZ = 'Asia/Bangkok';
const PROG_FIELDS = ['design'];
/* SHA-256 ของรหัสตั้งต้น 1234 และ 2222 · เปลี่ยนด้วย setPasswords() */
const DEF_PW_PLAN = '03ac674216f3e15c761ee1a5e255f067953623c8b388b4459e13f978d7c846f4';
const DEF_PW_PROG = 'edee29f882543b956620b26d0ee0e7e950399b1c4222f5de05e06425b4c995e9';

const SH = { settings: 'settings', projects: 'projects', holidays: 'holidays', progress: 'progress', log: 'log' };
const PCOLS = ['unit', 'id', 'name', 'km', 'amt'];

/* ---------------- sheets ---------------- */
function book_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  if (!id) {
    const a = SpreadsheetApp.getActiveSpreadsheet();
    if (!a) throw new Error('เปิด Apps Script จากเมนู ส่วนขยาย ของ Google Sheet แล้วกด Run ฟังก์ชัน setup ก่อน');
    id = a.getId(); props.setProperty('SHEET_ID', id);
  }
  return SpreadsheetApp.openById(id);
}
function sheet_(name, head) {
  const b = book_(); let s = b.getSheetByName(name);
  if (!s) { s = b.insertSheet(name); }
  if (head && s.getLastRow() === 0) { s.getRange(1, 1, 1, head.length).setValues([head]); s.setFrozenRows(1); }
  s.getRange('A:ZZ').setNumberFormat('@'); /* เก็บเป็นข้อความ กันวันที่ถูกแปลงอัตโนมัติ */
  return s;
}
function pw_() {
  const p = PropertiesService.getScriptProperties();
  return { plan: p.getProperty('PW_PLAN') || DEF_PW_PLAN, prog: p.getProperty('PW_PROG') || DEF_PW_PROG };
}
function sha_(t) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t), Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

/* ---------------- setup ---------------- */
function setup() {
  book_();
  sheet_(SH.settings, ['key', 'value']);
  sheet_(SH.projects, PCOLS);
  sheet_(SH.holidays, ['date', 'name']);
  sheet_(SH.progress, ['key', 'name', 'updatedAt']);
  sheet_(SH.log, ['time', 'who', 'action', 'detail']);
  const s = book_().getSheetByName(SH.settings);
  if (s.getLastRow() <= 1 && typeof SEED !== 'undefined') {
    writePlan_(SEED.plan, SEED.plan.by || '');
    Object.keys(SEED.progress || {}).forEach(k => saveProgRow_(k, SEED.progress[k], true));
    log_('setup', 'import', 'นำเข้าข้อมูลจากระบบเดิม ' + Object.keys(SEED.progress || {}).length + ' โครงการ');
  }
  const d = book_().getSheetByName('Sheet1') || book_().getSheetByName('แผ่น1');
  if (d && d.getLastRow() === 0 && book_().getSheets().length > 1) book_().deleteSheet(d);
  CacheService.getScriptCache().remove('all');
}
/* แก้รหัสในบรรทัดล่างแล้ว Run ฟังก์ชันนี้หนึ่งครั้ง (ลบรหัสออกจากโค้ดหลังรันเสร็จ) */
function setPasswords() {
  const PLAN = '', PROG = '';
  const p = PropertiesService.getScriptProperties();
  if (PLAN) p.setProperty('PW_PLAN', sha_(PLAN));
  if (PROG) p.setProperty('PW_PROG', sha_(PROG));
}

/* ---------------- read ---------------- */
function rows_(name) {
  const s = book_().getSheetByName(name); if (!s || s.getLastRow() < 2) return { head: s ? s.getRange(1, 1, 1, Math.max(1, s.getLastColumn())).getValues()[0] : [], rows: [] };
  const v = s.getRange(1, 1, s.getLastRow(), s.getLastColumn()).getDisplayValues();
  return { head: v[0], rows: v.slice(1) };
}
function readPlan_() {
  const st = {}; rows_(SH.settings).rows.forEach(r => { if (r[0]) st[r[0]] = r[1]; });
  const P = rows_(SH.projects); const ix = PCOLS.map(c => P.head.indexOf(c));
  const projects = P.rows.filter(r => r.some(x => x !== '')).map(r => ({ unit: r[ix[0]] || '', id: r[ix[1]] || '', name: r[ix[2]] || '', km: r[ix[3]] || '', amt: +String(r[ix[4]] || '0').replace(/[^\d.]/g, '') || 0 }));
  const hols = rows_(SH.holidays).rows.filter(r => r[0]).map(r => [r[0], r[1] || '']);
  if (!st.days) return null;
  let days = []; try { days = JSON.parse(st.days); } catch (e) {}
  return { fy: st.fy || '', start: st.start || '', dead: st.dead || '', days, hols, projects, by: st.by || '', updatedAt: +st.updatedAt || 0 };
}
function readProg_() {
  const R = rows_(SH.progress), out = {};
  R.rows.forEach(r => {
    const key = r[0]; if (!key) return;
    const o = { d: {}, n: {}, w: {}, t: {}, name: '', updatedAt: 0 };
    R.head.forEach((h, i) => {
      const v = r[i]; if (i === 0 || v === '') return;
      if (h === 'name') o.name = v;
      else if (h === 'updatedAt') o.updatedAt = +v || 0;
      else if (h.endsWith('_หมายเหตุ')) o.n[h.slice(0, -9)] = v;
      else if (h.endsWith('_ผู้บันทึก')) o.w[h.slice(0, -10)] = v;
      else if (h.endsWith('_เวลา')) o.t[h.slice(0, -5)] = +v || 0;
      else o.d[h] = v;
    });
    out[key] = o;
  });
  return out;
}
function readAll_() {
  const c = CacheService.getScriptCache(), hit = c.get('all');
  if (hit) return hit;
  const s = JSON.stringify({ ok: true, plan: readPlan_(), progress: readProg_(), ts: Date.now() });
  if (s.length < 95000) c.put('all', s, 10);
  return s;
}

/* ---------------- write ---------------- */
function writePlan_(p, who) {
  const s = sheet_(SH.settings, ['key', 'value']);
  const kv = [['fy', p.fy || ''], ['start', p.start || ''], ['dead', p.dead || ''], ['days', JSON.stringify(p.days || [])], ['by', who || ''], ['updatedAt', String(Date.now())]];
  s.getRange(2, 1, Math.max(1, s.getLastRow()), 2).clearContent();
  s.getRange(2, 1, kv.length, 2).setValues(kv);
  const ps = sheet_(SH.projects, PCOLS);
  if (ps.getLastRow() > 1) ps.getRange(2, 1, ps.getLastRow() - 1, Math.max(PCOLS.length, ps.getLastColumn())).clearContent();
  const pr = (p.projects || []).map(x => [x.unit || '', String(x.id || ''), x.name || '', x.km || '', String(x.amt || 0)]);
  if (pr.length) ps.getRange(2, 1, pr.length, PCOLS.length).setValues(pr);
  const hs = sheet_(SH.holidays, ['date', 'name']);
  if (hs.getLastRow() > 1) hs.getRange(2, 1, hs.getLastRow() - 1, 2).clearContent();
  const hr = (p.hols || []).map(h => [String(h[0] || ''), String(h[1] || '')]);
  if (hr.length) hs.getRange(2, 1, hr.length, 2).setValues(hr);
}
function colFor_(s, head, name) {
  let i = head.indexOf(name);
  if (i < 0) { i = head.length; head.push(name); s.getRange(1, i + 1).setValue(name); }
  return i;
}
/* รวมเฉพาะช่องที่ส่งมา (merge) · whole=true เขียนทั้งแถวใหม่ */
function saveProgRow_(key, rec, whole) {
  const s = sheet_(SH.progress, ['key', 'name', 'updatedAt']);
  const head = s.getRange(1, 1, 1, Math.max(3, s.getLastColumn())).getDisplayValues()[0].filter((h, i) => h !== '' || i < 3);
  const keys = s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]) : [];
  let row = keys.indexOf(key) + 2; if (row < 2) { row = s.getLastRow() + 1; s.getRange(row, 1).setValue(key); }
  const set = {};
  const put = (h, v) => { set[colFor_(s, head, h)] = v == null ? '' : String(v); };
  if (whole) head.forEach((h, i) => { if (i > 0) set[i] = ''; });
  if (rec.name) put('name', rec.name);
  Object.keys(rec.d || {}).forEach(m => put(m, rec.d[m]));
  Object.keys(rec.n || {}).forEach(m => put(m + '_หมายเหตุ', rec.n[m]));
  Object.keys(rec.w || {}).forEach(m => put(m + '_ผู้บันทึก', rec.w[m]));
  Object.keys(rec.t || {}).forEach(m => put(m + '_เวลา', rec.t[m]));
  put('updatedAt', Date.now());
  const width = head.length, cur = s.getRange(row, 1, 1, width).getDisplayValues()[0];
  cur[0] = key; Object.keys(set).forEach(i => { cur[+i] = set[i]; });
  s.getRange(row, 1, 1, width).setValues([cur]);
}
function deleteProgRow_(key) {
  const s = book_().getSheetByName(SH.progress); if (!s || s.getLastRow() < 2) return;
  const keys = s.getRange(2, 1, s.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]);
  const i = keys.indexOf(key); if (i >= 0) s.deleteRow(i + 2);
}
function log_(who, action, detail) {
  try { const s = sheet_(SH.log, ['time', 'who', 'action', 'detail']); s.appendRow([Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'), who || '', action, String(detail || '').slice(0, 500)]); } catch (e) {}
}

/* ---------------- web ---------------- */
function json_(o) { return ContentService.createTextOutput(typeof o === 'string' ? o : JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
const TITLE = 'Timeline จัดซื้อจัดจ้าง (หาผู้รับจ้าง) ปีงบประมาณ 2570';
/* เปิด URL /exec ตรง ๆ = หน้าเว็บ Timeline (ไฟล์ Index) · มี ?t= หรือ ?data=1 = ส่งข้อมูล JSON */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.t || p.data) { try { return json_(readAll_()); } catch (err) { return json_({ ok: false, error: String(err) }); } }
  return HtmlService.createHtmlOutputFromFile('Index').setTitle(TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}
/* เรียกจากหน้าเว็บที่เปิดผ่าน Apps Script (google.script.run) */
function apiAll() { return readAll_(); }
function apiPost(s) { let b = {}; try { b = JSON.parse(s || '{}'); } catch (err) { return JSON.stringify({ ok: false, error: 'bad_json' }); } return JSON.stringify(handle_(b)); }
function doPost(e) {
  let b = {}; try { b = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json_({ ok: false, error: 'bad_json' }); }
  return json_(handle_(b));
}
function handle_(b) {
  const P = pw_(), role = b.pw === P.plan ? 'plan' : b.pw === P.prog ? 'prog' : '';
  if (b.action === 'check') return ({ ok: true, role });
  if (!role) return ({ ok: false, error: 'no_permission' });
  const who = String(b.who || '').slice(0, 60);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return ({ ok: false, error: 'busy' });
  try {
    if (b.action === 'setPlan') {
      if (role !== 'plan') return ({ ok: false, error: 'no_permission' });
      const p = b.data || {};
      if (!Array.isArray(p.days) || !Array.isArray(p.projects) || !Array.isArray(p.hols)) return ({ ok: false, error: 'bad_plan' });
      writePlan_(p, who); log_(who, 'แก้แผน', p.projects.length + ' โครงการ');
    } else if (b.action === 'patchProg' || b.action === 'setProg') {
      const key = String(b.key || ''); if (!/^[\w.-]{1,80}$/.test(key)) return ({ ok: false, error: 'bad_key' });
      const rec = b.data || {};
      if (role !== 'plan') {
        if (b.action === 'setProg') return ({ ok: false, error: 'no_permission' });
        const bad = ['d', 'n', 'w', 't'].some(f => Object.keys(rec[f] || {}).some(m => PROG_FIELDS.indexOf(m) < 0));
        if (bad) return ({ ok: false, error: 'no_permission' });
      }
      saveProgRow_(key, rec, b.action === 'setProg');
      log_(who, 'บันทึกผล', key + ' ' + JSON.stringify({ d: rec.d || {}, n: rec.n || {} }));
    } else if (b.action === 'delProg') {
      if (role !== 'plan') return ({ ok: false, error: 'no_permission' });
      deleteProgRow_(String(b.key || '')); log_(who, 'ลบ', b.key);
    } else return ({ ok: false, error: 'bad_action' });
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('all');
    return ({ ok: true, role });
  } finally { lock.releaseLock(); }
}
