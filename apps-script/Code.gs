/**
 * Snap Booth — หลังบ้าน (Google Apps Script + Google Sheet + Google Drive)
 *
 * ติดตั้ง (ทำครั้งเดียว)
 *   1) script.google.com → โปรเจกต์ใหม่ → วางโค้ดนี้ทั้งหมดแทนของเดิม → บันทึก
 *   2) เลือกฟังก์ชัน setup แล้วกด "เรียกใช้" → อนุญาตสิทธิ์ (Sheet + Drive)
 *      ระบบจะสร้างชีต "Snap Booth — ข้อมูลคิว" และโฟลเดอร์ "Snap Booth — รูปภาพ" ใน Drive ให้เอง
 *   3) ทำให้ใช้งานได้ → การทำให้ใช้งานได้รายการใหม่ → ประเภท "เว็บแอป"
 *      เรียกใช้ในฐานะ: ฉัน · ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน → คัดลอก URL ที่ลงท้าย /exec
 *
 * รหัสผู้ดูแล (PIN) ตั้งจากหน้าเว็บครั้งแรก — ถ้าลืม ให้ลบ STAFF_PIN ใน
 * การตั้งค่าโปรเจกต์ → คุณสมบัติของสคริปต์ แล้วตั้งใหม่จากหน้าเว็บ
 */

const Q_HEAD = ['n', 'name', 'status', 'ord', 'createdAt', 'startedAt', 'doneAt', 'key', 'galleryId'];
const G_HEAD = ['id', 'at', 'no', 'name', 'key', 'fileId', 'layout', 'thumb'];
const P = PropertiesService.getScriptProperties();

function setup() {
  const s = book_();
  folder_();
  Logger.log('พร้อมใช้งาน · ชีต: ' + s.getUrl() + ' · โฟลเดอร์: ' + folder_().getUrl());
}

/* ---------------- storage ---------------- */
function book_() {
  let id = P.getProperty('SHEET_ID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Snap Booth — ข้อมูลคิว');
    const q = ss.getSheets()[0]; q.setName('คิว'); q.appendRow(Q_HEAD); q.setFrozenRows(1);
    const g = ss.insertSheet('รูปภาพ'); g.appendRow(G_HEAD); g.setFrozenRows(1);
    const st = ss.insertSheet('ตั้งค่า'); st.appendRow(['key', 'value']); st.appendRow(['selfTicket', false]);
    P.setProperty('SHEET_ID', ss.getId());
    P.setProperty('SEQ', '0');
  }
  return ss;
}
function folder_() {
  const id = P.getProperty('FOLDER_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = DriveApp.createFolder('Snap Booth — รูปภาพ');
  P.setProperty('FOLDER_ID', f.getId());
  return f;
}
function dayFolder_(day) {
  const root = folder_(), it = root.getFoldersByName(day);
  return it.hasNext() ? it.next() : root.createFolder(day);
}
const sh_ = name => book_().getSheetByName(name);
function rows_(name) {
  const s = sh_(name), v = s.getDataRange().getValues(), head = v.shift();
  return v.map((r, i) => { const o = { _row: i + 2 }; head.forEach((h, j) => o[h] = r[j]); return o; });
}
function setting_(key) {
  const r = rows_('ตั้งค่า').find(x => x.key === key);
  return r ? r.value : null;
}
function setSetting_(key, val) {
  const s = sh_('ตั้งค่า'), r = rows_('ตั้งค่า').find(x => x.key === key);
  if (r) s.getRange(r._row, 2).setValue(val); else s.appendRow([key, val]);
}
function setCells_(row, obj) {
  const s = sh_('คิว');
  Object.keys(obj).forEach(k => { const c = Q_HEAD.indexOf(k); if (c >= 0) s.getRange(row, c + 1).setValue(obj[k] === null ? '' : obj[k]); });
}
const num = v => (v === '' || v === null || v === undefined) ? null : Number(v);
const secret_ = (n) => { const a = 'abcdefghijkmnpqrstuvwxyz23456789'; let s = ''; for (let i = 0; i < (n || 10); i++) s += a[Math.floor(Math.random() * a.length)]; return s; };
const qNo_ = n => 'A' + ('00' + n).slice(-3);

/* ---------------- public state (cached 2 s) ---------------- */
function state_(fresh) {
  const c = CacheService.getScriptCache();
  if (!fresh) { const hit = c.get('state'); if (hit) return JSON.parse(hit); }
  const items = rows_('คิว').map(r => ({
    n: num(r.n), name: String(r.name), status: String(r.status), ord: num(r.ord),
    createdAt: num(r.createdAt), startedAt: num(r.startedAt), doneAt: num(r.doneAt), g: String(r.galleryId || ''),
  })).filter(i => i.n).sort((a, b) => a.ord - b.ord);
  const st = { ok: true, now: Date.now(), items: items, settings: { selfTicket: setting_('selfTicket') === true } };
  try { c.put('state', JSON.stringify(st), 2); } catch (e) {}
  return st;
}
const bust_ = () => CacheService.getScriptCache().remove('state');

/* ---------------- HTTP ---------------- */
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet(e) {
  const p = e.parameter || {};
  try {
    if (p.a === 'state') return out_(state_());
    if (p.a === 'photo') return out_(photoByKey_(String(p.k || '')));
    return out_({ ok: true, app: 'snapbooth' });
  } catch (err) { return out_({ ok: false, error: String(err.message || err) }); }
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: 'bad json' }); }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const res = route_(b);
    return out_(res);
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally { try { lock.releaseLock(); } catch (e) {} }
}

function isStaff_(pin) { const p = P.getProperty('STAFF_PIN'); return !!p && String(pin || '') === p; }

function route_(b) {
  const a = b.a;
  // ---- anyone ----
  if (a === 'hasPin') return { ok: true, hasPin: !!P.getProperty('STAFF_PIN') };
  if (a === 'setPin') {
    if (P.getProperty('STAFF_PIN')) return { ok: false, error: 'มีรหัสผู้ดูแลอยู่แล้ว' };
    const pin = String(b.pin || '');
    if (pin.length < 4) return { ok: false, error: 'รหัสต้องมีอย่างน้อย 4 ตัว' };
    P.setProperty('STAFF_PIN', pin); return { ok: true };
  }
  if (a === 'ticket') {
    const staff = isStaff_(b.pin);
    if (!staff && setting_('selfTicket') !== true) return { ok: false, error: 'ตอนนี้รับบัตรคิวได้ที่ตู้เท่านั้น' };
    return ticket_(String(b.name || ''), staff && b.shooting);
  }
  // ---- staff only ----
  if (!isStaff_(b.pin)) return { ok: false, error: 'รหัสผู้ดูแลไม่ถูกต้อง', auth: false };
  if (a === 'auth') return { ok: true, sheet: book_().getUrl(), folder: folder_().getUrl() };
  if (a === 'next') return next_();
  if (a === 'start') return start_(num(b.n));
  if (a === 'skip') return skip_(num(b.n));
  if (a === 'remove') return remove_(num(b.n));
  if (a === 'reset') return reset_();
  if (a === 'settings') { setSetting_('selfTicket', !!b.selfTicket); bust_(); return state_(true); }
  if (a === 'save') return save_(b);
  if (a === 'gallery') return gallery_();
  if (a === 'delPhoto') return delPhoto_(String(b.id || ''));
  return { ok: false, error: 'unknown action' };
}

/* ---------------- queue ---------------- */
function ticket_(name, shooting) {
  book_();
  const n = Number(P.getProperty('SEQ') || 0) + 1;
  P.setProperty('SEQ', String(n));
  const now = Date.now(), k = secret_(10);
  name = name.trim().slice(0, 30) || 'ลูกค้า';
  if (shooting) rows_('คิว').filter(r => r.status === 'shooting').forEach(r => setCells_(r._row, { status: 'waiting', startedAt: null }));
  sh_('คิว').appendRow([n, name, shooting ? 'shooting' : 'waiting', n, now, shooting ? now : '', '', k, '']);
  bust_();
  const st = state_(true);
  st.ticket = { n: n, name: name, k: k, createdAt: now };
  return st;
}
const maxOrd_ = rs => rs.reduce((m, r) => Math.max(m, num(r.ord) || 0), 0);
function next_() {
  const rs = rows_('คิว').sort((a, b) => a.ord - b.ord);
  const cur = rs.find(r => r.status === 'shooting');
  if (cur) setCells_(cur._row, { status: 'waiting', startedAt: null, ord: maxOrd_(rs) + 1 });
  const nx = rs.find(r => r.status === 'waiting' && r !== cur);
  if (nx) setCells_(nx._row, { status: 'shooting', startedAt: Date.now() });
  bust_();
  const st = state_(true); st.called = nx ? num(nx.n) : null; return st;
}
function start_(n) {
  const rs = rows_('คิว');
  rs.filter(r => r.status === 'shooting' && num(r.n) !== n).forEach(r => setCells_(r._row, { status: 'waiting', startedAt: null }));
  const it = rs.find(r => num(r.n) === n);
  if (it) setCells_(it._row, { status: 'shooting', startedAt: Date.now() });
  bust_(); return state_(true);
}
function skip_(n) {
  const rs = rows_('คิว'), it = rs.find(r => num(r.n) === n);
  if (it) setCells_(it._row, { status: 'waiting', startedAt: null, ord: maxOrd_(rs) + 1 });
  bust_(); return state_(true);
}
function remove_(n) {
  const it = rows_('คิว').find(r => num(r.n) === n);
  if (it) sh_('คิว').deleteRow(it._row);
  bust_(); return state_(true);
}
function reset_() {
  const s = sh_('คิว'), last = s.getLastRow();
  if (last > 1) s.deleteRows(2, last - 1);
  P.setProperty('SEQ', '0');
  bust_(); return state_(true);
}

/* ---------------- photos ---------------- */
function save_(b) {
  const n = num(b.n), rs = rows_('คิว'), it = rs.find(r => num(r.n) === n);
  const k = (it && it.key) ? String(it.key) : secret_(10);
  const m = String(b.img || '').match(/^data:image\/(jpeg|png);base64,(.+)$/);
  if (!m) return { ok: false, error: 'ไม่มีรูป' };
  const at = Number(b.at) || Date.now();
  const day = Utilities.formatDate(new Date(at), 'Asia/Bangkok', 'yyyy-MM-dd');
  const no = String(b.no || (it ? qNo_(n) : 'X'));
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), 'image/' + m[1], no + ' ' + Utilities.formatDate(new Date(at), 'Asia/Bangkok', 'HHmmss') + '.jpg');
  const file = dayFolder_(day).createFile(blob);
  file.setDescription('Snap Booth · คิว ' + no + ' · ' + String(b.name || ''));
  const gid = 'g' + at.toString(36) + secret_(4);
  let thumb = String(b.thumb || '');
  if (thumb.length > 49000) thumb = '';
  sh_('รูปภาพ').appendRow([gid, at, no, String(b.name || ''), k, file.getId(), String(b.layout || ''), thumb]);
  if (it) setCells_(it._row, { status: 'done', doneAt: Date.now(), galleryId: gid, key: k });
  bust_();
  const st = state_(true); st.saved = { id: gid, k: k, fileUrl: file.getUrl() }; return st;
}
function photoByKey_(k) {
  if (!/^[a-z0-9]{6,20}$/.test(k)) return { ok: false, error: 'bad key' };
  const g = rows_('รูปภาพ').find(r => String(r.key) === k);
  if (!g) return { ok: false, error: 'ไม่พบรูป', gone: true };
  try {
    const blob = DriveApp.getFileById(String(g.fileId)).getBlob();
    return { ok: true, no: g.no, name: g.name, at: num(g.at), img: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()) };
  } catch (e) { return { ok: false, error: 'ไม่พบไฟล์รูป', gone: true }; }
}
function gallery_() {
  const list = rows_('รูปภาพ').map(r => ({ id: String(r.id), at: num(r.at), no: String(r.no), name: String(r.name), k: String(r.key), layout: String(r.layout), t: String(r.thumb), fileId: String(r.fileId) }))
    .sort((a, b) => b.at - a.at).slice(0, 120);
  return { ok: true, gallery: list };
}
function delPhoto_(id) {
  const g = rows_('รูปภาพ').find(r => String(r.id) === id);
  if (!g) return { ok: true };
  try { DriveApp.getFileById(String(g.fileId)).setTrashed(true); } catch (e) {}
  sh_('รูปภาพ').deleteRow(g._row);
  return { ok: true };
}
