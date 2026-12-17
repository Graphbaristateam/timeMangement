/**
 * GRAPH ลงวันหยุดพนักงาน — ที่เก็บข้อมูลกลาง (Google Apps Script)
 * เปิดเว็บได้โดยไม่ต้องมีบัญชี Claude: ทุกคนใช้ลิงก์ Web app เดียวกัน
 *
 * ตั้งรหัส 2 ชุดด้านล่างก่อน Deploy
 *   STAFF_CODE  ให้พนักงาน  → ลงวันหยุด ย้ายกะ/สาขารายวัน ได้
 *   ADMIN_CODE  ให้ผู้จัดการ → แก้พนักงาน สาขา วันหยุด และตั้งค่าได้ด้วย
 */
const STAFF_CODE = 'graph2570';      // ← เปลี่ยนเป็นรหัสพนักงาน
const ADMIN_CODE = 'graph-admin';    // ← เปลี่ยนเป็นรหัสผู้จัดการ

const DATA_ID = '15jfgdJZr-lKv2FGBR2QaUJmYyHeMfM16DrB3HKg1Y2s'; // ชีต "GRAPH ลงวันหยุด – ข้อมูลกลาง"
const TAB = 'planner_data';
const CHUNK = 40000;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ลงวันหยุดพนักงาน GRAPH')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sheet_() {
  const ss = SpreadsheetApp.openById(DATA_ID);
  let s = ss.getSheetByName(TAB);
  if (!s) { s = ss.insertSheet(TAB); s.getRange(1, 1, 1, 3).setValues([['key', 'updated', 'data']]); }
  return s;
}

function role_(code) {
  code = String(code || '');
  if (code && code === ADMIN_CODE) return 'admin';
  if (code && code === STAFF_CODE) return 'staff';
  return '';
}

function readAll_(s) {
  const out = {}, idx = {}, n = s.getLastRow(), w = Math.max(3, s.getLastColumn());
  if (n < 2) return { rows: out, idx, n, w };
  s.getRange(2, 1, n - 1, w).getValues().forEach((r, i) => {
    const key = String(r[0] || '');
    if (!key) return;
    idx[key] = i + 2;
    const txt = r.slice(2).map(String).filter(x => x).map(x => x.charAt(0) === '~' ? x.slice(1) : x).join('');
    try { out[key] = JSON.parse(txt); } catch (e) {}
  });
  return { rows: out, idx, n, w };
}

function applyOp_(cur, o) {
  cur = cur ? JSON.parse(JSON.stringify(cur)) : {};
  if (o.fields) Object.keys(o.fields).forEach(f => { cur[f] = o.fields[f]; });
  if (o.merge) Object.keys(o.merge).forEach(m => {
    cur[m] = cur[m] || {};
    Object.keys(o.merge[m]).forEach(k => {
      const v = o.merge[m][k];
      if (v === null) delete cur[m][k]; else cur[m][k] = v;
    });
  });
  return cur;
}

function write_(s, st, key, obj) {
  const txt = JSON.stringify(obj), parts = [];
  for (let i = 0; i < txt.length; i += CHUNK) parts.push('~' + txt.slice(i, i + CHUNK));
  let r = st.idx[key];
  if (!r) { r = Math.max(st.n, 1) + 1; st.idx[key] = r; st.n = r; }
  const row = [key, new Date().toISOString()].concat(parts);
  const w = Math.max(st.w, row.length);
  while (row.length < w) row.push('');
  st.w = w;
  s.getRange(r, 1, 1, w).setNumberFormat('@').setValues([row]);
}

/** เรียกจากหน้าเว็บด้วย google.script.run.api({...}) */
function api(req) {
  req = req || {};
  const role = role_(req.code);
  if (!role) return { error: 'bad_code' };
  if (req.op === 'login') return { role: role };
  const s = sheet_();
  if (req.op === 'load') return { role: role, rows: readAll_(s).rows };
  if (req.op === 'apply') {
    const ops = req.ops || [];
    if (role !== 'admin' && ops.some(o => o.key === 'cfg')) return { error: 'admin_only' };
    if (ops.some(o => !/^(cfg|m\/\d{4}-\d{2})$/.test(String(o.key)))) return { error: 'bad_key' };
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const st = readAll_(s);
      ops.forEach(o => { const obj = applyOp_(st.rows[o.key], o); st.rows[o.key] = obj; write_(s, st, o.key, obj); });
      SpreadsheetApp.flush();
      return { role: role, rows: st.rows };
    } finally { lock.releaseLock(); }
  }
  return { error: 'bad_op' };
}
