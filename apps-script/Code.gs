/**
 * สอยดาว Dentory v2 — ลิงก์เฉพาะตัว (ใช้ได้ครั้งเดียว) + สุ่มรางวัลฝั่งเซิร์ฟเวอร์ + ตรวจ/ใช้รหัส
 * วางทับโค้ดเดิมใน Apps Script แล้ว Deploy เวอร์ชันใหม่
 * (ทำให้ใช้งานได้ → จัดการการทำให้ใช้งานได้ → ✏️ → เวอร์ชัน: เวอร์ชันใหม่ → ทำให้ใช้งานได้)
 */
const STAFF_PIN = '1200';          // รหัสพนักงาน (เก็บไว้ฝั่งเซิร์ฟเวอร์ คนไข้มองไม่เห็น)
const TZ = 'Asia/Bangkok';
const SHEET_NAME = 'สอยดาว';
const LINK_SHEET = 'ลิงก์';
const HEAD = ['รหัส', 'รางวัล', 'วันที่สอย', 'ยอดบิล', 'สถานะ', 'วันที่ใช้', 'ลิงก์'];
const LHEAD = ['ลิงก์', 'จำนวนดวง', 'ใช้ไป', 'ยอดบิล', 'ประเภท', 'สร้างเมื่อ'];

// [ชื่อรางวัล (ต้องตรงกับในหน้าเว็บ), น้ำหนักโอกาส]
const PRIZES = [
  ['ส่วนลด 70%', 2],
  ['ส่วนลด 30%', 3],
  ['ส่วนลด 20%', 5],
  ['ส่วนลด 10%', 10],
  ['ส่วนลด 5%', 20],
  ['ชุดทำความสะอาดช่องปาก', 25],
  ['LINE 50 แต้ม', 20],
  ['LINE 100 แต้ม', 5],
  ['ของที่ระลึกจากคลินิก', 10],
];

function getSheet_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); }
  else if (sh.getRange(1, head.length).getValue() === '') sh.getRange(1, 1, 1, head.length).setValues([head]);
  return sh;
}
function rows_(sh, cols) {
  const n = sh.getLastRow() - 1;
  return n < 1 ? [] : sh.getRange(2, 1, n, cols).getValues();
}
function fmt_(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'd/M/yyyy HH:mm') : String(d || ''); }
function rand_(len) {
  const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; let s = '';
  for (let i = 0; i < len; i++) s += A[Math.floor(Math.random() * A.length)];
  return s;
}
function findCode_(sh, code) {
  const v = rows_(sh, HEAD.length);
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).toUpperCase() === code) return { row: i + 2, v: v[i] };
  return null;
}
function findLink_(lsh, t) {
  const v = rows_(lsh, LHEAD.length);
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === t) return { row: i + 2, v: v[i] };
  return null;
}
function results_(sh, t) {
  return rows_(sh, HEAD.length).filter(r => String(r[6]) === t)
    .map(r => ({ code: r[0], prize: r[1], used: r[4] === 'ใช้แล้ว' }));
}
function info_(f) {
  const v = f.v;
  return { found: true, code: v[0], prize: v[1], wonAt: fmt_(v[2]), bill: v[3], used: v[4] === 'ใช้แล้ว', usedAt: fmt_(v[5]) };
}
function drawPrize_() {
  const total = PRIZES.reduce((s, p) => s + p[1], 0);
  let r = Math.random() * total;
  for (const p of PRIZES) { if ((r -= p[1]) < 0) return p[0]; }
  return PRIZES[PRIZES.length - 1][0];
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const a = p.action;
  let out;
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const sh = getSheet_(SHEET_NAME, HEAD);
    const lsh = getSheet_(LINK_SHEET, LHEAD);
    const staff = String(p.pin || '') === STAFF_PIN;
    const t = String(p.t || '').toUpperCase().trim();
    const code = String(p.code || '').toUpperCase().trim();

    if (a === 'auth') {
      out = staff ? { ok: true } : { ok: false, error: 'pin' };

    } else if (a === 'mint') {                         // พนักงานสร้างลิงก์
      if (!staff) out = { ok: false, error: 'pin' };
      else {
        const n = Math.max(1, Math.min(19, Number(p.n) || 0));
        let tok; do { tok = rand_(8); } while (findLink_(lsh, tok));
        lsh.appendRow([tok, n, 0, Number(p.bill) || '', String(p.src || ''), new Date()]);
        out = { ok: true, t: tok, n: n };
      }

    } else if (a === 'open') {                         // คนไข้เปิดลิงก์
      const L = findLink_(lsh, t);
      out = L ? { ok: true, found: true, n: L.v[1], used: L.v[2], results: results_(sh, t) } : { ok: true, found: false };

    } else if (a === 'draw') {                         // สอย 1 ดวง (สุ่มที่นี่)
      const L = findLink_(lsh, t);
      if (!L) out = { ok: true, found: false };
      else if (Number(L.v[2]) >= Number(L.v[1])) out = { ok: true, found: true, done: true, results: results_(sh, t) };
      else {
        const prize = drawPrize_();
        let c; do { c = 'DT-' + rand_(6); } while (findCode_(sh, c));
        sh.appendRow([c, prize, new Date(), L.v[3], 'ยังไม่ใช้', '', t]);
        lsh.getRange(L.row, 3).setValue(Number(L.v[2]) + 1);
        out = { ok: true, found: true, prize: prize, code: c, left: Number(L.v[1]) - Number(L.v[2]) - 1 };
      }

    } else if (a === 'check' || a === 'redeem') {      // พนักงานตรวจ / ใช้รหัส
      if (!staff) out = { ok: false, error: 'pin' };
      else {
        const f = findCode_(sh, code);
        if (!f) out = { ok: true, found: false };
        else if (a === 'check' || f.v[4] === 'ใช้แล้ว') out = Object.assign({ ok: true, already: a === 'redeem' }, info_(f));
        else {
          sh.getRange(f.row, 5, 1, 2).setValues([['ใช้แล้ว', new Date()]]);
          out = Object.assign({ ok: true }, info_(findCode_(sh, code)));
        }
      }

    } else out = { ok: false, error: 'unknown action' };
  } catch (err) {
    out = { ok: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
