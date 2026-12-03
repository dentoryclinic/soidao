/**
 * สอยดาว Dentory — บันทึกรางวัล / ตรวจรหัส / ใช้สิทธิ์
 * วางโค้ดนี้ใน Google Sheet > ส่วนขยาย > Apps Script
 * แล้ว Deploy เป็น Web app (Execute as: Me, Who has access: Anyone)
 */
const SHEET_NAME = 'สอยดาว';
const TZ = 'Asia/Bangkok';
const HEAD = ['รหัส', 'รางวัล', 'วันที่สอย', 'ยอดบิล', 'สถานะ', 'วันที่ใช้'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
  }
  return sh;
}

function fmt_(d) {
  return d instanceof Date ? Utilities.formatDate(d, TZ, 'd/M/yyyy HH:mm') : String(d || '');
}

function find_(sh, code) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const vals = sh.getRange(2, 1, n, HEAD.length).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).toUpperCase() === code) return { row: i + 2, v: vals[i] };
  }
  return null;
}

function info_(f) {
  const v = f.v;
  return {
    found: true, code: v[0], prize: v[1], wonAt: fmt_(v[2]), bill: v[3],
    used: v[4] === 'ใช้แล้ว', usedAt: fmt_(v[5])
  };
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const code = String(p.code || '').toUpperCase().trim();
  let out;
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sh = sheet_();
    if (!/^DT-[A-Z0-9]{4,10}$/.test(code)) {
      out = { ok: false, error: 'bad code' };
    } else if (p.action === 'log') {
      if (!find_(sh, code)) sh.appendRow([code, String(p.prize || ''), new Date(), Number(p.bill) || '', 'ยังไม่ใช้', '']);
      out = { ok: true };
    } else if (p.action === 'check') {
      const f = find_(sh, code);
      out = f ? Object.assign({ ok: true }, info_(f)) : { ok: true, found: false };
    } else if (p.action === 'redeem') {
      const f = find_(sh, code);
      if (!f) out = { ok: true, found: false };
      else if (f.v[4] === 'ใช้แล้ว') out = Object.assign({ ok: true, already: true }, info_(f));
      else {
        sh.getRange(f.row, 5, 1, 2).setValues([['ใช้แล้ว', new Date()]]);
        out = Object.assign({ ok: true }, info_(find_(sh, code)));
      }
    } else {
      out = { ok: false, error: 'unknown action' };
    }
  } catch (err) {
    out = { ok: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
