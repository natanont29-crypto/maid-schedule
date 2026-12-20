// Backend for the housekeeper schedule page.
// Sheet "weeks": one row per week. Sheet "log": one row per saved change, with who and when.
const SHEET_ID = '19a8k3t4pvNVpgQXZiI_V9Rj5icD-DHcEEkVFVdmvUVo';
const DAYS = ['จ', 'อ', 'พ', 'พฤ', 'ศ', 'ส', 'อา'];
const SLOTS = ['เช้า', 'บ่าย', 'กลางคืน'];
const LOC = { home: 'บ้าน', town: 'ทาวน์เฮ้าส์', off: 'ลา' };

function safe_(x) { return /^[=+\-@]/.test(x) ? "'" + x : x; }

function fmt_(ms) { return Utilities.formatDate(new Date(ms), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm'); }

function ss_() { return SpreadsheetApp.openById(SHEET_ID); }

function weeks_() {
  const ss = ss_();
  let s = ss.getSheetByName('weeks');
  if (!s) {
    s = ss.insertSheet('weeks');
    s.appendRow(['สัปดาห์ (วันจันทร์)', 'วันลา', 'อัปเดตล่าสุด', 'สรุป (เช้า/บ่าย/กลางคืน)', 'data_json']);
    s.setFrozenRows(1);
  }
  const h = s.getRange(1, 6).getValue();
  if (h !== 'แก้ไขล่าสุดโดย') s.getRange(1, 6).setValue('แก้ไขล่าสุดโดย').setFontWeight('bold');
  return s;
}

function log_() {
  const ss = ss_();
  let s = ss.getSheetByName('log');
  if (!s) {
    s = ss.insertSheet('log');
    s.appendRow(['เวลา', 'ผู้แก้ไข', 'สัปดาห์', 'การเปลี่ยนแปลง', 'changes_json', 'time_ms']);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, 6).setFontWeight('bold');
    s.setColumnWidth(4, 520);
  }
  return s;
}

function row_(s, wk) {
  const n = s.getLastRow();
  if (n < 2) return 0;
  const v = s.getRange(2, 1, n - 1, 1).getDisplayValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === wk) return i + 2;
  return 0;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function read_(s, r) {
  if (!r) return null;
  try { return JSON.parse(s.getRange(r, 5).getValue() || 'null'); } catch (err) { return null; }
}

function history_(wk, max) {
  const s = log_(), n = s.getLastRow(), res = [];
  if (n < 2) return res;
  const v = s.getRange(2, 1, n - 1, 6).getValues();
  for (let i = v.length - 1; i >= 0 && res.length < max; i--) {
    if (String(v[i][2]).replace(/^'/, '') !== wk) continue;
    let ch = [];
    try { ch = JSON.parse(v[i][4] || '[]'); } catch (err) {}
    res.push({ t: Number(v[i][5]) || 0, by: String(v[i][1]), ch: ch });
  }
  return res;
}

function doGet(e) {
  const wk = String((e.parameter || {}).wk || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(wk)) return out_({ error: 'bad week' });
  const s = weeks_();
  return out_({ wk: wk, data: read_(s, row_(s, wk)), log: history_(wk, 20) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    const wk = String(b.wk || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(wk)) return out_({ error: 'bad week' });
    const by = String(b.by || '').trim().slice(0, 40);
    if (!by) return out_({ error: 'name required' });
    const d = b.data || {};
    const c = { v: 2, slots: {}, notes: {}, updated: Date.now(), by: by };
    Object.keys(d.slots || {}).forEach(function (k) {
      if (/^[0-6]-[0-2]$/.test(k) && LOC[d.slots[k]]) c.slots[k] = d.slots[k];
    });
    Object.keys(d.notes || {}).forEach(function (k) {
      const t = String(d.notes[k]).slice(0, 200);
      if (/^[0-6]$/.test(k) && t) c.notes[k] = t;
    });

    const s = weeks_();
    const r = row_(s, wk);
    const prev = read_(s, r) || { slots: {}, notes: {} };
    const ch = [];
    for (let i = 0; i < 7; i++) {
      for (let j = 0; j < 3; j++) {
        const a = (prev.slots || {})[i + '-' + j] || '', z = c.slots[i + '-' + j] || '';
        if (a !== z) ch.push([i, j, a, z]);
      }
      const na = (prev.notes || {})[i] || '', nz = c.notes[i] || '';
      if (na !== nz) ch.push([i, 'n', na, nz]);
    }
    if (!ch.length && r) return out_({ ok: true, unchanged: true, data: prev, log: history_(wk, 20) });

    let leave = 0;
    for (let i = 0; i < 7; i++) {
      if (c.slots[i + '-0'] === 'off') leave += 0.5;
      if (c.slots[i + '-1'] === 'off') leave += 0.5;
    }
    const sum = DAYS.map(function (dn, i) {
      return dn + ':' + [0, 1, 2].map(function (j) { return LOC[c.slots[i + '-' + j]] || '-'; }).join('/');
    }).join('  ');
    s.getRange(r || s.getLastRow() + 1, 1, 1, 6)
      .setValues([["'" + wk, leave, "'" + fmt_(c.updated), sum, JSON.stringify(c), safe_(by)]]);

    const txt = ch.map(function (x) {
      if (x[1] === 'n') return DAYS[x[0]] + ' หมายเหตุ: "' + x[2] + '" → "' + x[3] + '"';
      return DAYS[x[0]] + ' ' + SLOTS[x[1]] + ': ' + (LOC[x[2]] || '–') + ' → ' + (LOC[x[3]] || '–');
    }).join(', ');
    log_().appendRow(["'" + fmt_(c.updated), safe_(by), "'" + wk, txt, JSON.stringify(ch), c.updated]);
    return out_({ ok: true, data: c, log: history_(wk, 20) });
  } finally {
    lock.releaseLock();
  }
}
