/**
 * ระบบโหวต: ประกวดการแต่งกายสนุกสนาน ประจำปี 2569
 * - หน้าโหวต (สำหรับแขก):   <ลิงก์เว็บแอป>
 * - หน้าจอใหญ่ + QR + ผล:   <ลิงก์เว็บแอป>?page=results&key=<ADMIN_KEY>
 * 1 เครื่อง = 1 โหวต (จำเครื่องด้วยรหัสที่เก็บในเบราว์เซอร์ และตรวจซ้ำในชีต)
 */

// ===== ตั้งค่า =====
const ADMIN_KEY = 'party2569';   // << เปลี่ยนเป็นรหัสลับของคุณ (ใช้เปิดหน้าผลโหวต)
const EVENT_TITLE = 'ประกวดการแต่งกายสนุกสนาน ประจำปี 2569';
const CONTESTANTS = [
  { no: 1, th: 'แทน',    en: 'TAN' },
  { no: 2, th: 'หลิน',   en: 'LHIN' },
  { no: 3, th: 'ต้นอ้อ', en: 'TONAOR' },
  { no: 4, th: 'หงส์',   en: 'HONG' },
  { no: 5, th: 'ยูโร',   en: 'EURO' },
  { no: 6, th: 'ทิมมี่', en: 'TIMMY' },
  { no: 7, th: 'เฟิร์น', en: 'FERN' }
];
// ลิงก์หน้าโหวตที่ QR จะพาไป (หน้าบน Vercel) — เว้นว่าง '' ถ้าจะใช้หน้าโหวตของ Apps Script
const VOTE_PAGE_URL = 'https://graph-party.vercel.app';
const VOTE_SHEET = 'Votes';
const SUMMARY_SHEET = 'สรุปผล';
// ====================

function doGet(e) {
  const p = (e && e.parameter) || {};
  const data = JSON.stringify(CONTESTANTS).replace(/</g, '\\u003c');
  if (p.page === 'qr') {
    const q = HtmlService.createTemplateFromFile('QR');
    q.title = EVENT_TITLE;
    q.voteUrl = ScriptApp.getService().getUrl();
    return q.evaluate()
      .setTitle('สแกนเพื่อโหวต – ' + EVENT_TITLE)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  if (p.page === 'results') {
    if (p.key !== ADMIN_KEY) {
      return HtmlService.createHtmlOutput('<p style="font:18px sans-serif;padding:24px">ไม่มีสิทธิ์เข้าหน้านี้</p>');
    }
    const t = HtmlService.createTemplateFromFile('Results');
    t.contestants = data;
    t.title = EVENT_TITLE;
    t.voteUrl = ScriptApp.getService().getUrl();
    t.key = ADMIN_KEY;
    return t.evaluate()
      .setTitle('ผลโหวต – ' + EVENT_TITLE)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  const t = HtmlService.createTemplateFromFile('Vote');
  t.contestants = data;
  t.title = EVENT_TITLE;
  return t.evaluate()
    .setTitle('โหวต – ' + EVENT_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ---------- ฝั่งผู้โหวต ----------
function checkVote(deviceId) {
  const open = isOpen_();
  if (!validId_(deviceId)) return { open: open, voted: false };
  const row = findDevice_(deviceId);
  return { open: open, voted: !!row, choice: row ? row[2] : null };
}

function castVote(deviceId, no) {
  if (!validId_(deviceId)) return { ok: false, reason: 'bad' };
  const c = CONTESTANTS.filter(function (x) { return x.no === Number(no); })[0];
  if (!c) return { ok: false, reason: 'bad' };
  if (!isOpen_()) return { ok: false, reason: 'closed' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const prev = findDevice_(deviceId);
    if (prev) return { ok: false, reason: 'already', choice: prev[2] };
    sheet_(VOTE_SHEET, ['เวลา', 'รหัสเครื่อง', 'หมายเลข', 'ชื่อ'])
      .appendRow([new Date(), deviceId, c.no, c.th + ' (' + c.en + ')']);
    SpreadsheetApp.flush();
    return { ok: true, choice: c.no };
  } finally {
    lock.releaseLock();
  }
}

// ---------- ฝั่งผู้ดูแล ----------
function getResults(key) {
  if (key !== ADMIN_KEY) throw new Error('ไม่มีสิทธิ์');
  const counts = {};
  CONTESTANTS.forEach(function (c) { counts[c.no] = 0; });
  const sh = sheet_(VOTE_SHEET, ['เวลา', 'รหัสเครื่อง', 'หมายเลข', 'ชื่อ']);
  const n = sh.getLastRow() - 1;
  if (n > 0) {
    sh.getRange(2, 3, n, 1).getValues().forEach(function (r) {
      if (counts[r[0]] !== undefined) counts[r[0]]++;
    });
  }
  let total = 0;
  const list = CONTESTANTS.map(function (c) {
    total += counts[c.no];
    return { no: c.no, th: c.th, en: c.en, votes: counts[c.no] };
  });
  return { open: isOpen_(), total: total, list: list };
}

function setOpen(key, open) {
  if (key !== ADMIN_KEY) throw new Error('ไม่มีสิทธิ์');
  PropertiesService.getScriptProperties().setProperty('OPEN', open ? 'yes' : 'no');
  if (!open) writeSummary_();
  return getResults(key);
}

/** เขียนแท็บ "สรุปผล" ในชีต (เรียกอัตโนมัติเมื่อปิดโหวต หรือกดรันเองได้) */
function writeSummary_() {
  const r = getResults(ADMIN_KEY);
  const sorted = r.list.slice().sort(function (a, b) { return b.votes - a.votes || a.no - b.no; });
  const rows = sorted.map(function (c, i) {
    const rank = sorted.findIndex(function (x) { return x.votes === c.votes; }) + 1;
    return [rank, c.no, c.th + ' (' + c.en + ')', c.votes, r.total ? c.votes / r.total : 0];
  });
  const sh = sheet_(SUMMARY_SHEET, []);
  sh.clear();
  sh.getRange(1, 1, 1, 5).setValues([['อันดับ', 'หมายเลข', 'ชื่อ', 'คะแนน', 'ร้อยละ']]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, 5).setValues(rows);
  sh.getRange(2, 5, rows.length, 1).setNumberFormat('0.0%');
  sh.getRange(rows.length + 3, 1, 2, 2).setValues([
    ['รวมทั้งหมด', r.total],
    ['สรุปเมื่อ', new Date()]
  ]);
  sh.autoResizeColumns(1, 5);
}

// ---------- ตัวช่วย ----------
function isOpen_() {
  return PropertiesService.getScriptProperties().getProperty('OPEN') !== 'no';
}

function validId_(id) {
  return typeof id === 'string' && /^[A-Za-z0-9-]{8,64}$/.test(id);
}

function findDevice_(id) {
  const sh = sheet_(VOTE_SHEET, ['เวลา', 'รหัสเครื่อง', 'หมายเลข', 'ชื่อ']);
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const vals = sh.getRange(2, 1, n, 3).getValues();
  for (let i = 0; i < vals.length; i++) if (vals[i][1] === id) return vals[i];
  return null;
}

/** ใช้ชีตที่ผูกกับโปรเจกต์นี้ ถ้าไม่มี (สร้างโปรเจกต์จาก script.google.com) จะสร้างชีตใหม่ให้เอง */
function ss_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('ผลโหวต – ' + EVENT_TITLE);
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

/** กดรันฟังก์ชันนี้ 1 ครั้งก่อน Deploy เพื่ออนุญาตสิทธิ์และดูลิงก์ชีตผลโหวตใน "บันทึกการดำเนินการ" */
function setup() {
  const ss = ss_();
  sheet_(VOTE_SHEET, ['เวลา', 'รหัสเครื่อง', 'หมายเลข', 'ชื่อ']);
  Logger.log('ชีตผลโหวต: ' + ss.getUrl());
}

function sheet_(name, headers) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers.length) {
      sh.appendRow(headers);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  }
  return sh;
}
