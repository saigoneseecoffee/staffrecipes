// Saigonesee Tem — danh sách món chung cho app in tem.
// Dán vào: Google Sheet "Saigonesee Tem - Danh sách món" > Extensions > Apps Script (thay hết code cũ).
// Deploy > New deployment > Web app: Execute as = Me, Who has access = Anyone.
// Sheet tab "Món": A Tên tiếng Anh | B Tên tiếng Việt | C Hạn dùng | D Đơn vị (ngày/giờ) | E Bảo quản | F Nhóm | G Người thêm | H Ngày thêm

const TAB = 'Món';

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'jobs' && p.topic) return out_({ ok: true, now: Date.now(), jobs: readJobs_(p.topic, Number(p.since) || 0) });
  return out_({ ok: true, items: readItems_() });
}

function doPost(e) {
  let d = {};
  try { d = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) {}
  if (d.action === 'job' && d.topic && d.job) {
    return out_({ ok: true, id: pushJob_(String(d.topic), d.job) });
  }
  if (d.action === 'log' && d.item) {
    logPrint_(d);
    return out_({ ok: true });
  }
  if (d.action === 'add' && d.item) {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try { upsert_(d.item, d.by); } finally { lock.releaseLock(); }
  }
  return out_({ ok: true, items: readItems_() });
}

function sheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB);
}

function readItems_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 6).getValues()
    .filter(r => String(r[0]).trim() && Number(r[2]) > 0)
    .map(r => [
      String(r[0]).trim(),
      String(r[1] || '').trim(),
      String(Number(r[2])),
      String(r[3]).trim().toLowerCase().startsWith('g') ? 'h' : 'd',
      String(r[4] || 'Fridge').trim(),
      String(r[5] || 'Khác').trim()
    ]);
}

function upsert_(it, by) {
  const en = String(it[0] || '').trim().slice(0, 60);
  const n = Math.round(Number(it[2]));
  if (!en || !(n > 0 && n < 1000)) return;
  const row = [
    en,
    String(it[1] || '').trim().slice(0, 60),
    n,
    it[3] === 'h' ? 'giờ' : 'ngày',
    ['Fridge', 'Room temp', 'Freezer'].indexOf(it[4]) >= 0 ? it[4] : 'Fridge',
    String(it[5] || 'Khác').trim().slice(0, 30)
  ];
  const sh = sheet_();
  const last = sh.getLastRow();
  const names = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]).trim().toLowerCase()) : [];
  const i = names.indexOf(en.toLowerCase());
  if (i >= 0) {
    sh.getRange(i + 2, 1, 1, 6).setValues([row]);
  } else {
    const today = Utilities.formatDate(new Date(), 'America/New_York', 'yyyy-MM-dd');
    sh.appendRow(row.concat([String(by || '').slice(0, 20), "'" + today]));
  }
}

// Nhật ký tem đã in (tablet Trạm In gửi lên sau mỗi lần in xong)
function logPrint_(d) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Nhật ký in');
  if (!sh) { sh = ss.insertSheet('Nhật ký in'); sh.appendRow(['Thời gian in', 'Món', 'Người làm', 'Số tem', 'Hạn dùng', 'Tên tiếng Việt']); }
  const it = d.item;
  const c = Math.max(1, Math.min(50, Math.round(Number(d.c) || 1)));
  sh.appendRow([
    new Date(Number(d.t) || Date.now()),
    String(it[0] || '').slice(0, 60),
    String(d.by || '').trim().toUpperCase().slice(0, 20) || '(không tên)',
    c,
    String(d.useBy || '').slice(0, 40),
    String(it[1] || '').slice(0, 60)
  ]);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Hàng chờ tem (dự phòng khi ntfy.sh lỗi): điện thoại gửi tem vào đây, tablet Trạm In hỏi mỗi vài giây.
function qKey_(topic) { return 'q_' + topic.replace(/[^A-Za-z0-9_-]/g, '').slice(0, 60); }
function pushJob_(topic, job) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const c = CacheService.getScriptCache(), k = qKey_(topic), now = Date.now();
    let q = []; try { q = JSON.parse(c.get(k) || '[]'); } catch (err) {}
    q = q.filter(x => now - x.ts < 30 * 60e3).slice(-40);
    const ts = Math.max(now, q.length ? q[q.length - 1].ts + 1 : 0);
    q.push({ ts: ts, job: job });
    c.put(k, JSON.stringify(q), 21600);
    return ts;
  } finally { lock.releaseLock(); }
}
function readJobs_(topic, since) {
  let q = []; try { q = JSON.parse(CacheService.getScriptCache().get(qKey_(topic)) || '[]'); } catch (err) {}
  return q.filter(x => x.ts > since);
}
