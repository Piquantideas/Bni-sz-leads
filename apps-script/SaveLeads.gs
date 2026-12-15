// China leads intake: receives submissions from the GitHub Pages form,
// saves screenshots to each member's Uploads folder in Google Drive,
// and adds one row per submission to the Intake tab of the China Leads Tracker 2026.
//
// Set up: open the tracker sheet > Extensions > Apps Script, paste this file,
// then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).

const SHEET_ID = '1Z9TZPD9dwmiD0a_vXyQrqEA2YeDS_qYOJeghjIGUhkI';
const TAB = 'Intake';
const FOLDERS = {
  'Celestine Koh': '1rLexlrpmPVz22LPrzx4emTPHGsyZYJc4',
  'Vance Lim': '1An4hT7iOY_YpY0ade6_YSPRzdIDE-9nN',
  'Jim Wong': '1lA6dNzMpXkSdEVVUDu16ErQXxKUpD5Kw',
  'Eisen': '1h74PbeGQ-483hQ8J2aK0UHhFRHgVpq7f',
  'Ian Tan': '1B9JNNajRqPBGs_wLK8PfytIwPxW3ELv6'
};
const MAX_TEXT = 20000;
const MAX_IMAGES = 15;

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (!FOLDERS[d.by]) return reply_({ ok: false, error: 'Unknown team member' });
    const text = clean_(d.text), notes = clean_(d.notes), lead = clean_(d.lead);
    const images = Array.isArray(d.images) ? d.images.slice(0, MAX_IMAGES) : [];
    if (!text && !images.length) return reply_({ ok: false, error: 'Nothing to save' });

    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const folder = DriveApp.getFolderById(FOLDERS[d.by]);
      const stamp = Utilities.formatDate(new Date(), 'Asia/Singapore', 'yyyy-MM-dd HHmmss');
      const links = [];
      images.forEach(function (img, i) {
        const m = /^data:(image\/(png|jpeg|webp|gif));base64,(.+)$/.exec(String(img && img.data || ''));
        if (!m) return;
        const ext = m[2] === 'jpeg' ? 'jpg' : m[2];
        const blob = Utilities.newBlob(Utilities.base64Decode(m[3]), m[1], stamp + ' ' + d.by + ' ' + (i + 1) + '.' + ext);
        links.push(folder.createFile(blob).getUrl());
      });
      const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TAB);
      sh.appendRow([d.by, new Date(), lead, text, links.join('\n'), notes, false, '']);
      return reply_({ ok: true, images: links.length });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return reply_({ ok: false, error: String(err) });
  }
}

// Returns only how many submissions each member has sent. No lead details are exposed.
function doGet() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TAB);
  const counts = {};
  Object.keys(FOLDERS).forEach(function (k) { counts[k] = 0; });
  const n = sh.getLastRow() - 1;
  if (n > 0) {
    sh.getRange(2, 1, n, 1).getValues().forEach(function (r) {
      if (counts[r[0]] !== undefined) counts[r[0]]++;
    });
  }
  return reply_({ ok: true, counts: counts });
}

// Stops text being read as a spreadsheet formula, and caps its length.
function clean_(v) {
  if (v === null || v === undefined) return '';
  v = String(v).slice(0, MAX_TEXT).trim();
  if (/^[=+\-@]/.test(v)) v = "'" + v;
  return v;
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
