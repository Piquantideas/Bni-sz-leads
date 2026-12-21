// China leads intake: receives submissions from the GitHub Pages form,
// saves screenshots to each member's Uploads folder in Google Drive,
// and adds one row per submission to the Intake tab of the China Leads Tracker 2026.
//
// It also serves the follow-up dashboard (dashboard/ on GitHub Pages): with the team password it
// returns the Leads tab of the consolidated master list, and saves follow-up updates to it.
//
// Set up: open the tracker sheet > Extensions > Apps Script, paste this file,
// then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
// Dashboard password: Project Settings > Script Properties > add TEAM_KEY with the team password.
// The password is never stored in this file or on GitHub.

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

// Consolidated master list (dashboard data)
const MASTER_ID = '1KNtyO491wW8hLF01PpOBP99RdsghUs3x8Y3NLaGA_Mg';
const LEADS_TAB = 'Leads';
const LOG_TAB = 'Follow-up log';
const LEADS_COLS = 43;      // A:AQ (AP: Bring in (expert), AQ: Brought in on)
const TRACK_COL = 33;       // AG: Follow-up status, then AH:AK
const OWNER_COL = 29;       // AC: Best follow-up
const REROUTE_COL = 38;     // AL: Re-routed from, AM: Re-routed on, AN: Re-route note
const BRING_COL = 42;       // AP: Bring in (expert)
const BROUGHT_COL = 43;     // AQ: Brought in on
const PRIORITY_COL = 41;    // AO: Priority override
const PRIORITIES = ['Tier C \u2013 low priority', 'Not a prospect \u2013 SG business owner / delegate'];
const DASHBOARD_URL = 'https://piquantideas.github.io/Bni-sz-leads/dashboard/';
// Who gets the email when a lead is re-routed to them. The addresses are kept privately in the
// TEAM_EMAILS script property (Project Settings > Script Properties), as JSON, e.g.
// {"Celestine Koh":"name@example.com","Vance Lim":"..."}. They are not stored on GitHub.
// A member with no address is emailed via Celestine.
function emails_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('TEAM_EMAILS') || '{}'); }
  catch (err) { return {}; }
}
const STATUSES = ['Not contacted', 'Messaged \u2013 awaiting reply', 'Replied \u2013 interested', 'Call / meeting booked',
  'Proposal / intro in progress', 'Won \u2013 client or partner', 'Not now \u2013 revisit later', 'No response after 2 tries'];

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'dashboard') return dashboard_(d);
    if (d.action === 'track') return track_(d);
    if (d.action === 'reroute') return reroute_(d);
    if (d.action === 'bringin') return bringin_(d);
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

// ---------- Dashboard ----------

function authorised_(key) {
  const teamKey = PropertiesService.getScriptProperties().getProperty('TEAM_KEY') || '';
  const ok = teamKey.length > 0 && typeof key === 'string' && key === teamKey;
  if (!ok) Utilities.sleep(1500); // slows down password guessing
  return ok;
}

// Returns every row of the Leads tab (as displayed), only with the team password.
function dashboard_(d) {
  if (!authorised_(d.key)) return reply_({ ok: false, error: 'Wrong password' });
  const sh = SpreadsheetApp.openById(MASTER_ID).getSheetByName(LEADS_TAB);
  const values = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), LEADS_COLS).getDisplayValues();
  return reply_({ ok: true, values: values, at: new Date().toISOString() });
}

// Saves one follow-up update to the lead's row (AG:AK) and keeps a history in the Follow-up log tab.
function track_(d) {
  if (!authorised_(d.key)) return reply_({ ok: false, error: 'Wrong password' });
  if (!FOLDERS[d.by]) return reply_({ ok: false, error: 'Pick your name first' });
  const id = String(d.leadId || '');
  if (!/^L\d{3,4}$/.test(id)) return reply_({ ok: false, error: 'Unknown lead' });
  const status = String(d.status || '');
  if (status && STATUSES.indexOf(status) < 0) return reply_({ ok: false, error: 'Unknown status' });
  const toDate = function (v) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(v || ''));
    return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : '';
  };
  const short = function (v) { return clean_(v).slice(0, 2000); };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.openById(MASTER_ID);
    const sh = ss.getSheetByName(LEADS_TAB);
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues();
    let row = -1;
    for (let i = 1; i < ids.length; i++) { if (ids[i][0] === id) { row = i + 1; break; } }
    if (row < 0) return reply_({ ok: false, error: 'Lead not found' });
    const vals = [status, toDate(d.lastDate), short(d.reply), short(d.nextStep), toDate(d.nextDate)];
    sh.getRange(row, TRACK_COL, 1, 5).setValues([vals]);
    const priority = String(d.priority || '');
    if (d.priority !== undefined && (priority === '' || PRIORITIES.indexOf(priority) >= 0)) sh.getRange(row, PRIORITY_COL).setValue(priority);

    const name = sh.getRange(row, 3).getDisplayValue() || sh.getRange(row, 2).getDisplayValue();
    logRow_(ss, [new Date(), d.by, id, name].concat(vals).concat([sh.getRange(row, PRIORITY_COL).getDisplayValue()]));

    const saved = sh.getRange(row, TRACK_COL, 1, 5).getDisplayValues()[0];
    return reply_({ ok: true, leadId: id, saved: saved, priority: sh.getRange(row, PRIORITY_COL).getDisplayValue(), tier: sh.getRange(row, 28).getDisplayValue() });
  } finally {
    lock.releaseLock();
  }
}

function logRow_(ss, values) {
  let log = ss.getSheetByName(LOG_TAB);
  if (!log) {
    log = ss.insertSheet(LOG_TAB);
    log.appendRow(['Saved at', 'Saved by', 'Lead ID', 'Lead', 'Follow-up status', 'Last contact date', 'Their reply / notes', 'Next step', 'Next action date', 'Priority override']);
    log.setFrozenRows(1);
  }
  log.appendRow(values);
}

// Moves a lead to another member's follow-up list, records who moved it, and emails the new owner.
function reroute_(d) {
  if (!authorised_(d.key)) return reply_({ ok: false, error: 'Wrong password' });
  if (!FOLDERS[d.by]) return reply_({ ok: false, error: 'Pick your name first' });
  if (!FOLDERS[d.to]) return reply_({ ok: false, error: 'Pick who to re-route to' });
  const id = String(d.leadId || '');
  if (!/^L\d{3,4}$/.test(id)) return reply_({ ok: false, error: 'Unknown lead' });
  const note = clean_(d.note).slice(0, 1000);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let lead, from, emailed = '';
  try {
    const ss = SpreadsheetApp.openById(MASTER_ID);
    const sh = ss.getSheetByName(LEADS_TAB);
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues();
    let row = -1;
    for (let i = 1; i < ids.length; i++) { if (ids[i][0] === id) { row = i + 1; break; } }
    if (row < 0) return reply_({ ok: false, error: 'Lead not found' });
    from = sh.getRange(row, OWNER_COL).getDisplayValue();
    if (from === d.to) return reply_({ ok: false, error: 'This lead is already with ' + d.to });
    sh.getRange(row, OWNER_COL).setValue(d.to);
    // If the lead goes to its "Bring in" teammate, the previous owner becomes the bring-in instead.
    if (sh.getRange(row, BRING_COL).getDisplayValue() === d.to) sh.getRange(row, BRING_COL).setValue(from);
    sh.getRange(row, REROUTE_COL, 1, 3).setValues([[from, new Date(), (note ? note + ' ' : '') + '(re-routed by ' + d.by + ')']]);
    SpreadsheetApp.flush();
    lead = sh.getRange(row, 1, 1, LEADS_COLS).getDisplayValues()[0];
    logRow_(ss, [new Date(), d.by, id, lead[2] || lead[1], 'Re-routed from ' + from + ' to ' + d.to, '', note, '', '', '']);
  } finally {
    lock.releaseLock();
  }

  try { emailed = notify_(d.to, d.by, from, lead, note); } catch (err) { emailed = 'Email not sent: ' + err; }
  return reply_({ ok: true, leadId: id, from: from, to: d.to, rerouted: [from, Utilities.formatDate(new Date(), 'Asia/Singapore', 'yyyy-MM-dd'), (note ? note + ' ' : '') + '(re-routed by ' + d.by + ')'], email: emailed, met: lead[29], bring: lead[41] || '' });
}

function notify_(to, by, from, lead, note) {
  const emails = emails_();
  const direct = emails[to];
  const address = direct || emails['Celestine Koh'] || Session.getEffectiveUser().getEmail();
  const name = [lead[2], lead[1]].filter(String).join(' / ');
  const lines = [
    'Hi ' + to.split(' ')[0] + ',',
    '',
    by + ' has re-routed a China lead to you for follow-up' + (from ? ' (previously with ' + from + ')' : '') + '.',
    '',
    'Lead: ' + id_(lead) + ' ' + name,
    'Company: ' + (lead[3] || '-'),
    'Industry: ' + (lead[6] || '-') + ' | City: ' + (lead[9] || '-') + ', ' + (lead[10] || '-'),
    'Tier: ' + (lead[27] || '-') + ' | Met in Shenzhen by: ' + (lead[15] || '-'),
    'WeChat: ' + (lead[13] || '-') + ' | Phone: ' + (lead[12] || '-'),
    '',
    'Opening angle: ' + (lead[30] || '-'),
    lead[41] ? 'Bring in: ' + lead[41] + ' - add them to a WeChat group with the lead once the lead is warm.' : '',
    'How we can help: ' + (lead[31] || '-'),
    note ? '\nNote from ' + by + ': ' + note : '',
    '',
    (String(lead[29]).indexOf('Yes') === 0 ? 'You met them in Shenzhen.' : 'You did not meet them in Shenzhen - ask ' + (lead[15] || 'the teammate who did') + ' for a WeChat introduction first.'),
    '',
    'Open the dashboard, search ' + id_(lead) + ', and log your follow-up in the pop-up:',
    DASHBOARD_URL,
    '',
    'BNI Abundance China Leads 2026'
  ];
  if (!direct) lines.unshift('[Please forward to ' + to + ' - no email address is on file for them yet.]', '');
  MailApp.sendEmail({
    to: address,
    subject: 'China lead re-routed to you: ' + name + (lead[3] ? ' (' + lead[3] + ')' : ''),
    body: lines.join('\n'),
    name: 'BNI Abundance China Leads'
  });
  return direct ? 'Emailed ' + to : 'Emailed Celestine to forward to ' + to + ' (no email on file)';
}

function id_(lead) { return lead[0]; }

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

// The lead's owner has added the "Bring in" teammate to a WeChat group with the lead:
// record the date, log it, and email the teammate so they follow up.
function bringin_(d) {
  if (!authorised_(d.key)) return reply_({ ok: false, error: 'Wrong password' });
  if (!FOLDERS[d.by]) return reply_({ ok: false, error: 'Pick your name first' });
  const id = String(d.leadId || '');
  if (!/^L\d{3,4}$/.test(id)) return reply_({ ok: false, error: 'Unknown lead' });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let lead, bring, emailed = '';
  try {
    const ss = SpreadsheetApp.openById(MASTER_ID);
    const sh = ss.getSheetByName(LEADS_TAB);
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues();
    let row = -1;
    for (let i = 1; i < ids.length; i++) { if (ids[i][0] === id) { row = i + 1; break; } }
    if (row < 0) return reply_({ ok: false, error: 'Lead not found' });
    bring = sh.getRange(row, BRING_COL).getDisplayValue();
    if (!bring) return reply_({ ok: false, error: 'This lead has no teammate to bring in' });
    sh.getRange(row, BROUGHT_COL).setValue(new Date());
    SpreadsheetApp.flush();
    lead = sh.getRange(row, 1, 1, LEADS_COLS).getDisplayValues()[0];
    logRow_(ss, [new Date(), d.by, id, lead[2] || lead[1], 'Brought in ' + bring + ' (WeChat group)', '', clean_(d.note).slice(0, 1000), '', '', '']);
  } finally {
    lock.releaseLock();
  }
  try { emailed = notifyBringin_(bring, d.by, lead); } catch (err) { emailed = 'Email not sent: ' + err; }
  return reply_({ ok: true, leadId: id, on: Utilities.formatDate(new Date(), 'Asia/Singapore', 'yyyy-MM-dd'), email: emailed });
}

function notifyBringin_(to, by, lead) {
  const emails = emails_();
  const direct = emails[to];
  const address = direct || emails['Celestine Koh'] || Session.getEffectiveUser().getEmail();
  const name = [lead[2], lead[1]].filter(String).join(' / ');
  const lines = [
    'Hi ' + to.split(' ')[0] + ',',
    '',
    by + ' has added you to a WeChat group with a China lead so you can follow up on your side of the business.',
    '',
    'Lead: ' + id_(lead) + ' ' + name,
    'Company: ' + (lead[3] || '-'),
    'Industry: ' + (lead[6] || '-') + ' | City: ' + (lead[9] || '-') + ', ' + (lead[10] || '-'),
    'Status with ' + by + ': ' + (lead[32] || 'Not contacted'),
    'Their reply / notes: ' + (lead[34] || '-'),
    '',
    'How we can help: ' + (lead[31] || '-'),
    '',
    'Say hello in the group within a day, then keep ' + by + ' posted. It shows under "Teammates bringing you in" in My tasks:',
    DASHBOARD_URL,
    '',
    'BNI Abundance China Leads 2026'
  ];
  if (!direct) lines.unshift('[Please forward to ' + to + ' - no email address is on file for them yet.]', '');
  MailApp.sendEmail({ to: address, subject: 'You have been brought in: ' + name + (lead[3] ? ' (' + lead[3] + ')' : ''), body: lines.join('\n'), name: 'BNI Abundance China Leads' });
  return direct ? 'Emailed ' + to : 'Emailed Celestine to forward to ' + to;
}

// Run this once from the Apps Script editor (select it next to Debug, then click Run) to let the
// script send re-route emails from your account. It sends nothing.
function authoriseEmail() {
  Logger.log('Emails left today: ' + MailApp.getRemainingDailyQuota());
}
