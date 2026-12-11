// Loops — Apps Script backend
// Paste into Extensions → Apps Script of a new Google Sheet.
// 1) Run setup()  2) Deploy → Web app (Execute as: Me, Access: Anyone)  3) Run sendSetupLink()

const TZ = 'Europe/Berlin';
const SHEET = 'Log';
const APP_URL = 'https://claudestijn.github.io/loops/';
const FREEZE_AFTER = 7; // consecutive logged days to earn 1 freeze (max 1 banked)

function setup() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(['Timestamp', 'Text', 'Id', 'Status']);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.setColumnWidth(2, 420);
  }
  const props = PropertiesService.getScriptProperties();
  let token = props.getProperty('TOKEN');
  if (!token) {
    token = Utilities.getUuid().replace(/-/g, '');
    props.setProperty('TOKEN', token);
  }
  Logger.log('Setup done. TOKEN: ' + token);
}

// Run AFTER deploying as web app. Emails you a one-tap link that configures your phone.
function sendSetupLink() {
  const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
  const url = ScriptApp.getService().getUrl();
  if (!token || !url) throw new Error('Run setup() and deploy the web app first.');
  const link = APP_URL + '#u=' + encodeURIComponent(url) + '&k=' + token;
  Logger.log(link);
  MailApp.sendEmail(Session.getActiveUser().getEmail(), 'Loops — setup link',
    'Open this on your phone once:\n\n' + link + '\n\nDon\'t share it — it contains your token.');
}

function doGet(e) { return handle_(e.parameter || {}); }

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {}
  return handle_(Object.assign({}, e.parameter || {}, body));
}

function handle_(p) {
  const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
  if (!token || p.token !== token) return json_({ ok: false, error: 'unauthorized' });
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
  if (!sh) return json_({ ok: false, error: 'run setup()' });

  if (['add', 'open', 'close', 'edit', 'delete'].indexOf(p.action) >= 0) {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      if (p.action === 'add' || p.action === 'open') add_(sh, p);
      else if (p.action === 'close') close_(sh, p);
      else if (p.action === 'edit') edit_(sh, p);
      else del_(sh, p.id);
    } finally { lock.releaseLock(); }
  }
  return json_(Object.assign({ ok: true }, state_(sh)));
}

function add_(sh, p) {
  const text = String(p.text || '').trim().slice(0, 500);
  if (!text) return;
  const id = String(p.id || Utilities.getUuid());
  if (findRow_(sh, id)) return; // already synced (retry)
  const ts = Number(p.ts) > 0 ? new Date(Number(p.ts)) : new Date();
  sh.appendRow([ts, text, id, p.action === 'open' ? 'open' : '']);
}

// open loop → closed: stamps the close time, so it counts for that day
function close_(sh, p) {
  const row = p.id && findRow_(sh, String(p.id));
  if (!row) return;
  const ts = Number(p.ts) > 0 ? new Date(Number(p.ts)) : new Date();
  sh.getRange(row, 1).setValue(ts);
  sh.getRange(row, 4).setValue('');
}

function edit_(sh, p) {
  const row = p.id && findRow_(sh, String(p.id));
  const text = String(p.text || '').trim().slice(0, 500);
  if (row && text) sh.getRange(row, 2).setValue(text);
}

function del_(sh, id) {
  const row = id && findRow_(sh, String(id));
  if (row) sh.deleteRow(row);
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const ids = sh.getRange(2, 3, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}

function state_(sh) {
  const last = sh.getLastRow();
  const rows = last < 2 ? [] : sh.getRange(2, 1, last - 1, 4).getValues();
  const entries = rows
    .filter(r => r[0] instanceof Date && r[1] !== '')
    .map(r => ({ id: String(r[2]), ts: r[0].getTime(), text: String(r[1]), open: r[3] === 'open' }))
    .sort((a, b) => b.ts - a.ts);
  const closed = entries.filter(e => !e.open);
  const day = ts => Utilities.formatDate(new Date(ts), TZ, 'yyyy-MM-dd');
  const today = day(Date.now());
  const stats = computeStreak_(closed.map(e => day(e.ts)), today);
  stats.open = entries.length - closed.length;
  const latest = closed[0] ? { date: day(closed[0].ts), text: closed[0].text } : null;
  return { entries: entries.slice(0, 2000), stats: stats, latest: latest, today: today };
}

// Same rules as the web app: 1 freeze earned after 7 logged days in a row (max 1 banked).
// A missed day uses the freeze; otherwise the streak resets. Today never breaks a streak.
function computeStreak_(dates, today) {
  const set = new Set(dates);
  const out = { streak: 0, best: 0, freeze: false, progress: 0, frozen: [], loggedToday: set.has(today) };
  if (!set.size) return out;
  let d = Array.from(set).sort()[0];
  let streak = 0, best = 0, freeze = false, since = 0;
  while (d <= today) {
    if (set.has(d)) {
      streak++;
      if (!freeze && ++since >= FREEZE_AFTER) { freeze = true; since = 0; }
    } else if (d < today) {
      if (freeze && streak > 0) { freeze = false; since = 0; out.frozen.push(d); }
      else { streak = 0; since = 0; freeze = false; }
    }
    best = Math.max(best, streak);
    d = nextDay_(d);
  }
  return Object.assign(out, { streak: streak, best: best, freeze: freeze, progress: since });
}

function nextDay_(d) {
  const t = new Date(d + 'T12:00:00Z');
  t.setUTCDate(t.getUTCDate() + 1);
  return t.toISOString().slice(0, 10);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
