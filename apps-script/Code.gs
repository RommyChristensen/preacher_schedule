/**
 * Code.gs — Apps Script entry points and sheet I/O.
 * All parsing/conflict logic lives in Parser.gs.
 *
 * Helper tabs (created by setup()):
 *   _CHURCHES  Church | Region | Day | Start | End     (one row per service)
 *   _ALIASES   Variant | Canonical | Approved | Reason (only Approved = YES is applied)
 *   _SETTINGS  Key | Value | Description
 *   _PREACHERS Name | Ministry                        (blank ministry = own ministry)
 *   _LOG       Time | Editor | Action | Tab | Cell | Old | New
 *
 * Booking status and notes live in each cell's Google Sheets note (see Parser.parseCellNote).
 * Status is public; note text is only returned to unlocked editors.
 *
 * Security model
 *   The web app runs as the deploying account, so anyone who opens it can read.
 *   Every write needs a session token from login(), which checks the editor
 *   password (stored only as a salted SHA-256 hash in Script Properties).
 *   Menu functions (setup, set password, …) refuse to run outside the sheet UI,
 *   because google.script.run can call any public function.
 */

var TAB_CHURCHES = '_CHURCHES';
var TAB_ALIASES = '_ALIASES';
var TAB_SETTINGS = '_SETTINGS';
var TAB_LOG = '_LOG';
var TAB_PREACHERS = '_PREACHERS';
var NOTE_MAX = 2000;
var SESSION_SECONDS = 6 * 60 * 60;       // CacheService maximum
var LOGIN_MAX_FAILS = 10;                // per LOGIN_WINDOW_SECONDS, across all users
var LOGIN_WINDOW_SECONDS = 15 * 60;

// ---------- web app / menu ----------

// Phone launcher hosted on GitHub Pages (docs/ in the repository). It shows this web app in a frame.
var LAUNCHER_URL = 'https://rommychristensen.github.io/preacher_schedule/';

function doGet(e) {
  var t = HtmlService.createTemplateFromFile('Index');
  var env = {
    launcherUrl: LAUNCHER_URL,
    fromLauncher: !!(e && e.parameter && e.parameter.src === 'launcher')
  };
  // Escape "<" so the JSON can't close the <script> tag it is placed in.
  t.appEnv = JSON.stringify(env).replace(/</g, '\\u003c');
  var out = t.evaluate()
    .setTitle('Preacher Schedule')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // Needed so the phone launcher can show the app inside its frame. Edits still need the password.
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  try { out.setFaviconUrl(LAUNCHER_URL + 'favicon.png'); } catch (err) { /* icon is optional */ }
  return out;
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Preacher Schedule')
    .addItem('Open app', 'openAppDialog')
    .addSeparator()
    .addItem('Set up helper tabs', 'setup')
    .addItem('Refresh name suggestions', 'refreshAliasSuggestions')
    .addItem('Move inline notes into cell notes…', 'moveInlineNotes')
    .addSeparator()
    .addItem('Set editor password', 'setEditorPassword')
    .addItem('Sign out all editors', 'revokeAllSessions')
    .addToUi();
}

/** Throws unless called from the spreadsheet UI (menu / script editor), not from the web app. */
function requireSheetUi_() {
  try {
    return SpreadsheetApp.getUi();
  } catch (e) {
    throw new Error('This action can only be run from the spreadsheet menu.');
  }
}

// ---------- editor password & sessions ----------

function hash_(salt, password) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + password, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

function setEditorPassword() {
  var ui = requireSheetUi_();
  var a = ui.prompt('Set editor password', 'New password (at least 8 characters):', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var pw = a.getResponseText();
  if (pw.length < 8) { ui.alert('Password must be at least 8 characters. Nothing changed.'); return; }
  var b = ui.prompt('Set editor password', 'Type it again:', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK) return;
  if (b.getResponseText() !== pw) { ui.alert('Passwords did not match. Nothing changed.'); return; }
  var salt = Utilities.getUuid();
  var props = PropertiesService.getScriptProperties();
  props.setProperties({ EDITOR_PW_SALT: salt, EDITOR_PW_HASH: hash_(salt, pw) });
  bumpSessionEpoch_();
  ui.alert('Editor password saved. Everyone who was signed in has been signed out.');
}

function revokeAllSessions() {
  var ui = requireSheetUi_();
  bumpSessionEpoch_();
  ui.alert('All editors have been signed out.');
}

function bumpSessionEpoch_() {
  PropertiesService.getScriptProperties().setProperty('SESSION_EPOCH', Utilities.getUuid());
}

function sessionEpoch_() {
  return PropertiesService.getScriptProperties().getProperty('SESSION_EPOCH') || '0';
}

function hasPassword_() {
  return !!PropertiesService.getScriptProperties().getProperty('EDITOR_PW_HASH');
}

/** Called by the page on load. Never reveals anything about the password. */
function getAuthStatus(token) {
  var s = token ? readSession_(token) : null;
  return { hasPassword: hasPassword_(), valid: !!s, name: s ? s.name : '' };
}

function login(password, name) {
  name = String(name || '').trim().slice(0, 60);
  if (!name) throw new Error('Please enter your name (it is written to the edit log).');
  if (!hasPassword_()) throw new Error('No editor password is set yet. The owner must use Preacher Schedule → Set editor password in the sheet.');
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('login_fails') || 0);
  if (fails >= LOGIN_MAX_FAILS) throw new Error('Too many wrong passwords. Try again in 15 minutes.');
  var props = PropertiesService.getScriptProperties();
  var ok = hash_(props.getProperty('EDITOR_PW_SALT'), String(password || '')) === props.getProperty('EDITOR_PW_HASH');
  if (!ok) {
    cache.put('login_fails', String(fails + 1), LOGIN_WINDOW_SECONDS);
    Utilities.sleep(800);
    throw new Error('Wrong password.');
  }
  var token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  cache.put('sess_' + token, JSON.stringify({ name: name, epoch: sessionEpoch_() }), SESSION_SECONDS);
  return { token: token, name: name, expiresInSeconds: SESSION_SECONDS };
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('sess_' + token);
  return true;
}

function readSession_(token) {
  if (!/^[A-Za-z0-9-]{40,100}$/.test(String(token || ''))) return null;
  var raw = CacheService.getScriptCache().get('sess_' + token);
  if (!raw) return null;
  var s = JSON.parse(raw);
  return s.epoch === sessionEpoch_() ? s : null;
}

/** Every write goes through this. Errors starting with AUTH: make the page ask for the password. */
function requireEditor_(token) {
  var s = readSession_(token);
  if (!s) throw new Error('AUTH: Your editing session has expired. Please unlock again.');
  return s;
}

function logEdit_(ss, editor, action, tab, cell, oldVal, newVal) {
  var sh = ss.getSheetByName(TAB_LOG);
  if (!sh) {
    sh = ss.insertSheet(TAB_LOG, ss.getNumSheets());
    sh.getRange(1, 1, 1, 7).setValues([['Time', 'Editor', 'Action', 'Tab', 'Cell', 'Old', 'New']])
      .setFontWeight('bold').setBackground('#E5E7EB');
    sh.setFrozenRows(1);
  }
  sh.appendRow([new Date(), editor, action, tab, cell, String(oldVal || ''), String(newVal || '')]);
}

function openAppDialog() {
  requireSheetUi_();
  var t = HtmlService.createTemplateFromFile('Index');
  t.appEnv = JSON.stringify({ launcherUrl: LAUNCHER_URL, fromLauncher: false });
  var html = t.evaluate().setWidth(1280).setHeight(820);
  SpreadsheetApp.getUi().showModalDialog(html, 'Preacher Schedule');
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

// ---------- spreadsheet access ----------

function getSS_() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No spreadsheet. Bind this script to the Google Sheet, or set script property SPREADSHEET_ID.');
  return ss;
}

function readTab_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() === 0) return [];
  var tz = ss.getSpreadsheetTimeZone();
  return sh.getDataRange().getValues().map(function (row) {
    return row.map(function (v) {
      // Service times typed as times come back as Date objects.
      return v instanceof Date ? Utilities.formatDate(v, tz, 'HH:mm') : v;
    });
  });
}

/**
 * Read a year tab. Cells that Sheets auto-converted to dates (e.g. "02-03" -> 2 March)
 * are turned back into "d-M" so the parser can rebuild the weekend.
 */
function readYearValues_(ss, sheet) {
  var tz = ss.getSpreadsheetTimeZone();
  return sheet.getDataRange().getValues().map(function (row) {
    return row.map(function (v) {
      if (v instanceof Date) return Utilities.formatDate(v, tz, 'd-M');
      return v === null || v === undefined ? '' : v;
    });
  });
}

function loadSettings_(ss) {
  return Parser.parseSettings(readTab_(ss, TAB_SETTINGS));
}

function collectInput_(ss, overrides) {
  var settings = loadSettings_(ss);
  var years = [];
  settings.READ_YEARS.forEach(function (y) {
    var sh = ss.getSheetByName(String(y));
    if (!sh) return;
    var values = readYearValues_(ss, sh);
    var notes = sh.getDataRange().getNotes();
    if (overrides && overrides.year === y) {
      while (values.length < overrides.row) values.push([]);
      var r = values[overrides.row - 1];
      while (r.length < overrides.col) r.push('');
      r[overrides.col - 1] = overrides.value;
    }
    years.push({
      year: y,
      sheetName: sh.getName(),
      gid: sh.getSheetId(),
      writable: settings.WRITE_YEARS.indexOf(y) >= 0,
      values: values,
      notes: notes
    });
  });
  return {
    years: years,
    churchRows: readTab_(ss, TAB_CHURCHES),
    aliasRows: readTab_(ss, TAB_ALIASES),
    settingsRows: readTab_(ss, TAB_SETTINGS),
    preacherRows: readTab_(ss, TAB_PREACHERS)
  };
}

// ---------- API used by the web app ----------

/**
 * Everything the page needs. Note text (and which cells have one) is only included
 * when `token` is a valid editor session; everyone else gets names, status and ministry.
 */
function getAppData(token) {
  var ss = getSS_();
  var model = Parser.buildModel(collectInput_(ss));
  var isEditor = !!(token && readSession_(token));
  delete model.nameCounts;
  if (!isEditor) stripPrivate_(model);
  model.sheetUrl = ss.getUrl();
  model.setupDone = !!ss.getSheetByName(TAB_CHURCHES);
  model.hasPassword = hasPassword_();
  return model;
}

function stripPrivate_(model) {
  delete model.notes;
  model.years.forEach(function (y) {
    y.weeks.forEach(function (w) {
      Object.keys(w.cells).forEach(function (c) { delete w.cells[c].hasNote; });
    });
  });
}

/** Notes only, for an editor who just unlocked. */
function getPrivateData(token) {
  requireEditor_(token);
  var model = Parser.buildModel(collectInput_(getSS_()));
  return { notes: model.notes };
}

/**
 * Check what would happen if `name` were written into (year,row,col).
 * Returns { current, conflicts } where conflicts only involve the new names.
 */
function previewAssignment(req) {
  var ss = getSS_();
  validateTarget_(ss, req);
  var sh = ss.getSheetByName(String(req.year));
  var current = cellText_(ss, sh, req.row, req.col);
  var info = Parser.parseCellNote(sh.getRange(req.row, req.col).getNote());
  var stale = info.structured && info.forName && !sameName_(info.forName, current);
  var nameChanged = !sameName_(req.name, current);
  return {
    current: current,
    status: stale ? 'pending' : info.status,
    stale: !!stale,
    note: req.token && readSession_(req.token) ? info.note : null,
    conflicts: nameChanged ? conflictsFor_(ss, req) : []
  };
}

function sameName_(a, b) {
  return String(a || '').replace(/\s+/g, ' ').trim().toUpperCase() === String(b || '').replace(/\s+/g, ' ').trim().toUpperCase();
}

function stamp_(ss) {
  return Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
}

function normStatus_(s) {
  s = String(s || '').toLowerCase();
  return s === 'confirmed' || s === 'declined' ? s : 'pending';
}

/**
 * Save a name (and optionally its status and note) into a cell.
 * req: { token, year, row, col, name, expected, force, status?, note? }
 *  - expected: the cell text the user saw; if the sheet changed since, nothing is written.
 *  - force: write even when there are conflicts.
 *  - status/note: omitted = keep. A new name without a status resets it to Pending.
 *  - an empty name clears the cell and its note.
 */
function saveAssignment(req) {
  var session = requireEditor_(req && req.token);
  var ss = getSS_();
  validateTarget_(ss, req);
  var lock = LockService.getDocumentLock() || LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('Someone else is saving right now. Please try again.');
  try {
    var sh = ss.getSheetByName(String(req.year));
    var current = cellText_(ss, sh, req.row, req.col);
    if (String(req.expected || '').trim() !== current.trim()) {
      return { ok: false, changed: true, current: current };
    }
    var newVal = String(req.name || '').trim();
    var nameChanged = !sameName_(newVal, current);
    var conflicts = nameChanged ? conflictsFor_(ss, req) : [];
    if (conflicts.length && !req.force) {
      return { ok: false, conflicts: conflicts, current: current };
    }
    var range = sh.getRange(req.row, req.col);
    var a1 = range.getA1Notation();
    var before = Parser.parseCellNote(range.getNote());
    if (!newVal) {
      range.setValue('');
      range.setNote('');
      logEdit_(ss, session.name, 'clear', sh.getName(), a1, current + (before.note ? ' | note: ' + before.note : ''), '');
      SpreadsheetApp.flush();
      return { ok: true, conflicts: [] };
    }
    var status = req.status !== undefined && req.status !== null ? normStatus_(req.status)
      : (nameChanged ? 'pending' : before.status);
    var note = req.note !== undefined && req.note !== null ? String(req.note).slice(0, NOTE_MAX) : before.note;
    if (nameChanged) range.setValue(newVal);
    range.setNote(Parser.formatCellNote({ status: status, forName: newVal, note: note, by: session.name, at: stamp_(ss) }));
    var changes = [];
    if (nameChanged) changes.push((current ? 'replace' : 'add'));
    if (status !== before.status || nameChanged) changes.push('status ' + status);
    if (note.trim() !== before.note.trim()) changes.push('note');
    logEdit_(ss, session.name, changes.join(', ') || 'save', sh.getName(), a1,
      current + ' [' + before.status + ']',
      newVal + ' [' + status + ']' + (note.trim() !== before.note.trim() ? ' | note: ' + note : '') +
      (conflicts.length ? '  [saved with conflict]' : ''));
    SpreadsheetApp.flush();
    return { ok: true, conflicts: conflicts };
  } finally {
    lock.releaseLock();
  }
}

/**
 * One-click Confirm / Decline / Pending.
 * req: { token, year, row, col, status, expectedName }
 */
function setStatus(req) {
  var session = requireEditor_(req && req.token);
  var ss = getSS_();
  validateTarget_(ss, req);
  var lock = LockService.getDocumentLock() || LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('Someone else is saving right now. Please try again.');
  try {
    var sh = ss.getSheetByName(String(req.year));
    var current = cellText_(ss, sh, req.row, req.col);
    if (!current.trim() || !sameName_(current, req.expectedName)) {
      return { ok: false, changed: true, current: current };
    }
    var range = sh.getRange(req.row, req.col);
    var before = Parser.parseCellNote(range.getNote());
    var status = normStatus_(req.status);
    range.setNote(Parser.formatCellNote({ status: status, forName: current.trim(), note: before.note, by: session.name, at: stamp_(ss) }));
    logEdit_(ss, session.name, 'status ' + status, sh.getName(), range.getA1Notation(),
      current + ' [' + before.status + ']', current + ' [' + status + ']');
    return { ok: true, status: status };
  } finally {
    lock.releaseLock();
  }
}

/** Set which ministry a preacher belongs to. req: { token, name, ministry } (blank = own ministry). */
function savePreacher(req) {
  var session = requireEditor_(req && req.token);
  var ss = getSS_();
  ensureHelperTabs_(ss);
  var name = Parser.normalizeName(req.name);
  if (!name) throw new Error('Preacher name is required.');
  var ministry = String(req.ministry || '').trim().slice(0, 40);
  var lock = LockService.getDocumentLock() || LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('Someone else is saving right now. Please try again.');
  try {
    var sh = ss.getSheetByName(TAB_PREACHERS);
    var data = sh.getDataRange().getValues();
    var before = '';
    for (var i = data.length - 1; i >= 1; i--) {
      if (Parser.normalizeName(data[i][0]) === name) {
        before = String(data[i][1] || '');
        sh.deleteRow(i + 1);
      }
    }
    if (ministry) sh.appendRow([name, ministry]);
    logEdit_(ss, session.name, 'ministry', TAB_PREACHERS, name, before, ministry);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menu only: move "(…)", "✅" and a trailing "?" out of name cells into the cell note,
 * for the writable years. Cells whose markers matter to the conflict check
 * (STREAMING, ONLINE, event words) are left alone.
 */
function moveInlineNotes() {
  var ui = requireSheetUi_();
  var ss = getSS_();
  var settings = loadSettings_(ss);
  var plan = [];
  settings.WRITE_YEARS.forEach(function (y) {
    var sh = ss.getSheetByName(String(y));
    if (!sh) return;
    var values = readYearValues_(ss, sh);
    var notes = sh.getDataRange().getNotes();
    var parsed = Parser.parseYear(values, y);
    if (!parsed.layout) return;
    parsed.weeks.forEach(function (w) {
      parsed.layout.churches.forEach(function (c) {
        var raw = String((values[w.row - 1] || [])[c.col] || '');
        var split = Parser.splitInlineNote(raw, settings);
        if (split) plan.push({ sh: sh, row: w.row, col: c.col + 1, raw: raw, split: split, note: (notes[w.row - 1] || [])[c.col] || '' });
      });
    });
  });
  if (!plan.length) { ui.alert('No inline notes found in ' + settings.WRITE_YEARS.join(', ') + '.'); return; }
  var sample = plan.slice(0, 8).map(function (p) {
    return p.sh.getName() + ' ' + p.sh.getRange(p.row, p.col).getA1Notation() + ': "' + p.raw.replace(/\n/g, ' ') + '" → "' + p.split.clean + '" + note "' + p.split.note + '"';
  }).join('\n');
  var ok = ui.alert('Move inline notes',
    plan.length + ' cells will be cleaned. The removed text goes into each cell\'s note; status stays Pending.\n\n' + sample +
    (plan.length > 8 ? '\n…' : '') + '\n\nContinue?', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  var stamp = stamp_(ss);
  plan.forEach(function (p) {
    var range = p.sh.getRange(p.row, p.col);
    var before = Parser.parseCellNote(p.note);
    var note = [before.note, p.split.note].filter(Boolean).join('\n');
    range.setValue(p.split.clean);
    range.setNote(Parser.formatCellNote({ status: before.status, forName: p.split.clean, note: note, by: 'inline-notes move', at: stamp }));
    logEdit_(ss, 'inline-notes move', 'move note', p.sh.getName(), range.getA1Notation(), p.raw, p.split.clean + ' | note: ' + p.split.note);
  });
  ui.alert('Done. ' + plan.length + ' cells cleaned. Every change is in the _LOG tab.');
}

function conflictsFor_(ss, req) {
  var name = String(req.name || '').trim();
  if (!name) return [];
  var model = Parser.buildModel(collectInput_(ss, { year: req.year, row: req.row, col: req.col, value: name }));
  var settings = model.settings;
  var cls = Parser.classifyCell(name, settings);
  if (!cls || cls.type !== 'person') return [];
  var aliasMap = Parser.parseAliases(readTab_(ss, TAB_ALIASES));
  var wanted = cls.names.map(function (n) { return aliasMap[n] || n; });
  return model.conflicts.filter(function (c) {
    return c.year === req.year && c.row === req.row && c.cols.indexOf(req.col) >= 0 && wanted.indexOf(c.name) >= 0;
  });
}

function cellText_(ss, sh, row, col) {
  var v = sh.getRange(row, col).getValue();
  if (v instanceof Date) return Utilities.formatDate(v, ss.getSpreadsheetTimeZone(), 'd-M');
  return String(v === null || v === undefined ? '' : v);
}

function validateTarget_(ss, req) {
  req.year = Number(req.year);
  req.row = Number(req.row);
  req.col = Number(req.col);
  var settings = loadSettings_(ss);
  if (settings.WRITE_YEARS.indexOf(req.year) < 0) {
    throw new Error('Year ' + req.year + ' is read-only. Writable years: ' + settings.WRITE_YEARS.join(', '));
  }
  var sh = ss.getSheetByName(String(req.year));
  if (!sh) throw new Error('Tab "' + req.year + '" not found.');
  var parsed = Parser.parseYear(readYearValues_(ss, sh), req.year);
  if (!parsed.layout) throw new Error('Could not read the layout of tab ' + req.year + '.');
  var isChurchCol = parsed.layout.churches.some(function (c) { return c.col + 1 === req.col; });
  var isWeekRow = parsed.weeks.some(function (w) { return w.row === req.row; });
  if (!isChurchCol || !isWeekRow) {
    throw new Error('That cell is not a church/weekend cell in tab ' + req.year + '. Reload and try again.');
  }
}

// ---------- churches & services ----------

/**
 * Create or update a church and its services.
 * req: { name, originalName, region, services: [{day,start,end}], addColumnYears: [2026, ...] }
 */
function saveChurch(req) {
  var session = requireEditor_(req && req.token);
  var ss = getSS_();
  ensureHelperTabs_(ss);
  var name = Parser.churchKey(req.name);
  if (!name) throw new Error('Church name is required.');
  var original = Parser.churchKey(req.originalName || req.name);
  var settings = loadSettings_(ss);

  var services = (req.services || []).map(function (s) {
    var day = Parser.normalizeDay(s.day);
    var start = Parser.parseTime(s.start);
    var end = Parser.parseTime(s.end);
    if (!day) throw new Error('Pick a day for every service.');
    if (start === null) throw new Error('Start time must look like 17:00.');
    if (String(s.end || '').trim() && (end === null || end <= start)) {
      throw new Error('End time must be after start time (' + s.start + ').');
    }
    return [name, req.region || '', day, Parser.fmtTime(start), end === null ? '' : Parser.fmtTime(end)];
  });

  var lock = LockService.getDocumentLock() || LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('Someone else is saving right now. Please try again.');
  try {
    var sh = ss.getSheetByName(TAB_CHURCHES);
    var data = readTab_(ss, TAB_CHURCHES); // times already as "HH:mm"
    var header = data[0];
    var keep = data.slice(1).filter(function (r) {
      var k = Parser.churchKey(r[0]);
      return k && k !== original && k !== name;
    });
    var rows = services.length ? services : [[name, req.region || '', '', '', '']];
    var all = keep.concat(rows).sort(function (a, b) { return String(a[0]) < String(b[0]) ? -1 : 1; });
    sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), header.length).clearContent();
    sh.getRange(2, 1, all.length, 5).setValues(all.map(function (r) {
      return [r[0], r[1], r[2], String(r[3] || ''), String(r[4] || '')];
    }));
    sh.getRange(2, 4, all.length, 2).setNumberFormat('@');

    var added = [];
    (req.addColumnYears || []).forEach(function (y) {
      y = Number(y);
      if (settings.WRITE_YEARS.indexOf(y) < 0) return;
      if (addChurchColumn_(ss, y, name)) added.push(y);
    });
    logEdit_(ss, session.name, 'church', TAB_CHURCHES, name, '',
      (req.region || '') + ' | ' + rows.map(function (r) { return r[2] + ' ' + r[3] + (r[4] ? '-' + r[4] : ''); }).join(', ') +
      (added.length ? ' | column added to ' + added.join(', ') : ''));
    return { ok: true, addedColumns: added };
  } finally {
    lock.releaseLock();
  }
}

/** Insert a new church column right after the last church column of a year tab. */
function addChurchColumn_(ss, year, name) {
  var sh = ss.getSheetByName(String(year));
  if (!sh) return false;
  var layout = Parser.detectLayout(readYearValues_(ss, sh));
  if (!layout || !layout.churches.length) return false;
  var exists = layout.churches.some(function (c) { return Parser.churchKey(c.name) === name; });
  if (exists) return false;
  var last = layout.churches[layout.churches.length - 1].col + 1;
  sh.insertColumnAfter(last);
  sh.getRange(layout.headerRow + 1, last + 1).setValue(name);
  return true;
}

// ---------- setup ----------

/** Create helper tabs if missing and seed them from the year tabs. Safe to run again. */
function setup() {
  requireSheetUi_();
  var ss = getSS_();
  var created = ensureHelperTabs_(ss);
  var settings = loadSettings_(ss);

  if (created.indexOf(TAB_CHURCHES) >= 0) {
    var seen = {}, rows = [];
    settings.READ_YEARS.slice().sort().reverse().forEach(function (y) {
      var sh = ss.getSheetByName(String(y));
      if (!sh) return;
      var layout = Parser.detectLayout(readYearValues_(ss, sh));
      if (!layout) return;
      layout.churches.forEach(function (c) {
        var k = Parser.churchKey(c.name);
        if (seen[k]) {
          if (!seen[k][1] && c.region) seen[k][1] = c.region;
          return;
        }
        seen[k] = [k, c.region || '', '', '', ''];
        rows.push(seen[k]);
      });
    });
    if (rows.length) {
      var shc = ss.getSheetByName(TAB_CHURCHES);
      shc.getRange(2, 1, rows.length, 5).setValues(rows);
      shc.getRange(2, 4, rows.length, 2).setNumberFormat('@');
    }
  }
  if (created.indexOf(TAB_ALIASES) >= 0) refreshAliasSuggestions();

  var msg = created.length
    ? 'Created: ' + created.join(', ') + '. Next: fill in service days/times in _CHURCHES and approve names in _ALIASES.'
    : 'Helper tabs already exist. Nothing overwritten.';
  if (!hasPassword_()) msg += '\n\nEditing in the app is disabled until you set a password: Preacher Schedule → Set editor password.';
  SpreadsheetApp.getUi().alert(msg);
  return msg;
}

/** Add new name-merge suggestions to _ALIASES (existing rows are kept). */
function refreshAliasSuggestions() {
  requireSheetUi_();
  var ss = getSS_();
  ensureHelperTabs_(ss);
  var model = Parser.buildModel(collectInput_(ss));
  var sh = ss.getSheetByName(TAB_ALIASES);
  var existing = {};
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    existing[Parser.normalizeName(r[0])] = true;
  });
  var rows = Parser.suggestAliases(model.nameCounts)
    .filter(function (s) { return !existing[s.variant]; })
    .map(function (s) { return [s.variant, s.canonical, '', s.reason]; });
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
  return rows.length;
}

function ensureHelperTabs_(ss) {
  var created = [];
  var defs = [
    [TAB_CHURCHES, ['Church', 'Region', 'Day (SAT/SUN/FRI)', 'Start (HH:MM)', 'End (HH:MM)']],
    [TAB_ALIASES, ['Variant', 'Canonical', 'Approved (YES)', 'Reason']],
    [TAB_SETTINGS, ['Key', 'Value', 'Description']],
    [TAB_PREACHERS, ['Name', 'Ministry (blank = ours)']]
  ];
  defs.forEach(function (d) {
    if (ss.getSheetByName(d[0])) return;
    var sh = ss.insertSheet(d[0], ss.getNumSheets());
    sh.getRange(1, 1, 1, d[1].length).setValues([d[1]]).setFontWeight('bold').setBackground('#E5E7EB');
    sh.setFrozenRows(1);
    created.push(d[0]);
  });
  if (created.indexOf(TAB_SETTINGS) >= 0) {
    var s = Parser.DEFAULT_SETTINGS;
    ss.getSheetByName(TAB_SETTINGS).getRange(2, 1, 7, 3).setValues([
      ['EVENT_KEYWORDS', s.EVENT_KEYWORDS.join(', '), 'Cells containing these words are events, not preachers'],
      ['NO_CONFLICT_KEYWORDS', s.NO_CONFLICT_KEYWORDS.join(', '), 'Preacher cells with these words are never conflicts'],
      ['JOINT_SERVICE_MIN_CHURCHES', s.JOINT_SERVICE_MIN_CHURCHES, 'Same name in this many churches one weekend = joint service'],
      ['TRAVEL_BUFFER_MIN', s.TRAVEL_BUFFER_MIN, 'Minutes needed between services at different churches'],
      ['DEFAULT_SERVICE_MIN', s.DEFAULT_SERVICE_MIN, 'Service length used when End is empty'],
      ['READ_YEARS', s.READ_YEARS.join(', '), 'Year tabs the app reads'],
      ['WRITE_YEARS', s.WRITE_YEARS.join(', '), 'Year tabs the app may write to']
    ]);
  }
  addMissingSettings_(ss);
  return created;
}

/** Add settings keys introduced after the _SETTINGS tab was first created. Existing values are kept. */
function addMissingSettings_(ss) {
  var sh = ss.getSheetByName(TAB_SETTINGS);
  if (!sh) return;
  var have = {};
  sh.getDataRange().getValues().forEach(function (r) { have[String(r[0]).trim().toUpperCase()] = true; });
  var s = Parser.DEFAULT_SETTINGS;
  [
    ['MINISTRIES', s.MINISTRIES.join(', '), 'Ministry choices for guest preachers (blank = ours)'],
    ['CONFIRM_WINDOW_WEEKS', s.CONFIRM_WINDOW_WEEKS, 'How many weeks ahead the Confirmations page shows by default']
  ].forEach(function (row) { if (!have[row[0]]) sh.appendRow(row); });
}
