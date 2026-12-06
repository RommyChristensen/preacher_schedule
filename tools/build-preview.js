// Build a standalone HTML preview of the web app with a mocked google.script.run.
// Usage: node tools/build-preview.js <fixture.json> <out.html> [churchRows.json]
// fixture.json: [{year, sheetName, gid, values: [[...]]}] exported from the workbook
// (date cells as "d-M" strings, like Code.gs produces).
const fs = require('fs');
const path = require('path');
const dir = path.join(__dirname, '..', 'apps-script');
const read = f => fs.readFileSync(path.join(dir, f), 'utf8');

const [fixturePath, outPath, churchPath] = process.argv.slice(2);
if (!fixturePath || !outPath) {
  console.error('Usage: node tools/build-preview.js <fixture.json> <out.html> [churchRows.json]');
  process.exit(1);
}
const fixture = JSON.parse(fs.readFileSync(fixturePath, 'utf8'));
const churchRows = churchPath ? JSON.parse(fs.readFileSync(churchPath, 'utf8')) : [];

const mock = `<script>
${read('Parser.gs').replace('if (typeof module', 'if (false && typeof module')}
(function () {
  var years = ${JSON.stringify(fixture)};
  var churchRows = ${JSON.stringify(churchRows)};
  var preacherRows = [['Name', 'Ministry']];
  years.forEach(function (y) { y.writable = y.year >= 2026; y.notes = y.values.map(function () { return []; }); });
  function input() { return { years: years, churchRows: churchRows, aliasRows: [], settingsRows: [], preacherRows: preacherRows }; }
  function yearOf(n) { return years.filter(function (y) { return y.year === +n; })[0]; }
  function cell(req) { var r = yearOf(req.year).values[req.row - 1] || []; return String(r[req.col - 1] || ''); }
  function noteAt(req) { return String((yearOf(req.year).notes[req.row - 1] || [])[req.col - 1] || ''); }
  function setNote(req, text) { var y = yearOf(req.year); (y.notes[req.row - 1] = y.notes[req.row - 1] || [])[req.col - 1] = text; }
  function same(a, b) { return String(a || '').replace(/\\s+/g, ' ').trim().toUpperCase() === String(b || '').replace(/\\s+/g, ' ').trim().toUpperCase(); }
  function stamp() { return new Date().toISOString().slice(0, 16).replace('T', ' '); }
  function conflictsFor(req) {
    if (!req.name) return [];
    var y = yearOf(req.year), r = y.values[req.row - 1], old = r[req.col - 1];
    r[req.col - 1] = req.name;
    var m = Parser.buildModel(input());
    r[req.col - 1] = old;
    var names = (Parser.classifyCell(req.name, m.settings) || { names: [] }).names;
    return m.conflicts.filter(function (c) {
      return c.year === +req.year && c.row === +req.row && c.cols.indexOf(+req.col) >= 0 && names.indexOf(c.name) >= 0;
    });
  }
  // Mirrors the server's auth rules. Preview password: demo1234
  var sessions = {};
  function requireEditor(t) {
    if (!t || !sessions[t]) throw new Error('AUTH: Your editing session has expired. Please unlock again.');
    return sessions[t];
  }
  var api = {
    getAuthStatus: function (t) { return { hasPassword: true, valid: !!sessions[t], name: sessions[t] ? sessions[t].name : '' }; },
    login: function (pw, name) {
      if (!String(name || '').trim()) throw new Error('Please enter your name (it is written to the edit log).');
      if (pw !== 'demo1234') throw new Error('Wrong password.');
      var t = 'tok' + Math.random().toString(36).slice(2) + Math.random().toString(36).slice(2) + Date.now();
      sessions[t] = { name: String(name).trim() };
      return { token: t, name: String(name).trim() };
    },
    logout: function (t) { delete sessions[t]; return true; },
    getAppData: function (t) {
      var m = Parser.buildModel(input());
      delete m.nameCounts;
      if (!sessions[t]) {
        delete m.notes;
        m.years.forEach(function (y) { y.weeks.forEach(function (w) { Object.keys(w.cells).forEach(function (c) { delete w.cells[c].hasNote; }); }); });
      }
      m.sheetUrl = 'https://docs.google.com/spreadsheets/d/PREVIEW/edit';
      m.setupDone = churchRows.length > 0;
      m.hasPassword = true;
      return m;
    },
    getPrivateData: function (t) { requireEditor(t); return { notes: Parser.buildModel(input()).notes }; },
    previewAssignment: function (req) {
      var cur = cell(req), info = Parser.parseCellNote(noteAt(req));
      var stale = info.structured && info.forName && !same(info.forName, cur);
      return { current: cur, status: stale ? 'pending' : info.status, stale: !!stale,
        note: sessions[req.token] ? info.note : null, conflicts: same(req.name, cur) ? [] : conflictsFor(req) };
    },
    saveAssignment: function (req) {
      var s = requireEditor(req.token);
      var cur = cell(req);
      if (String(req.expected || '').trim() !== cur.trim()) return { ok: false, changed: true, current: cur };
      var newVal = String(req.name || '').trim(), changed = !same(newVal, cur);
      var c = changed ? conflictsFor(req) : [];
      if (c.length && !req.force) return { ok: false, conflicts: c, current: cur };
      if (!newVal) { yearOf(req.year).values[req.row - 1][req.col - 1] = ''; setNote(req, ''); return { ok: true, conflicts: [] }; }
      var before = Parser.parseCellNote(noteAt(req));
      var status = req.status != null ? req.status : (changed ? 'pending' : before.status);
      var note = req.note != null ? String(req.note) : before.note;
      yearOf(req.year).values[req.row - 1][req.col - 1] = newVal;
      setNote(req, Parser.formatCellNote({ status: status, forName: newVal, note: note, by: s.name, at: stamp() }));
      return { ok: true, conflicts: c };
    },
    setStatus: function (req) {
      var s = requireEditor(req.token);
      var cur = cell(req);
      if (!cur.trim() || !same(cur, req.expectedName)) return { ok: false, changed: true, current: cur };
      var before = Parser.parseCellNote(noteAt(req));
      setNote(req, Parser.formatCellNote({ status: req.status, forName: cur.trim(), note: before.note, by: s.name, at: stamp() }));
      return { ok: true, status: req.status };
    },
    savePreacher: function (req) {
      requireEditor(req.token);
      var n = Parser.normalizeName(req.name);
      preacherRows = preacherRows.filter(function (r, i) { return i === 0 || Parser.normalizeName(r[0]) !== n; });
      if (String(req.ministry || '').trim()) preacherRows.push([n, String(req.ministry).trim()]);
      return { ok: true };
    },
    saveChurch: function (req) {
      requireEditor(req.token);
      var name = req.name.toUpperCase().trim();
      churchRows = churchRows.filter(function (r, i) { return i === 0 || String(r[0]).toUpperCase().trim() !== name; });
      if (!churchRows.length) churchRows.push(['Church', 'Region', 'Day', 'Start', 'End']);
      (req.services.length ? req.services : [{ day: '', start: '', end: '' }]).forEach(function (s) {
        churchRows.push([name, req.region, s.day, s.start, s.end]);
      });
      return { ok: true, addedColumns: [] };
    }
  };
  function runner(ok, fail) {
    var o = {
      withSuccessHandler: function (f) { return runner(f, fail); },
      withFailureHandler: function (f) { return runner(ok, f); }
    };
    Object.keys(api).forEach(function (k) {
      o[k] = function () {
        var args = arguments;
        setTimeout(function () {
          try { var r = api[k].apply(null, args); ok && ok(JSON.parse(JSON.stringify(r))); }
          catch (e) { fail ? fail(e) : console.error(e); }
        }, 80);
      };
    });
    return o;
  }
  window.google = { script: { run: runner() } };
})();
</script>`;

let html = read('Index.html')
  // function replacements: the inserted code contains "$&", which a string replacement would expand
  .replace('<?!= appEnv ?>', () => '{"launcherUrl":"https://rommychristensen.github.io/preacher_schedule/","fromLauncher":/[?&]src=launcher/.test(location.search)}')
  .replace("<?!= include('Styles'); ?>", () => read('Styles.html'))
  .replace("<?!= include('App.js'); ?>", () => mock + read('App.js.html'));
fs.writeFileSync(outPath, html);
console.log('Wrote', outPath);
