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
  years.forEach(function (y) { y.writable = y.year >= 2026; });
  function input() { return { years: years, churchRows: churchRows, aliasRows: [], settingsRows: [] }; }
  function yearOf(n) { return years.filter(function (y) { return y.year === +n; })[0]; }
  function cell(req) { var r = yearOf(req.year).values[req.row - 1] || []; return String(r[req.col - 1] || ''); }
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
    getAppData: function () {
      var m = Parser.buildModel(input());
      m.sheetUrl = 'https://docs.google.com/spreadsheets/d/PREVIEW/edit';
      m.setupDone = churchRows.length > 0;
      return m;
    },
    previewAssignment: function (req) { return { current: cell(req), conflicts: conflictsFor(req) }; },
    saveAssignment: function (req) {
      requireEditor(req.token);
      var cur = cell(req);
      if (String(req.expected || '').trim() !== cur.trim()) return { ok: false, changed: true, current: cur };
      var c = conflictsFor(req);
      if (c.length && !req.force) return { ok: false, conflicts: c, current: cur };
      yearOf(req.year).values[req.row - 1][req.col - 1] = req.name;
      return { ok: true, conflicts: c };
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
  .replace("<?!= include('Styles'); ?>", () => read('Styles.html'))
  .replace("<?!= include('App.js'); ?>", () => mock + read('App.js.html'));
fs.writeFileSync(outPath, html);
console.log('Wrote', outPath);
