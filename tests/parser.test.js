// Run: node --test tests/
const test = require('node:test');
const assert = require('node:assert');
const P = require('../apps-script/Parser.gs');

const S = P.parseSettings([]);

test('parseWeekend handles plain, auto-converted and month-crossing labels', () => {
  assert.strictEqual(P.parseWeekend('16-17', 2027, 0).iso, '2027-01-16');
  // "02-03" auto-converted by Sheets into 2 March, re-emitted by Code.gs as "2-3"
  assert.strictEqual(P.parseWeekend('2-3', 2027, 0).iso, '2027-01-02');
  // Jan 31 – Feb 1 listed under FEBRUARI
  assert.strictEqual(P.parseWeekend('31-1', 2026, 1).iso, '2026-01-31');
  // May 31 – Jun 1 listed under MEI
  assert.strictEqual(P.parseWeekend('31-1', 2025, 4).iso, '2025-05-31');
  // Feb 28 – Mar 1 listed under MARET
  assert.strictEqual(P.parseWeekend('28-1', 2026, 2).iso, '2026-02-28');
  assert.strictEqual(P.parseWeekend('', 2026, 2), null);
  assert.strictEqual(P.parseWeekend('16-17', 2026, null), null);
});

test('normalizeName / splitNames clean up the usual noise', () => {
  assert.strictEqual(P.normalizeName('anGELA'), 'ANGELA');
  assert.strictEqual(P.normalizeName('RAYMOND CHOW\n(CONFIRM) '), 'RAYMOND CHOW');
  assert.strictEqual(P.normalizeName('She Sonia ✅'), 'SHE SONIA');
  assert.strictEqual(P.normalizeName('Pdp.Friangga'), 'PDP. FRIANGGA');
  assert.deepStrictEqual(P.splitNames('STANLEY - MICHELLE'), ['STANLEY', 'MICHELLE']);
  assert.deepStrictEqual(P.splitNames('AMOS & HELENA'), ['AMOS', 'HELENA']);
});

test('classifyCell separates events, streaming and people', () => {
  assert.strictEqual(P.classifyCell('PPM', S).type, 'event');
  assert.strictEqual(P.classifyCell('-', S).type, 'event');
  assert.strictEqual(P.classifyCell('Jeremy cancel', S).type, 'event');
  assert.strictEqual(P.classifyCell('LIVE STREAMING SBY', S).type, 'event');
  const s = P.classifyCell('MARGARET WU (STREAMING)', S);
  assert.strictEqual(s.type, 'person');
  assert.strictEqual(s.noConflict, true);
  assert.deepStrictEqual(s.names, ['MARGARET WU']);
});

test('aliases are applied only when approved, and chains resolve', () => {
  const map = P.parseAliases([
    ['Variant', 'Canonical', 'Approved', 'Reason'],
    ['DESSY NATALIA', 'DESI NATALIA', 'YES'],
    ['ROOSLINE', 'ROOSELINE', 'yes'],
    ['ROOSELINE', 'PDM. ROOSELINE', 'YES'],
    ['YENNY', 'HENNY', '']
  ]);
  assert.strictEqual(map['DESSY NATALIA'], 'DESI NATALIA');
  assert.strictEqual(map['ROOSLINE'], 'PDM. ROOSELINE');
  assert.strictEqual(map['YENNY'], undefined);
});

function grid(rows) {
  return [
    ['TEMA', 'BULAN', 'TANGGAL', 'NOTE', 'CHURCH A', 'CHURCH B', 'CHURCH C', 'CHURCH D', 'DILUAR AOG/DILUAR REGIONAL'],
    ...rows
  ];
}
const churchRows = [
  ['Church', 'Region', 'Day', 'Start', 'End'],
  ['CHURCH A', 'R1', 'SAT', '17:00', '19:00'],
  ['CHURCH B', 'R1', 'SUN', '10:00', '12:00'],
  ['CHURCH C', 'R2', 'SUN', '11:00', '13:00'],
  ['CHURCH C', 'R2', 'SUN', '16:00', '18:00']
];

test('conflict levels follow service times', () => {
  const values = grid([
    ['T1', 'JANUARI', '2-3', '', 'ALPHA', 'ALPHA', '', '', ''],        // SAT vs SUN -> ok
    ['', '', '9-10', '', '', 'BETA', 'BETA', '', ''],                // SUN 10-12 vs SUN 11-13 -> red
    ['', '', '16-17', '', 'GAMMA', '', '', 'GAMMA', ''],             // D has no times -> amber
    ['', '', '23-24', '', 'DELTA', '', '', '', 'DELTA UMUM KKR'],    // outside note -> amber
    ['', '', '30-31', '', 'X Y', 'X Y', 'X Y', 'X Y', '']            // joint service -> ignored
  ]);
  const m = P.buildModel({ years: [{ year: 2027, values, writable: true }], churchRows, aliasRows: [], settingsRows: [] });
  const by = Object.fromEntries(m.conflicts.map(c => [c.name, c.level]));
  assert.strictEqual(by.ALPHA, undefined);
  assert.strictEqual(by.BETA, 'red');
  assert.strictEqual(by.GAMMA, 'amber');
  assert.strictEqual(by.DELTA, 'amber');
  assert.strictEqual(by['X Y'], undefined);
  assert.strictEqual(m.cellFlags['2027|3|6'], 'red');
  assert.strictEqual(m.years[0].weeks.length, 5);
});

test('travel buffer turns a tight gap into a conflict', () => {
  const rows = churchRows.concat([['CHURCH D', 'R2', 'SUN', '12:30', '14:00']]);
  const values = grid([['', 'JANUARI', '2-3', '', '', 'EPS', '', 'EPS', '']]); // B ends 12:00, D starts 12:30
  const m = P.buildModel({ years: [{ year: 2027, values }], churchRows: rows, aliasRows: [], settingsRows: [] });
  assert.strictEqual(m.conflicts[0].level, 'red');
  const relaxed = P.buildModel({ years: [{ year: 2027, values }], churchRows: rows, aliasRows: [],
    settingsRows: [['TRAVEL_BUFFER_MIN', 15]] });
  assert.strictEqual(relaxed.conflicts.length, 0);
});

test('layout detection with a MATRIX region row above the header', () => {
  const values = [
    ['', '', '', '', 'MATRIX JAKARTA', '', 'MATRIX BANDUNG', '', ''],
    ['TEMA', 'BULAN', 'TANGGAL', 'JUDUL / NOTE', 'PURI', 'PLUIT', 'BANDUNG', 'KBP', 'DILUAR AOG'],
    ['', 'JANUARI', '2-3', '', 'A', '', '', '', '']
  ];
  const l = P.detectLayout(values);
  assert.strictEqual(l.headerRow, 1);
  assert.deepStrictEqual(l.churches.map(c => c.name + '/' + c.region), ['PURI/JAKARTA', 'PLUIT/JAKARTA', 'BANDUNG/BANDUNG', 'KBP/BANDUNG']);
  assert.strictEqual(l.diluarCol, 8);
});

// Optional: run against an exported copy of the real workbook.
// FIXTURE=/path/to/fixture.json node --test tests/
if (process.env.FIXTURE) {
  test('real workbook fixture parses cleanly', () => {
    const fx = require(process.env.FIXTURE);
    const m = P.buildModel({ years: fx, churchRows: [], aliasRows: [], settingsRows: [] });
    for (const y of m.years) {
      assert.strictEqual(y.weeks.length, 52, 'weeks in ' + y.year);
      assert.deepStrictEqual(y.problems, [], 'problems in ' + y.year);
    }
  });
}
