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

test('cell notes: round trip, free text kept, multi-line notes', () => {
  const txt = P.formatCellNote({ status: 'confirmed', forName: 'LUKE WATERS', note: 'line 1\nline 2', by: 'Rommy', at: '2026-12-06 14:03' });
  const back = P.parseCellNote(txt);
  assert.strictEqual(back.status, 'confirmed');
  assert.strictEqual(back.forName, 'LUKE WATERS');
  assert.strictEqual(back.note, 'line 1\nline 2');
  const human = P.parseCellNote('SPECIAL SERVICE:\n\nSTEP IN READY');
  assert.strictEqual(human.status, 'pending');
  assert.strictEqual(human.structured, false);
  assert.strictEqual(human.note, 'SPECIAL SERVICE:\n\nSTEP IN READY');
  assert.strictEqual(P.formatCellNote({ status: 'pending', note: '' }), '');
});

test('status: stale when the name changed, declined skips conflicts, notes kept separate', () => {
  const values = grid([
    ['', 'JANUARI', '9-10', '', '', 'BETA', 'BETA', '', ''],      // would be red (overlap)
    ['', '', '16-17', '', 'NEW NAME', '', '', '', '']
  ]);
  const notes = [];
  notes[1] = []; notes[1][5] = 'Status: Declined\nFor: BETA';                         // sheet row 2, col F
  notes[2] = []; notes[2][4] = 'Status: Confirmed\nFor: OLD NAME\nNote: secret phone'; // sheet row 3, col E
  const m = P.buildModel({ years: [{ year: 2027, values, notes }], churchRows, aliasRows: [], settingsRows: [],
    preacherRows: [['Name', 'Ministry'], ['beta', 'Young Adult']] });
  assert.strictEqual(m.conflicts.length, 0, 'declined booking must not conflict');
  const w0 = m.years[0].weeks[0], w1 = m.years[0].weeks[1];
  assert.strictEqual(w0.cells[6].status, 'declined');
  assert.strictEqual(w0.cells[7].status, 'pending');
  assert.strictEqual(w1.cells[5].status, 'pending');
  assert.strictEqual(w1.cells[5].stale, true);
  assert.strictEqual(m.notes['2027|3|5'].text, 'secret phone');
  assert.ok(!JSON.stringify(m.years).includes('secret phone'), 'note text must only live in model.notes');
  assert.strictEqual(m.preachers.find(p => p.name === 'BETA').ministry, 'Young Adult');
});

test('splitInlineNote moves markers but leaves streaming/events alone', () => {
  assert.deepStrictEqual(P.splitInlineNote('LUKE WATERS (CONFIRM) ', S), { clean: 'LUKE WATERS', note: 'CONFIRM' });
  assert.deepStrictEqual(P.splitInlineNote('TEGAR EKSAFANDI\n(CONFIRM)', S), { clean: 'TEGAR EKSAFANDI', note: 'CONFIRM' });
  assert.deepStrictEqual(P.splitInlineNote('She Sonia ✅', S), { clean: 'She Sonia', note: '✅' });
  assert.strictEqual(P.splitInlineNote('MARGARET WU (STREAMING)', S), null);
  assert.strictEqual(P.splitInlineNote('PPM (ALL)', S), null);
  assert.strictEqual(P.splitInlineNote('ANGELA', S), null);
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
