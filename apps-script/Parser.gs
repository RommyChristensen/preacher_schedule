/**
 * Parser.gs — pure logic, no Apps Script services.
 * Turns raw sheet values into a schedule model and computes conflicts.
 * Kept free of SpreadsheetApp etc. so it can be tested with Node (see tests/).
 */
var Parser = (function () {
  'use strict';

  var MONTHS = {
    JANUARI: 0, JANUARY: 0, JAN: 0,
    FEBRUARI: 1, FEBRUARY: 1, FEB: 1,
    MARET: 2, MARCH: 2, MAR: 2,
    APRIL: 3, APR: 3,
    MEI: 4, MAY: 4,
    JUNI: 5, JUNE: 5, JUN: 5,
    JULI: 6, JULY: 6, JUL: 6,
    AGUSTUS: 7, AUGUST: 7, AGU: 7, AUG: 7,
    SEPTEMBER: 8, SEP: 8, SEPT: 8,
    OKTOBER: 9, OCTOBER: 9, OKT: 9, OCT: 9,
    NOVEMBER: 10, NOV: 10,
    DESEMBER: 11, DECEMBER: 11, DES: 11, DEC: 11
  };
  var MONTH_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

  var DAY_CODES = {
    SAT: 'SAT', SABTU: 'SAT', SATURDAY: 'SAT', SAB: 'SAT',
    SUN: 'SUN', MINGGU: 'SUN', SUNDAY: 'SUN', MIN: 'SUN',
    FRI: 'FRI', JUMAT: 'FRI', "JUM'AT": 'FRI', FRIDAY: 'FRI', JUM: 'FRI'
  };
  // Offset of each service day from the weekend's Saturday.
  var DAY_OFFSET = { FRI: -1, SAT: 0, SUN: 1 };

  var DEFAULT_SETTINGS = {
    EVENT_KEYWORDS: ['LIVE STREAMING', 'PPM', 'KKR', 'CONFERENCE', 'NATAL', 'CHRISTMAS', 'CANCEL', 'TBA', 'TBC',
      'LIBUR', 'IBADAH GABUNGAN', 'IBADAH BERSAMA'],
    NO_CONFLICT_KEYWORDS: ['STREAMING', 'ONLINE'],
    // The same text in this many churches on one weekend = a joint/streamed service, not a conflict.
    JOINT_SERVICE_MIN_CHURCHES: 4,
    TRAVEL_BUFFER_MIN: 60,
    DEFAULT_SERVICE_MIN: 120,
    READ_YEARS: [2025, 2026, 2027],
    WRITE_YEARS: [2026, 2027],
    MINISTRIES: ['Family', 'Young Adult', 'Umum', 'Guest'],
    CONFIRM_WINDOW_WEEKS: 8
  };

  var STATUS_WORDS = {
    CONFIRMED: 'confirmed', CONFIRM: 'confirmed', YES: 'confirmed', YA: 'confirmed', OK: 'confirmed',
    DECLINED: 'declined', DECLINE: 'declined', NO: 'declined', TIDAK: 'declined', CANCELLED: 'declined', CANCELED: 'declined',
    PENDING: 'pending'
  };
  var NOTE_KEY_RE = /^\s*(Status|For|Note|Updated)\s*:\s?(.*)$/i;

  var TITLE_RE = /^(PDT|PDP|PDM|PS|PST|KO|KAK|CE|BU|PAK|IBU|MR|MRS|MS|SDR|SDRI)\.?\s+/;

  // ---------- small helpers ----------

  function str(v) {
    return v === null || v === undefined ? '' : String(v);
  }

  function upperTrim(v) {
    return str(v).toUpperCase().replace(/\s+/g, ' ').trim();
  }

  function churchKey(name) {
    return upperTrim(name);
  }

  function pad2(n) {
    return (n < 10 ? '0' : '') + n;
  }

  function isoUTC(d) {
    return d.getUTCFullYear() + '-' + pad2(d.getUTCMonth() + 1) + '-' + pad2(d.getUTCDate());
  }

  function escapeRe(s) {
    return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }

  function hasKeyword(upperText, keyword) {
    var kw = upperTrim(keyword);
    if (!kw) return false;
    var re = new RegExp('(^|[^A-Z0-9])' + escapeRe(kw) + '([^A-Z0-9]|$)');
    return re.test(upperText);
  }

  function parseList(v) {
    if (Array.isArray(v)) return v;
    return str(v).split(',').map(function (s) { return s.trim(); }).filter(Boolean);
  }

  // ---------- months, dates, times ----------

  function parseMonth(v) {
    var s = upperTrim(v).replace(/[^A-Z]/g, '');
    if (s in MONTHS) return MONTHS[s];
    return null;
  }

  /**
   * Rebuild a weekend from a TANGGAL label like "16-17", "31-1", "28-1".
   * Values that were auto-converted to dates must be passed in as "d-M"
   * (Code.gs does that), which gives back the original day pair.
   * When the first day is larger than the second, the weekend crosses a month
   * boundary; the candidate whose first day is a Saturday wins.
   */
  function parseWeekend(label, year, monthIdx) {
    var s = str(label).trim();
    if (!s || monthIdx === null || monthIdx === undefined) return null;
    var m = s.match(/(\d{1,2})\s*[-–—]\s*(\d{1,2})/);
    var d1, d2;
    if (m) {
      d1 = +m[1];
      d2 = +m[2];
    } else {
      var single = s.match(/^(\d{1,2})\b/);
      if (!single) return null;
      d1 = +single[1];
      d2 = null;
    }
    if (d1 < 1 || d1 > 31) return null;

    var candidates = [];
    if (d2 !== null && d1 > d2) {
      candidates.push(new Date(Date.UTC(year, monthIdx - 1, d1)));
      candidates.push(new Date(Date.UTC(year, monthIdx, d1)));
    } else {
      candidates.push(new Date(Date.UTC(year, monthIdx, d1)));
    }
    var valid = candidates.filter(function (c) {
      if (c.getUTCDate() !== d1) return false;
      if (d2 === null) return true;
      var next = new Date(c.getTime() + 86400000);
      return d1 > d2 ? next.getUTCDate() === d2 : true;
    });
    if (!valid.length) return null;
    var pick = valid.filter(function (c) { return c.getUTCDay() === 6; })[0] || valid[0];
    var end = new Date(pick.getTime() + 86400000);
    return {
      iso: isoUTC(pick),
      isSaturday: pick.getUTCDay() === 6,
      pretty: pick.getUTCDate() + ' ' + MONTH_SHORT[pick.getUTCMonth()] +
        ' – ' + end.getUTCDate() + ' ' + MONTH_SHORT[end.getUTCMonth()]
    };
  }

  /** "17:00", "17.00", "1700", "9" -> minutes since midnight; null if empty/invalid. */
  function parseTime(v) {
    var s = str(v).trim();
    if (!s) return null;
    var m = s.match(/^(\d{1,2})(?:[:.](\d{2}))?$/) || s.match(/^(\d{2})(\d{2})$/);
    if (!m) return null;
    var h = +m[1], mi = m[2] ? +m[2] : 0;
    if (h > 23 || mi > 59) return null;
    return h * 60 + mi;
  }

  function fmtTime(min) {
    if (min === null || min === undefined) return '';
    return pad2(Math.floor(min / 60) % 24) + ':' + pad2(min % 60);
  }

  function normalizeDay(v) {
    var s = upperTrim(v);
    return DAY_CODES[s] || null;
  }

  // ---------- names ----------

  function stripNoise(raw) {
    return str(raw)
      .replace(/\([^)]*\)?/g, ' ')            // "(CONFIRM)", "(STREAMING)", unclosed "("
      .replace(/[✅✔☑️?*]/g, ' ');
  }

  function normalizeName(raw) {
    var s = stripNoise(raw).toUpperCase().replace(/\s+/g, ' ').trim();
    s = s.replace(/^[\s.,;:\-–—]+|[\s.,;:\-–—]+$/g, '');
    s = s.replace(/^(PDT|PDP|PDM|PS)(\.\s*|\s+)/, '$1. ');
    return s;
  }

  function splitNames(raw) {
    var cleaned = stripNoise(raw);
    return cleaned
      .split(/\s*&\s*|\s+[-–—]\s+|\s*\/\s*|\s+DAN\s+|\s*\+\s*|\s*\n\s*|\s*,\s*/i)
      .map(normalizeName)
      .filter(function (n) { return n.length >= 2 && /[A-Z]/.test(n); });
  }

  /** Classify a cell: placeholder/event (not a person) or person(s). */
  function classifyCell(raw, settings) {
    var text = str(raw).trim();
    if (!text) return null;
    var up = upperTrim(text);
    if (/^[-–—?xX.]+$/.test(up) || up === 'TBA' || up === 'TBC') {
      return { type: 'event', names: [], noConflict: true };
    }
    for (var i = 0; i < settings.EVENT_KEYWORDS.length; i++) {
      if (hasKeyword(up, settings.EVENT_KEYWORDS[i])) {
        return { type: 'event', names: [], noConflict: true };
      }
    }
    var noConflict = settings.NO_CONFLICT_KEYWORDS.some(function (k) { return hasKeyword(up, k); });
    var names = splitNames(text);
    if (!names.length) return { type: 'event', names: [], noConflict: true };
    return { type: 'person', names: names, noConflict: noConflict };
  }

  function levenshtein(a, b) {
    if (a === b) return 0;
    var prev = [], cur = [], i, j;
    for (j = 0; j <= b.length; j++) prev[j] = j;
    for (i = 1; i <= a.length; i++) {
      cur = [i];
      for (j = 1; j <= b.length; j++) {
        cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1,
          prev[j - 1] + (a.charAt(i - 1) === b.charAt(j - 1) ? 0 : 1));
      }
      prev = cur;
    }
    return prev[b.length];
  }

  /**
   * Suggest likely duplicate spellings. counts: {NAME: n}.
   * Returns [{variant, canonical, reason}] — suggestions only, never applied
   * until approved in the _ALIASES tab.
   */
  function suggestAliases(counts) {
    var names = Object.keys(counts);
    var out = [];
    var seen = {};
    function add(a, b, reason) {
      // canonical = the more frequent spelling (ties: the longer one)
      var canon = counts[a] > counts[b] || (counts[a] === counts[b] && a.length >= b.length) ? a : b;
      var variant = canon === a ? b : a;
      if (seen[variant]) return;
      seen[variant] = true;
      out.push({ variant: variant, canonical: canon, reason: reason });
    }
    for (var i = 0; i < names.length; i++) {
      for (var j = i + 1; j < names.length; j++) {
        var a = names[i], b = names[j];
        var sa = a.replace(TITLE_RE, ''), sb = b.replace(TITLE_RE, '');
        if (sa === sb) { add(a, b, 'same name with/without title'); continue; }
        if (sa.replace(/\s/g, '') === sb.replace(/\s/g, '')) { add(a, b, 'spacing differs'); continue; }
        var minLen = Math.min(sa.length, sb.length);
        var d = levenshtein(sa, sb);
        if ((minLen >= 5 && d === 1) || (minLen >= 9 && d === 2)) add(a, b, 'similar spelling');
      }
    }
    return out.sort(function (x, y) { return x.canonical < y.canonical ? -1 : 1; });
  }

  // ---------- cell notes (status + note) ----------

  /**
   * Read a cell note. App-written notes look like:
   *   Status: Confirmed / For: NAME / Note: free text (may span lines) / Updated: who · when
   * Anything else is treated as a plain human note (status pending), never discarded.
   */
  function parseCellNote(text) {
    var t = str(text).replace(/\r/g, '');
    var out = { status: 'pending', forName: '', note: '', updated: '', structured: false };
    if (!t.trim()) return out;
    var lines = t.split('\n');
    if (!lines.some(function (l) { return /^\s*(Status|For)\s*:/i.test(l); })) {
      out.note = t.trim();
      return out;
    }
    out.structured = true;
    var current = null;
    var extra = [];
    lines.forEach(function (l) {
      var m = l.match(NOTE_KEY_RE);
      if (m) {
        current = m[1].toUpperCase();
        var v = m[2].trim();
        if (current === 'STATUS') out.status = STATUS_WORDS[upperTrim(v)] || 'pending';
        else if (current === 'FOR') out.forName = v;
        else if (current === 'NOTE') out.note = v;
        else if (current === 'UPDATED') out.updated = v;
      } else if (current === 'NOTE') {
        out.note += '\n' + l;
      } else if (l.trim()) {
        extra.push(l);              // stray text a person typed into the note
      }
    });
    out.note = (out.note + (extra.length ? '\n' + extra.join('\n') : '')).trim();
    return out;
  }

  function formatCellNote(o) {
    var status = o.status === 'confirmed' ? 'Confirmed' : o.status === 'declined' ? 'Declined' : 'Pending';
    var note = str(o.note).trim();
    if (status === 'Pending' && !note) return '';
    var lines = ['Status: ' + status];
    if (str(o.forName).trim()) lines.push('For: ' + str(o.forName).trim());
    if (note) lines.push('Note: ' + note);
    if (o.by || o.at) lines.push('Updated: ' + [o.by, o.at].filter(Boolean).join(' · '));
    return lines.join('\n');
  }

  /**
   * For the one-time "move inline notes" tool: split "NAME (note) ✅" into a clean name and note text.
   * Returns null when there is nothing to move, or when the marker matters to the conflict check
   * (events, STREAMING/ONLINE) — those stay in the cell.
   */
  function splitInlineNote(raw, settings) {
    var text = str(raw);
    if (!text.trim()) return null;
    var cls = classifyCell(text, settings);
    if (!cls || cls.type !== 'person' || cls.noConflict) return null;
    var parts = [];
    var clean = text.replace(/\(([^)]*)\)?/g, function (m, inner) {
      if (inner.trim()) parts.push(inner.trim());
      return ' ';
    });
    if (/[\u2705\u2714\u2611]/.test(clean)) {
      parts.push('✅');
      clean = clean.replace(/[\u2705\u2714\u2611\uFE0F]/g, ' ');
    }
    if (/\?\s*$/.test(clean)) {
      parts.push('?');
      clean = clean.replace(/\?\s*$/, '');
    }
    clean = clean.replace(/\s+/g, ' ').trim();
    if (!parts.length || !clean) return null;
    return { clean: clean, note: parts.join('; ') };
  }

  /** _PREACHERS rows: Name | Ministry  →  {CANONICAL NAME: ministry} */
  function parsePreachers(rows, canon) {
    var map = {};
    (rows || []).forEach(function (r, i) {
      if (i === 0 && upperTrim(r[0]) === 'NAME') return;
      var n = normalizeName(r[0]);
      if (!n) return;
      n = canon ? canon(n) : n;
      var m = str(r[1]).trim();
      if (m) map[n] = m;
    });
    return map;
  }

  // ---------- settings / helper tabs ----------

  function parseSettings(rows) {
    var s = JSON.parse(JSON.stringify(DEFAULT_SETTINGS));
    (rows || []).forEach(function (r, i) {
      if (i === 0 && upperTrim(r[0]) === 'KEY') return;
      var key = upperTrim(r[0]).replace(/\s+/g, '_');
      if (!(key in s)) return;
      var val = r[1];
      if (Array.isArray(s[key])) {
        var list = parseList(val);
        s[key] = /YEARS$/.test(key) ? list.map(Number).filter(function (n) { return n > 2000; }) : list;
      } else {
        var n = Number(val);
        if (str(val).trim() !== '' && !isNaN(n)) s[key] = n;
      }
    });
    return s;
  }

  /** _ALIASES rows: Variant | Canonical | Approved (YES) | Reason */
  function parseAliases(rows) {
    var map = {};
    (rows || []).forEach(function (r, i) {
      if (i === 0 && upperTrim(r[0]) === 'VARIANT') return;
      var approved = upperTrim(r[2]);
      if (approved !== 'YES' && approved !== 'Y' && approved !== 'TRUE' && approved !== 'YA') return;
      var v = normalizeName(r[0]), c = normalizeName(r[1]);
      if (v && c && v !== c) map[v] = c;
    });
    // Resolve chains (A -> B -> C becomes A -> C); stop on cycles.
    Object.keys(map).forEach(function (k) {
      var target = map[k], guard = 0;
      while (map[target] && guard++ < 20) target = map[target];
      map[k] = target;
    });
    return map;
  }

  /** _CHURCHES rows: Church | Region | Day | Start | End */
  function parseChurches(rows, settings) {
    var churches = {};
    (rows || []).forEach(function (r, i) {
      if (i === 0 && upperTrim(r[0]) === 'CHURCH') return;
      var key = churchKey(r[0]);
      if (!key) return;
      var c = churches[key] || (churches[key] = { name: key, region: '', services: [] });
      if (str(r[1]).trim()) c.region = str(r[1]).trim();
      var day = normalizeDay(r[2]);
      var start = parseTime(r[3]);
      if (day && start !== null) {
        var end = parseTime(r[4]);
        if (end === null || end <= start) end = start + settings.DEFAULT_SERVICE_MIN;
        c.services.push({ day: day, start: start, end: end });
      }
    });
    Object.keys(churches).forEach(function (k) {
      churches[k].services.sort(function (a, b) {
        return (DAY_OFFSET[a.day] - DAY_OFFSET[b.day]) || (a.start - b.start);
      });
    });
    return churches;
  }

  // ---------- year tabs ----------

  /** Find header row and column roles in a year tab. Rows/cols returned 0-based. */
  function detectLayout(values) {
    var headerRow = -1, monthCol = -1;
    for (var r = 0; r < Math.min(values.length, 6) && headerRow < 0; r++) {
      for (var c = 0; c < Math.min((values[r] || []).length, 4); c++) {
        if (upperTrim(values[r][c]) === 'BULAN') { headerRow = r; monthCol = c; break; }
      }
    }
    if (headerRow < 0) return null;
    var header = values[headerRow].map(upperTrim);
    var dateCol = header.indexOf('TANGGAL');
    if (dateCol < 0) dateCol = monthCol + 1;
    var noteCol = -1;
    for (var k = dateCol + 1; k < header.length; k++) {
      if (/NOTE|JUDUL/.test(header[k])) { noteCol = k; break; }
      if (header[k]) break;
    }
    var start = Math.max(dateCol, noteCol) + 1;
    var diluarCol = -1;
    for (k = start; k < header.length; k++) {
      if (/^DILUAR/.test(header[k])) { diluarCol = k; break; }
    }
    var regionRow = headerRow > 0 && values[headerRow - 1].some(function (v) {
      return /MATRIX/.test(upperTrim(v));
    }) ? headerRow - 1 : -1;

    var churches = [];
    var region = '';
    var stop = diluarCol >= 0 ? diluarCol : header.length;
    for (k = start; k < stop; k++) {
      if (regionRow >= 0) {
        var rv = upperTrim(values[regionRow][k]);
        if (rv) region = rv.replace(/^MATRIX\s*/, '');
      }
      if (!header[k]) {
        if (diluarCol < 0) break;
        continue;
      }
      if (/^(GOAL|JUDUL|NOTE)/.test(header[k])) continue;
      churches.push({ name: header[k], col: k, region: region });
    }
    return {
      headerRow: headerRow,
      regionRow: regionRow,
      monthCol: monthCol,
      dateCol: dateCol,
      themeCol: monthCol > 0 ? 0 : -1,
      noteCol: noteCol,
      diluarCol: diluarCol,
      churches: churches
    };
  }

  function parseYear(values, year) {
    var layout = detectLayout(values);
    var result = { year: year, layout: layout, weeks: [], problems: [] };
    if (!layout) {
      result.problems.push('Could not find the BULAN/TANGGAL header row.');
      return result;
    }
    var month = null, theme = '';
    for (var r = layout.headerRow + 1; r < values.length; r++) {
      var row = values[r] || [];
      var monthCell = str(row[layout.monthCol]).trim();
      var dateCell = str(row[layout.dateCol]).trim();
      if (monthCell) {
        var m = parseMonth(monthCell);
        if (m === null) {
          if (dateCell) result.problems.push('Row ' + (r + 1) + ': unknown month "' + monthCell + '"');
          continue;
        }
        if (m !== month) theme = '';
        month = m;
      }
      if (layout.themeCol >= 0 && str(row[layout.themeCol]).trim()) {
        theme = str(row[layout.themeCol]).trim();
      }
      if (!dateCell) continue;
      var wk = parseWeekend(dateCell, year, month);
      if (!wk) {
        result.problems.push('Row ' + (r + 1) + ': could not read date "' + dateCell + '"');
        continue;
      }
      if (!wk.isSaturday) {
        result.problems.push('Row ' + (r + 1) + ': ' + wk.pretty + ' ' + year + ' does not start on a Saturday');
      }
      var cells = {};
      layout.churches.forEach(function (ch) {
        var v = str(row[ch.col]).trim();
        if (v) cells[ch.col + 1] = v;
      });
      result.weeks.push({
        row: r + 1,
        month: month,
        label: dateCell,
        iso: wk.iso,
        pretty: wk.pretty,
        theme: theme,
        note: layout.noteCol >= 0 ? str(row[layout.noteCol]).trim() : '',
        diluar: layout.diluarCol >= 0 ? str(row[layout.diluarCol]).trim() : '',
        cells: cells
      });
    }
    return result;
  }

  // ---------- conflicts ----------

  function fmtService(s) {
    return s.day + ' ' + fmtTime(s.start) + '–' + fmtTime(s.end);
  }

  /** Compare two churches' services for one preacher on the same weekend. */
  function compareChurches(a, b, churches, settings) {
    var ca = churches[churchKey(a)], cb = churches[churchKey(b)];
    var sa = ca ? ca.services : [], sb = cb ? cb.services : [];
    if (!sa.length || !sb.length) {
      var missing = [];
      if (!sa.length) missing.push(a);
      if (!sb.length) missing.push(b);
      return {
        level: 'amber',
        reason: 'Same weekend at ' + a + ' and ' + b + ' — no service times set for ' + missing.join(' & ')
      };
    }
    var buf = settings.TRAVEL_BUFFER_MIN;
    for (var i = 0; i < sa.length; i++) {
      for (var j = 0; j < sb.length; j++) {
        var x = sa[i], y = sb[j];
        if (x.day !== y.day) continue;
        if (x.start < y.end + buf && y.start < x.end + buf) {
          var overlap = x.start < y.end && y.start < x.end;
          return {
            level: 'red',
            reason: a + ' ' + fmtService(x) + (overlap ? ' overlaps ' : ' is too close to ') +
              b + ' ' + fmtService(y) + (overlap ? '' : ' (buffer ' + buf + ' min)')
          };
        }
      }
    }
    return null;
  }

  /** All pairwise checks for one preacher on one weekend, merged into one record. */
  function weekConflict(name, list, churches, settings) {
    if (list.length < 2) return null;
    var level = null, reasons = [], cols = {}, involved = {};
    for (var i = 0; i < list.length; i++) {
      for (var j = i + 1; j < list.length; j++) {
        var res = compareChurches(list[i].church, list[j].church, churches, settings);
        if (!res) continue;
        if (res.level === 'red' || !level) level = res.level === 'red' ? 'red' : (level || 'amber');
        reasons.push({ level: res.level, text: res.reason });
        cols[list[i].col] = cols[list[j].col] = true;
        involved[list[i].church] = involved[list[j].church] = true;
      }
    }
    if (!level) return null;
    reasons.sort(function (a, b) { return a.level === b.level ? 0 : a.level === 'red' ? -1 : 1; });
    return {
      name: name,
      level: level,
      reason: reasons.map(function (r) { return r.text; }).join(' · '),
      cols: Object.keys(cols).map(Number),
      churches: Object.keys(involved)
    };
  }

  function mentionsName(text, name, firstTokenUnique) {
    var up = upperTrim(text);
    if (!up) return false;
    if (hasKeyword(up, name)) return true;
    var bare = name.replace(TITLE_RE, '');
    if (bare !== name && hasKeyword(up, bare)) return true;
    var first = bare.split(' ')[0];
    return first.length >= 4 && firstTokenUnique[first] === true && hasKeyword(up, first);
  }

  /**
   * Build the full model.
   * input: { years: [{year, sheetName, gid, values, writable}], churchRows, aliasRows, settingsRows }
   */
  function buildModel(input) {
    var settings = parseSettings(input.settingsRows);
    var aliases = parseAliases(input.aliasRows);
    var churches = parseChurches(input.churchRows, settings);
    var canon = function (n) { return aliases[n] || n; };
    var ministries = parsePreachers(input.preacherRows, canon);

    var preachers = {};
    var notes = {};
    var conflicts = [];
    var cellFlags = {};
    var rawCounts = {};
    var years = [];

    (input.years || []).forEach(function (y) {
      var parsed = parseYear(y.values, y.year);
      var layout = parsed.layout;
      var yearOut = {
        year: y.year,
        sheetName: y.sheetName,
        gid: y.gid,
        writable: !!y.writable,
        problems: parsed.problems,
        churches: layout ? layout.churches.map(function (c) {
          var meta = churches[churchKey(c.name)];
          return {
            name: c.name,
            col: c.col + 1,
            region: (meta && meta.region) || c.region || '',
            hasServices: !!(meta && meta.services.length)
          };
        }) : [],
        diluarCol: layout && layout.diluarCol >= 0 ? layout.diluarCol + 1 : null,
        weeks: []
      };
      var colToChurch = {};
      yearOut.churches.forEach(function (c) { colToChurch[c.col] = c.name; });
      var noteGrid = y.notes || [];

      parsed.weeks.forEach(function (w) {
        var weekOut = {
          row: w.row, month: w.month, label: w.label, iso: w.iso, pretty: w.pretty,
          theme: w.theme, note: w.note, diluar: w.diluar, cells: {}
        };
        var byName = {};
        var textCount = {};
        Object.keys(w.cells).forEach(function (col) {
          var t = upperTrim(w.cells[col]);
          textCount[t] = (textCount[t] || 0) + 1;
        });
        Object.keys(w.cells).forEach(function (col) {
          var raw = w.cells[col];
          var cls = classifyCell(raw, settings);
          if (!cls) return;
          if (cls.type === 'person' && textCount[upperTrim(raw)] >= settings.JOINT_SERVICE_MIN_CHURCHES) {
            cls.noConflict = true;
            cls.joint = true;
          }
          var names = cls.names.map(canon);
          var noteInfo = parseCellNote((noteGrid[w.row - 1] || [])[col - 1]);
          var status = null, stale = false;
          if (cls.type === 'person') {
            status = noteInfo.status;
            if (noteInfo.structured && noteInfo.forName) {
              var forNames = splitNames(noteInfo.forName).map(canon).join('|');
              if (forNames !== names.join('|') && status !== 'pending') { status = 'pending'; stale = true; }
            }
          }
          var key = y.year + '|' + w.row + '|' + col;
          if (noteInfo.note || noteInfo.updated) notes[key] = { text: noteInfo.note, updated: noteInfo.updated };
          weekOut.cells[col] = {
            raw: raw, type: cls.type, names: names, noConflict: cls.noConflict, joint: !!cls.joint,
            status: status, stale: stale, hasNote: !!noteInfo.note
          };
          names.forEach(function (n) {
            rawCounts[n] = (rawCounts[n] || 0) + 1;
            var p = preachers[n] || (preachers[n] = { name: n, entries: [] });
            p.entries.push({
              year: y.year, row: w.row, col: +col, church: colToChurch[col],
              iso: w.iso, pretty: w.pretty, theme: w.theme, note: w.note,
              raw: raw, noConflict: cls.noConflict, status: status, stale: stale
            });
            // Declined bookings will not happen, so they cannot clash.
            if (!cls.noConflict && status !== 'declined') (byName[n] = byName[n] || []).push({ col: +col, church: colToChurch[col] });
          });
        });

        // Same preacher at 2+ churches this weekend: one record per preacher per weekend.
        Object.keys(byName).forEach(function (n) {
          var c = weekConflict(n, byName[n], churches, settings);
          if (!c) return;
          c.year = y.year; c.row = w.row; c.iso = w.iso; c.pretty = w.pretty;
          conflicts.push(c);
        });
        weekOut._byName = byName;
        yearOut.weeks.push(weekOut);
      });
      years.push(yearOut);
    });

    // "DILUAR AOG" notes that mention a scheduled preacher → amber.
    var firstTokens = {};
    Object.keys(preachers).forEach(function (n) {
      var t = n.replace(TITLE_RE, '').split(' ')[0];
      firstTokens[t] = firstTokens[t] === undefined;
    });
    years.forEach(function (y) {
      y.weeks.forEach(function (w) {
        if (w.diluar) {
          Object.keys(w._byName).forEach(function (n) {
            if (!mentionsName(w.diluar, n, firstTokens)) return;
            w._byName[n].forEach(function (e) {
              conflicts.push({
                year: y.year, row: w.row, iso: w.iso, pretty: w.pretty, name: n,
                level: 'amber',
                reason: 'Outside-AOG note this weekend mentions ' + n + ': "' + w.diluar + '"',
                cols: [e.col], churches: [e.church]
              });
            });
          });
        }
        delete w._byName;
      });
    });

    conflicts.forEach(function (c) {
      c.cols.forEach(function (col) {
        var key = c.year + '|' + c.row + '|' + col;
        if (cellFlags[key] !== 'red') cellFlags[key] = c.level;
      });
    });
    conflicts.sort(function (a, b) {
      return a.iso < b.iso ? -1 : a.iso > b.iso ? 1 : (a.level === 'red' ? -1 : 1);
    });

    var preacherList = Object.keys(preachers).map(function (n) {
      var p = preachers[n];
      p.entries.sort(function (a, b) { return a.iso < b.iso ? -1 : a.iso > b.iso ? 1 : 0; });
      p.count = p.entries.length;
      p.ministry = ministries[p.name] || '';
      return p;
    }).sort(function (a, b) { return a.name < b.name ? -1 : 1; });

    var churchList = Object.keys(churches).map(function (k) {
      var c = churches[k];
      return {
        name: c.name, region: c.region,
        services: c.services.map(function (s) {
          return { day: s.day, start: fmtTime(s.start), end: fmtTime(s.end) };
        })
      };
    });

    return {
      settings: settings,
      years: years,
      preachers: preacherList,
      conflicts: conflicts,
      cellFlags: cellFlags,
      churches: churchList,
      aliasCount: Object.keys(aliases).length,
      nameCounts: rawCounts,
      notes: notes   // private: Code.gs strips this (and hasNote) before sending to viewers
    };
  }

  return {
    DEFAULT_SETTINGS: DEFAULT_SETTINGS,
    parseMonth: parseMonth,
    parseWeekend: parseWeekend,
    parseTime: parseTime,
    fmtTime: fmtTime,
    normalizeDay: normalizeDay,
    normalizeName: normalizeName,
    splitNames: splitNames,
    classifyCell: classifyCell,
    suggestAliases: suggestAliases,
    parseSettings: parseSettings,
    parseAliases: parseAliases,
    parseChurches: parseChurches,
    parseCellNote: parseCellNote,
    formatCellNote: formatCellNote,
    parsePreachers: parsePreachers,
    splitInlineNote: splitInlineNote,
    detectLayout: detectLayout,
    parseYear: parseYear,
    compareChurches: compareChurches,
    weekConflict: weekConflict,
    buildModel: buildModel,
    churchKey: churchKey
  };
})();

if (typeof module !== 'undefined') module.exports = Parser;
