'use strict';

/* =========================================================
   Voice marks
   Marks entered by voice, kept on the device, exported to
   .xlsx and .csv. No server, no API key.
   ========================================================= */

/* ---------------- text ---------------- */
const STR = {
  appName: 'Voice marks',
  classes: 'Classes',
  newClass: 'New class',
  className: 'Class name',
  addClass: 'Add class',
  noClasses: 'No class yet. Add one below.',
  studentsCount: 'students',
  studentCount: 'student',
  back: 'Back',
  namesTitle: 'Student list',
  namesHint: 'Paste the list, one name per line. Or add them one by one.',
  addNames: 'Add names',
  addOne: 'Add',
  oneName: 'One name',
  currentList: 'Current list',
  noStudents: 'No names yet.',
  voiceTitle: 'Voice entry',
  tapToSpeak: 'Tap the microphone and say the names and marks',
  listening: 'Listening…',
  stop: 'Stop',
  speechLang: 'Speech language',
  manualTitle: 'Manual entry',
  manualHint: 'Type what you would have said, e.g. Ahmed 8, Salma 5, absent, Youssef 4',
  parse: 'Parse text',
  confirmTitle: 'Check before saving',
  confirm: 'Save',
  cancel: 'Cancel',
  close: 'Close',
  nameCol: 'Name',
  markCol: 'Mark',
  absentCol: 'Absent',
  unknown: '— unknown —',
  undo: 'Undo',
  exportBtn: 'Export',
  exportTitle: 'Export',
  excelBtn: 'Excel (.xlsx)',
  csvBtn: 'CSV',
  thisClass: 'This class',
  allClasses: 'All classes',
  average: 'Average',
  passed: 'Passed',
  weakest: 'Weakest',
  scale: 'Scale',
  outOf: 'of',
  sessionDate: 'Session date',
  speechUnsupported: 'Speech recognition is not available in this browser. Manual entry and the table still work; try Chrome on Android.',
  speechDenied: 'The browser refused the microphone. Allow it in the site settings, or use manual entry.',
  speechNetwork: "Chrome's speech recognition needs a connection. Manual entry and the table work offline.",
  speechLangErr: 'That speech language is not supported on this device. Try another one above.',
  speechGeneric: 'Speech recognition stopped. Try again or use manual entry.',
  applied: 'rows saved',
  nothingToApply: 'No valid row to save.',
  rowsIncomplete: 'Complete the flagged rows or delete them first.',
  undoDone: 'Last entry undone.',
  undoEmpty: 'Nothing to undo.',
  deleteClass: 'Delete class',
  deleteClassConfirm: 'Delete this class and all its marks?',
  clearMarks: 'Clear marks',
  clearMarksConfirm: 'Clear every mark in this class?',
  statsNoMarks: 'No marks yet',
  markTooBig: 'Mark above',
  switchTo20: 'Switch the scale to 20',
  useScale20: 'A mark is above 10. If you meant the scale of 20:',
  savedNote: 'Class lists and marks are stored on this device.',
  micPrivacy: 'Lists and marks stay on this phone. Your browser sends audio to its speech service to turn it into text. Test with made-up names and marks.',
  exportEmpty: 'Add students before exporting.',
  copyBtn: 'Copy',
  shareBtn: 'Share',
  rowsCount: 'rows',
  copyBlocked: 'Your browser blocked the automatic copy. The text is below: long-press it, Select all, Copy.',
  shareNoApi: 'This browser has no share menu.',
  downloadInstead: 'Download a file instead',
  downloadHint: 'Only if you want the file itself. Many phones block downloads; Copy and Share always work.',
  build: 'v3',
  rowDelete: 'Delete row',
  spokenWas: 'Heard',
  absentShort: 'A',
  classLabel: 'Class',
  dateLabel: 'Date',
  total: 'Total',
  hintSay: 'Say: the name, then the mark.',
  onlineOffline: 'Works offline after the first load.',
  speechReady: 'Speech recognition is available.',
  speechOff: 'Speech recognition unavailable'
};

/* ---------------- storage ---------------- */
const LS_KEY = 'voice-marks-v1';
const ABSENT = 'A';
const MAX_HISTORY = 25;

let state = loadState();
let ui = { view: 'classes', classId: null, sheet: null, sheetData: null };
const history = [];

function t(key) {
  return STR[key] == null ? key : STR[key];
}

function uid() {
  return 'x' + Math.random().toString(36).slice(2, 9) + Date.now().toString(36).slice(-4);
}

function todayStr() {
  const d = new Date();
  const p = function (n) { return String(n).padStart(2, '0'); };
  return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
}

function loadState() {
  let s = null;
  try { s = JSON.parse(localStorage.getItem(LS_KEY) || 'null'); } catch (e) { s = null; }
  if (!s || typeof s !== 'object') s = { version: 1, speechLang: 'ar-MA', classes: [] };
  s.version = 1;
  delete s.lang;
  s.speechLang = s.speechLang || 'ar-MA';
  s.classes = Array.isArray(s.classes) ? s.classes : [];
  s.classes.forEach(function (c) {
    c.id = c.id || uid();
    c.name = String(c.name == null ? '' : c.name).trim() || '—';
    c.max = c.max === 20 ? 20 : 10;
    c.sessionDate = c.sessionDate || todayStr();
    c.students = Array.isArray(c.students) ? c.students : [];
    c.students.forEach(function (st) {
      st.id = st.id || uid();
      st.name = String(st.name == null ? '' : st.name).trim();
      if (!('mark' in st)) st.mark = null;
      if (st.mark === 'absent') st.mark = ABSENT;
      if (st.mark !== ABSENT && st.mark !== null && !(typeof st.mark === 'number' && isFinite(st.mark))) st.mark = null;
    });
  });
  return s;
}

function save() {
  try {
    localStorage.setItem(LS_KEY, JSON.stringify(state));
  } catch (e) {
    toast('Could not save changes on this device.');
  }
}

function activeClass() {
  return state.classes.filter(function (c) { return c.id === ui.classId; })[0] || null;
}

function esc(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

/* =========================================================
   Normalisation, numbers, parsing, name matching
   ========================================================= */
const AR_MARKS = /[\u0610-\u061A\u064B-\u065F\u0670\u06D6-\u06ED\u0640]/g;

function normBase(input) {
  let s = String(input == null ? '' : input);
  s = s.replace(/[\u0660-\u0669]/g, function (d) { return String(d.charCodeAt(0) - 0x0660); });
  s = s.replace(/[\u06F0-\u06F9]/g, function (d) { return String(d.charCodeAt(0) - 0x06F0); });
  s = s.replace(AR_MARKS, '');
  s = s.replace(/[\u0623\u0625\u0622\u0671]/g, '\u0627');
  s = s.replace(/\u0649/g, '\u064A').replace(/\u0626/g, '\u064A').replace(/\u0624/g, '\u0648');
  s = s.replace(/\u0629/g, '\u0647');
  s = s.toLowerCase();
  if (s.normalize) {
    s = s.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  }
  s = s.replace(/[\u2019\u2018\u0060\u00B4\u02BC]/g, '');
  s = s.replace(/[.,;:!?\u061F\u060C\u061B\u00AB\u00BB"()\[\]{}\-_\u2013\u2014/\\+*]/g, ' ');
  s = s.replace(/\s+/g, ' ').trim();
  return s;
}

const NUM_WORDS = Object.create(null);
const NUM_PAIRS = Object.create(null);

function addNums(words, value) {
  words.forEach(function (w) {
    const k = normBase(w);
    if (!k) return;
    if (k.indexOf(' ') >= 0) NUM_PAIRS[k] = value;
    else NUM_WORDS[k] = value;
  });
}

addNums(['zero', 'oh', 'nought', 'null'], 0);
addNums(['one', 'un', 'une', 'واحد', 'واحدة', 'واحذ'], 1);
addNums(['two', 'deux', 'اثنان', 'اثنين', 'جوج', 'زوج', 'تنين'], 2);
addNums(['three', 'trois', 'ثلاثة', 'ثلاث', 'تلاتة', 'تلات', 'تلاتا'], 3);
addNums(['four', 'quatre', 'اربعة', 'ربعة', 'اربع'], 4);
addNums(['five', 'cinq', 'خمسة', 'خمس', 'خميسة'], 5);
addNums(['six', 'ستة', 'ست'], 6);
addNums(['seven', 'sept', 'سبعة', 'سبع'], 7);
addNums(['eight', 'huit', 'ثمانية', 'تمانية', 'تمانة', 'ثمنية', 'تمنيا'], 8);
addNums(['nine', 'neuf', 'تسعة', 'تسع'], 9);
addNums(['ten', 'dix', 'عشرة', 'عشر'], 10);
addNums(['eleven', 'onze', 'احدعشر', 'احد عشر', 'احدى عشر', 'احدا عشر'], 11);
addNums(['twelve', 'douze', 'اثناعشر', 'اثنا عشر', 'اثني عشر'], 12);
addNums(['thirteen', 'treize', 'ثلاثة عشر', 'تلاتة عشر'], 13);
addNums(['fourteen', 'quatorze', 'اربعة عشر'], 14);
addNums(['fifteen', 'quinze', 'خمسة عشر'], 15);
addNums(['sixteen', 'seize', 'ستة عشر'], 16);
addNums(['seventeen', 'dix sept', 'dixsept', 'سبعة عشر'], 17);
addNums(['eighteen', 'dix huit', 'dixhuit', 'ثمانية عشر'], 18);
addNums(['nineteen', 'dix neuf', 'dixneuf', 'تسعة عشر'], 19);
addNums(['twenty', 'vingt', 'عشرين', 'عشرون'], 20);
addNums(['half', 'demi', 'نصف'], 0.5);

const ABSENT_WORDS = Object.create(null);
['absent', 'absente', 'absents', 'absence', 'غياب', 'غائب', 'غائبة', 'غايب', 'غايبة',
 'غائبين', 'غاب', 'ما جاءش', 'ماجاش', 'ما حضرش', 'ماحضرش', 'غير حاضر', 'ناقص'
].forEach(function (w) { ABSENT_WORDS[normBase(w)] = true; });

function isAbsentWord(tok) { return !!ABSENT_WORDS[normBase(tok)]; }

function numericToken(tok) {
  let m = /^(\d+(?:[.,]\d+)?)\s*\/\s*\d+$/.exec(tok);
  if (m) return parseFloat(m[1].replace(',', '.'));
  m = /^(\d+(?:[.,]\d+)?)$/.exec(tok);
  if (m) return parseFloat(m[1].replace(',', '.'));
  return null;
}

function matchNumber(tokens, i) {
  const one = tokens[i] ? tokens[i].n : '';
  const two = i + 1 < tokens.length ? (one + ' ' + tokens[i + 1].n) : null;
  if (two && NUM_PAIRS[two] != null) return { value: NUM_PAIRS[two], len: 2 };
  if (NUM_WORDS[one] != null) return { value: NUM_WORDS[one], len: 1 };
  const n = numericToken(one);
  if (n != null && isFinite(n)) return { value: n, len: 1 };
  return null;
}

/* Turns a spoken/typed run into {spoken, value, absent} items.
   A mark or "absent" belongs to the name spoken just before it. A mark with
   no name stays on its own row, so the confirm sheet asks which student it
   was instead of guessing. */
function tokenize(text) {
  const out = [];
  String(text || '').split(/\s+/).filter(Boolean).forEach(function (word) {
    const parts = normBase(word).split(' ').filter(Boolean);
    if (!parts.length) return;
    const cleaned = word.replace(/^[.,;:!?\u061F\u060C\u061B"'\u00AB\u00BB()\[\]]+/, '')
      .replace(/[.,;:!?\u061F\u060C\u061B"'\u00AB\u00BB()\[\]]+$/, '');
    parts.forEach(function (part) {
      out.push({ n: part, raw: cleaned || part });
    });
  });
  return out;
}

function parseTranscript(text) {
  const toks = tokenize(text);
  const out = [];
  let name = [];

  function push(value, absent) {
    out.push({ spoken: name.join(' '), value: absent ? null : value, absent: !!absent });
    name = [];
  }

  for (let i = 0; i < toks.length; i++) {
    const num = matchNumber(toks, i);
    if (num) {
      push(num.value, false);
      i += num.len - 1;
      continue;
    }
    if (isAbsentWord(toks[i].n)) {
      push(null, true);
      continue;
    }
    name.push(toks[i].raw);
  }
  if (name.length) push(null, false);
  return out;
}

function lev(a, b) {
  if (a === b) return 0;
  const m = a.length, n = b.length;
  if (!m) return n;
  if (!n) return m;
  let prev = new Array(n + 1);
  let cur = new Array(n + 1);
  for (let j = 0; j <= n; j++) prev[j] = j;
  for (let i = 1; i <= m; i++) {
    cur[0] = i;
    for (let j = 1; j <= n; j++) {
      const cost = a.charCodeAt(i - 1) === b.charCodeAt(j - 1) ? 0 : 1;
      cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost);
    }
    const tmp = prev; prev = cur; cur = tmp;
  }
  return prev[n];
}

function scoreName(spoken, name) {
  const s = normBase(spoken);
  const n = normBase(name);
  if (!s || !n) return 0;
  if (n === s) return 100;
  if (n.indexOf(s) === 0 && s.length >= 3) return 86 - Math.min(10, n.length - s.length);
  if (s.indexOf(n) === 0 && n.length >= 3) return 84;
  if (n.indexOf(s) > 0 && s.length >= 4) return 70;
  const lim = s.length <= 4 ? 1 : (s.length <= 8 ? 2 : 3);
  const d = lev(s, n);
  if (d <= lim) return 76 - d * 6;
  const parts = n.split(' ');
  for (let i = 0; i < parts.length; i++) {
    const p = parts[i];
    if (p.length < 3) continue;
    if (p === s) return 74;
    if (lev(p, s) <= (s.length <= 4 ? 1 : 2)) return 64;
  }
  return 0;
}

/* Best match plus alternatives for the confirm sheet. */
function matchStudent(spoken, students) {
  const scored = [];
  for (let i = 0; i < students.length; i++) {
    const st = students[i];
    const sc = scoreName(spoken, st.name);
    if (sc > 0) scored.push({ id: st.id, name: st.name, score: sc });
  }
  scored.sort(function (a, b) { return b.score - a.score; });
  const best = scored[0] || null;
  const tied = scored.length > 1 && best && scored[1].score === best.score;
  return {
    id: best && best.score >= 60 && !tied ? best.id : null,
    best: best,
    tied: !!tied,
    cands: scored.slice(0, 8)
  };
}

/* =========================================================
   Export: real .xlsx (zip of XML, no library) + CSV with BOM
   ========================================================= */
const CRC_TABLE = (function () {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(bytes) {
  let c = 0xFFFFFFFF;
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}

function zipStore(files) {
  const enc = new TextEncoder();
  const now = new Date();
  const dosTime = (now.getHours() << 11) | (now.getMinutes() << 5) | Math.floor(now.getSeconds() / 2);
  const dosDate = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
  const parts = [];
  const central = [];
  let offset = 0;

  files.forEach(function (f) {
    const nameBytes = enc.encode(f.name);
    const data = typeof f.data === 'string' ? enc.encode(f.data) : f.data;
    const crc = crc32(data);

    const local = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(local.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true);
    lv.setUint16(8, 0, true);
    lv.setUint16(10, dosTime, true);
    lv.setUint16(12, dosDate, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, data.length, true);
    lv.setUint32(22, data.length, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    local.set(nameBytes, 30);
    parts.push(local, data);

    const cd = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(cd.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, dosTime, true);
    cv.setUint16(14, dosDate, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, data.length, true);
    cv.setUint32(24, data.length, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint32(42, offset, true);
    cd.set(nameBytes, 46);
    central.push(cd);

    offset += local.length + data.length;
  });

  const centralSize = central.reduce(function (a, b) { return a + b.length; }, 0);
  const end = new Uint8Array(22);
  const ev = new DataView(end.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(8, files.length, true);
  ev.setUint16(10, files.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);

  const all = parts.concat(central).concat([end]);
  return new Blob(all, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

function xmlEsc(s) {
  return String(s == null ? '' : s)
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/\r/g, '');
}

function colName(n) {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

const STYLES_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
'<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
'<fonts count="2"><font><sz val="12"/><name val="Calibri"/><family val="2"/></font>' +
'<font><b/><sz val="12"/><name val="Calibri"/><family val="2"/></font></fonts>' +
'<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
'<fill><patternFill patternType="solid"><fgColor rgb="FFE6F1EC"/><bgColor indexed="64"/></patternFill></fill></fills>' +
'<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
'<cellXfs count="3">' +
'<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
'<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
'<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

function sheetXml(grid) {
  const rowsXml = grid.map(function (cells, r) {
    const cs = cells.map(function (cell, c) {
      if (!cell || cell.v === null || cell.v === undefined || cell.v === '') return '';
      const ref = colName(c + 1) + (r + 1);
      const st = cell.s ? ' s="' + cell.s + '"' : '';
      if (cell.t === 'n') return '<c r="' + ref + '"' + st + '><v>' + cell.v + '</v></c>';
      return '<c r="' + ref + '"' + st + ' t="inlineStr"><is><t xml:space="preserve">' + xmlEsc(cell.v) + '</t></is></c>';
    }).join('');
    return '<row r="' + (r + 1) + '">' + cs + '</row>';
  }).join('');

  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<sheetViews><sheetView workbookViewId="0">' +
    '<pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"/>' +
    '<selection pane="bottomLeft" activeCell="A6" sqref="A6"/></sheetView></sheetViews>' +
    '<sheetFormatPr defaultRowHeight="18"/>' +
    '<cols><col min="1" max="1" width="5" customWidth="1"/><col min="2" max="2" width="32" customWidth="1"/>' +
    '<col min="3" max="3" width="10" customWidth="1"/><col min="4" max="4" width="10" customWidth="1"/></cols>' +
    '<sheetData>' + rowsXml + '</sheetData></worksheet>';
}

function classGrid(cls) {
  const st = stats(cls);
  const rows = [];
  rows.push([{ v: cls.name, s: 1 }]);
  rows.push([{ v: t('dateLabel') }, { v: cls.sessionDate }]);
  rows.push([{ v: t('scale') }, { v: t('outOf') + ' ' + cls.max }]);
  rows.push([{ v: t('average') }, { v: st.avg == null ? '' : String(st.avg) }, { v: t('passed') }, { v: st.pass + '/' + st.total }]);
  rows.push([
    { v: '#', s: 2 }, { v: t('nameCol'), s: 2 }, { v: t('markCol'), s: 2 }, { v: t('absentCol'), s: 2 }
  ]);
  cls.students.forEach(function (s, i) {
    const absent = s.mark === ABSENT;
    rows.push([
      { v: i + 1, t: 'n' },
      { v: s.name },
      { v: absent || s.mark == null ? '' : s.mark, t: absent || s.mark == null ? undefined : 'n' },
      { v: absent ? t('absentCol') : '' }
    ]);
  });
  return rows;
}

function safeSheetName(name, index, used) {
  function trimName(s, length) {
    // Excel allows 31 UTF-16 code units and forbids apostrophes at the edges.
    return s.slice(0, length).replace(/[\uD800-\uDBFF]$/, '').trim().replace(/^'+|'+$/g, '').trim();
  }
  let base = trimName(String(name || '').replace(/[\\/?*\[\]:\x00-\x1F]/g, ' '), 31);
  if (!base || base.toLowerCase() === 'history') base = 'Sheet' + (index + 1);
  let name2 = base;
  let k = 2;
  while (used[name2.toLowerCase()]) {
    const suffix = ' ' + k++;
    name2 = trimName(base, 31 - suffix.length) + suffix;
  }
  used[name2.toLowerCase()] = true;
  return name2;
}

function buildXlsx(classes) {
  const used = Object.create(null);
  const sheets = classes.map(function (cls, i) {
    return { name: safeSheetName(cls.name, i, used), xml: sheetXml(classGrid(cls)) };
  });

  const overrides = sheets.map(function (s, i) {
    return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
  }).join('');

  const contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    overrides + '</Types>';

  const rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>';

  const workbookSheets = sheets.map(function (s, i) {
    return '<sheet name="' + xmlEsc(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>';
  }).join('');

  const workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets>' + workbookSheets + '</sheets></workbook>';

  const wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    sheets.map(function (s, i) {
      return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>';
    }).join('') +
    '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>';

  const files = [
    { name: '[Content_Types].xml', data: contentTypes },
    { name: '_rels/.rels', data: rels },
    { name: 'xl/workbook.xml', data: workbook },
    { name: 'xl/_rels/workbook.xml.rels', data: wbRels },
    { name: 'xl/styles.xml', data: STYLES_XML }
  ];
  sheets.forEach(function (s, i) {
    files.push({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: s.xml });
  });
  return zipStore(files);
}

function csvText(classes) {
  const q = function (v) {
    const s = String(v == null ? '' : v);
    return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  };
  const text = function (s) { return /^[\t\r\n ]*[=+@-]/.test(s) ? "'" + s : s; };
  const lines = [];
  lines.push([t('classLabel'), t('dateLabel'), '#', t('nameCol'), t('markCol'), t('absentCol')].map(q).join(','));
  classes.forEach(function (cls) {
    cls.students.forEach(function (s, i) {
      const absent = s.mark === ABSENT;
      lines.push([
        q(text(cls.name)), q(cls.sessionDate), q(i + 1), q(text(s.name)),
        q(absent || s.mark == null ? '' : s.mark),
        q(absent ? t('absentCol') : '')
      ].join(','));
    });
  });
  return '\uFEFF' + lines.join('\r\n') + '\r\n';
}

function safeFile(s) {
  return String(s || '')
    .replace(/[\\\/:*?"<>|\r\n\t]+/g, '-')
    .replace(/\s+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 60) || 'marks';
}

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
let exportFiles = {};
let exportProblems = [];
let savePickerFailed = false;

function resetExports() {
  const previous = Object.values(exportFiles);
  exportFiles = {};
  exportProblems = [];
  // Keep Blob URLs alive after dismissal so Chrome can finish reading the file.
  if (previous.length) setTimeout(function () {
    previous.forEach(function (item) {
      if (item.url.indexOf('blob:') === 0) URL.revokeObjectURL(item.url);
    });
  }, 60000);
}

function prepareExports(cls) {
  resetExports();
  if (!cls) return;
  [['one', [cls], cls.name], ['all', state.classes, 'all-classes']].forEach(function (batch) {
    if (!batch[1].some(function (c) { return c.students.length; })) return;
    ['xlsx', 'csv'].forEach(function (format) {
      const type = format === 'xlsx' ? XLSX_TYPE : 'text/csv';
      const name = 'marks-' + safeFile(batch[2]) + '-' + todayStr() + '.' + format;
      const key = batch[0] + '-' + format;
      try {
        const contents = format === 'csv' ? csvText(batch[1]) : null;
        const blob = format === 'xlsx' ? buildXlsx(batch[1]) : new Blob([contents], { type: type + ';charset=utf-8' });
        let url = '';
        if ('download' in document.createElement('a')) {
          try { url = URL.createObjectURL(blob); }
          catch (e) { if (contents !== null) url = 'data:text/csv;charset=utf-8,' + encodeURIComponent(contents); }
        }
        let file = null;
        if (typeof File === 'function' && navigator.share && navigator.canShare) {
          try {
            const candidate = new File([blob], name, { type: type });
            if (navigator.canShare({ files: [candidate] })) file = candidate;
          } catch (e) { /* Sharing is optional; the download link can still work. */ }
        }
        exportFiles[key] = { url: url, name: name, file: file, blob: blob, format: format };
      } catch (e) {
        exportProblems.push(format === 'xlsx' ? 'Excel' : 'CSV');
      }
    });
  });
}

function androidStandalone() {
  return /Android/i.test(navigator.userAgent) && matchMedia('(display-mode: standalone)').matches;
}

function setExportStatus(msg, kind, retry, status) {
  status = status || document.getElementById('export-status');
  if (!status || !status.isConnected) return;
  status.className = 'export-status notice ' + (kind || '');
  status.innerHTML = '<div>' + esc(msg) + '</div>' +
    (retry ? '<button class="btn-quiet" data-export-retry>Retry</button>' : '');
  status.scrollIntoView({ block: 'nearest' });
}

async function chooseSave(item, status) {
  try {
    const handle = await window.showSaveFilePicker({
      suggestedName: item.name,
      types: [{ description: 'Excel workbook', accept: { [XLSX_TYPE]: ['.xlsx'] } }]
    });
    const writer = await handle.createWritable();
    try {
      await writer.write(item.blob);
      await writer.close();
    } catch (e) {
      try { await writer.abort(); } catch (_) { /* Write may already be closed. */ }
      throw e;
    }
    setExportStatus('Saved ' + handle.name + '.', 'ok', false, status);
  } catch (e) {
    if (e.name === 'AbortError') {
      setExportStatus('Save canceled. Tap Download Excel to try again.', '', false, status);
    } else {
      savePickerFailed = true;
      setExportStatus('Could not save Excel. Tap Download Excel again to use your browser download, or try CSV.', 'err', true, status);
    }
  }
}

async function shareExport(item) {
  const status = document.getElementById('export-status');
  try {
    await navigator.share({ files: [item.file] });
    setExportStatus('Sent to the share menu: ' + item.name + '.', 'ok', false, status);
  } catch (e) {
    setExportStatus(e.name === 'AbortError' ? 'Share canceled or no app was available. Try sharing again or download the file.' :
      'Could not share the file. Try again or download it instead.', e.name === 'AbortError' ? '' : 'err', false, status);
  }
}

/* ---------------- stats ---------------- */
function stats(cls) {
  const nums = cls.students.filter(function (s) { return typeof s.mark === 'number' && isFinite(s.mark); });
  const sum = nums.reduce(function (a, s) { return a + s.mark; }, 0);
  const avg = nums.length ? Math.round((sum / nums.length) * 10) / 10 : null;
  const pass = nums.filter(function (s) { return s.mark >= cls.max / 2; }).length;
  const weakest = nums.slice().sort(function (a, b) { return a.mark - b.mark; }).slice(0, 3);
  return {
    avg: avg,
    pass: pass,
    total: cls.students.length,
    marked: nums.length,
    absent: cls.students.filter(function (s) { return s.mark === ABSENT; }).length,
    weakest: weakest
  };
}

/* =========================================================
   Rendering
   ========================================================= */
let speechNotice = '';
let listening = false;
let rec = null;
let finalText = '';

function micSvg() {
  return '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="9" y="3" width="6" height="11" rx="3"/>' +
    '<path d="M5.5 11a6.5 6.5 0 0 0 13 0"/><path d="M12 17.5V21"/><path d="M8.5 21h7"/></svg>';
}

function renderTopbar() {
  const bar = document.getElementById('topbar');
  bar.innerHTML = '<span class="brand">' + esc(t('appName')) + '</span>' +
    '<span class="build" title="Build">' + esc(t('build')) + '</span>';
}

function render() {
  renderTopbar();
  if (ui.view === 'class' && activeClass()) renderClass();
  else renderClasses();
  renderSheet();
}

function renderClasses() {
  const el = document.getElementById('app');
  const items = state.classes.map(function (c) {
    return '<button class="class-item" data-open="' + c.id + '">' +
      '<span class="grow"><span class="name">' + esc(c.name) + '</span><br>' +
      '<span class="meta">' + c.students.length + ' ' + esc(t(c.students.length === 1 ? 'studentCount' : 'studentsCount')) + ' · <bdi dir="ltr">' + esc(c.sessionDate) + '</bdi></span></span>' +
      '<span class="go">›</span></button>';
  }).join('');
  el.innerHTML =
    '<h1 style="margin:4px 0 12px">' + esc(t('classes')) + '</h1>' +
    (state.classes.length ? items : '<p class="muted">' + esc(t('noClasses')) + '</p>') +
    '<div class="card" style="margin-top:14px">' +
    '<label class="field"><span>' + esc(t('newClass')) + '</span>' +
    '<input id="new-class-name" type="text" autocomplete="off" placeholder="' + esc(t('className')) + '"></label>' +
    '<button class="btn-primary" data-add-class style="width:100%">' + esc(t('addClass')) + '</button>' +
    '</div>' +
    '<p class="muted small center">' + esc(t('savedNote')) + '<br>' + esc(t('onlineOffline')) + '</p>';
}

function statsHtml(cls) {
  const st = stats(cls);
  if (!st.marked && !st.absent) return '<p class="muted small" style="margin:0">' + esc(t('statsNoMarks')) + '</p>';
  const weak = st.weakest.length
    ? '<ul class="weak-list">' + st.weakest.map(function (w, i) {
        return '<li>' + (i + 1) + '. <bdi>' + esc(w.name) + '</bdi>: <bdi dir="ltr">' + w.mark + '</bdi>' + '</li>';
      }).join('') + '</ul>'
    : '<p class="muted small" style="margin:0">—</p>';
  return '<div class="stats">' +
    '<div class="stat"><div class="k">' + esc(t('average')) + '</div><div class="v">' + (st.avg == null ? '—' : st.avg) + '</div></div>' +
    '<div class="stat"><div class="k">' + esc(t('passed')) + '</div><div class="v">' + st.pass + '/' + st.total + '</div></div>' +
    '<div class="stat"><div class="k">' + esc(t('absentCol')) + '</div><div class="v">' + st.absent + '</div></div>' +
    '</div><div class="weakest"><strong>' + esc(t('weakest')) + ':</strong>' + weak + '</div>';
}

function tableHtml(cls) {
  if (!cls.students.length) {
    return '<p class="muted">' + esc(t('noStudents')) + '</p>';
  }
  const rows = cls.students.map(function (s, i) {
    const absent = s.mark === ABSENT;
    return '<tr class="' + (absent ? 'is-absent' : '') + '">' +
      '<td class="idx">' + (i + 1) + '</td>' +
      '<td class="name">' + esc(s.name) + '</td>' +
      '<td class="mark"><input type="number" inputmode="decimal" step="0.5" min="0" max="' + cls.max + '"' +
      ' value="' + (absent || s.mark == null ? '' : s.mark) + '" data-mark="' + s.id + '"' +
      ' aria-label="' + esc(t('markCol') + ' ' + s.name) + '"' + (absent ? ' disabled' : '') + '></td>' +
      '<td class="abs"><button class="toggle-abs" data-abs="' + s.id + '" aria-pressed="' + absent + '">' +
      esc(t('absentShort')) + '</button></td></tr>';
  }).join('');
  return '<table class="marks"><thead><tr><th>#</th><th>' + esc(t('nameCol')) + '</th>' +
    '<th>' + esc(t('markCol')) + ' / ' + cls.max + '</th><th>' + esc(t('absentCol')) + '</th></tr></thead>' +
    '<tbody>' + rows + '</tbody></table>';
}

function renderClass() {
  const cls = activeClass();
  const el = document.getElementById('app');
  const hasSR = !!speechCtor();
  const langs = [['ar-MA', 'Moroccan Arabic'], ['ar-SA', 'Arabic'], ['fr-FR', 'French'], ['en-US', 'English']].map(function (l) {
    return '<button class="chip plain" data-speech-lang="' + l[0] + '" aria-pressed="' + (state.speechLang === l[0]) + '">' + l[1] + '</button>';
  }).join('');

  el.innerHTML =
    '<div class="row spread" style="margin-bottom:8px">' +
      '<button class="btn-quiet" data-back>‹ ' + esc(t('back')) + '</button>' +
      '<button class="btn-quiet" data-names>' + esc(t('namesTitle')) + '</button>' +
    '</div>' +

    '<div class="card">' +
      '<div class="row spread">' +
        '<h2>' + esc(cls.name) + '</h2>' +
        '<div class="row" style="gap:6px">' +
          '<button class="chip plain" data-max="10" aria-pressed="' + (cls.max === 10) + '">10</button>' +
          '<button class="chip plain" data-max="20" aria-pressed="' + (cls.max === 20) + '">20</button>' +
        '</div>' +
      '</div>' +
      '<div class="row spread" style="margin-top:10px">' +
        '<span class="muted small">' + esc(t('sessionDate')) + '</span>' +
        '<input type="date" id="session-date" value="' + esc(cls.sessionDate) + '" style="max-width:180px">' +
      '</div>' +
      '<div id="stats" style="margin-top:12px">' + statsHtml(cls) + '</div>' +
    '</div>' +

    '<div class="card" id="voice-card">' +
      '<h3 style="margin-bottom:8px">' + esc(t('voiceTitle')) + '</h3>' +
      '<div id="speech-notice"></div>' +
      '<div class="mic-wrap">' +
        '<button class="mic' + (listening ? ' rec' : '') + '" data-mic aria-label="' + esc(hasSR ? t('tapToSpeak') : t('speechOff')) + '"' +
          (hasSR ? '' : ' disabled aria-disabled="true"') + '>' + micSvg() + '</button>' +
        '<div class="mic-label" id="mic-label">' + esc(!hasSR ? t('speechOff') : (listening ? t('listening') : t('tapToSpeak'))) + '</div>' +
        '<p class="muted small center" style="margin:0">' + esc(t('micPrivacy')) + '</p>' +
        '<div class="live-text" id="live">' + esc(finalText) + '</div>' +
        '<p class="muted small center" style="margin:0">' + esc(t('hintSay')) + '</p>' +
      '</div>' +
      '<div class="row wrap" style="margin-top:12px;gap:6px">' +
        '<span class="muted small">' + esc(t('speechLang')) + '</span>' + langs +
      '</div>' +
      '<details style="margin-top:12px"><summary class="muted">' + esc(t('manualTitle')) + '</summary>' +
        '<p class="muted small" style="margin:10px 0 8px">' + esc(t('manualHint')) + '</p>' +
        '<textarea id="manual" placeholder="' + esc(t('manualHint')) + '"></textarea>' +
        '<button class="btn-primary" data-parse style="width:100%;margin-top:8px">' + esc(t('parse')) + '</button>' +
      '</details>' +
    '</div>' +

    '<div class="card">' + tableHtml(cls) + '</div>' +

    '<div class="card">' +
      '<div class="row wrap" style="gap:8px">' +
        '<button class="btn-danger" data-clear-marks>' + esc(t('clearMarks')) + '</button>' +
        '<button class="btn-danger" data-del-class>' + esc(t('deleteClass')) + '</button>' +
      '</div>' +
    '</div>' +

    '<div class="actionbar">' +
      '<button data-undo>' + esc(t('undo')) + '</button>' +
      '<button class="btn-primary" data-export>' + esc(t('exportBtn')) + '</button>' +
    '</div>';

  if (speechNotice) setSpeechNotice(speechNotice);
  else if (!speechCtor()) setSpeechNotice(t('speechUnsupported'), 'err');
}

function setSpeechNotice(msg, kind) {
  speechNotice = msg || '';
  const el = document.getElementById('speech-notice');
  if (el) el.innerHTML = msg ? '<div class="notice ' + (kind || '') + '">' + esc(msg) + '</div>' : '';
}

function updateStatsOnly() {
  const cls = activeClass();
  const el = document.getElementById('stats');
  if (cls && el) el.innerHTML = statsHtml(cls);
}

/* =========================================================
   Sheets
   ========================================================= */
function openSheet(kind, data) {
  ui.sheet = kind;
  if (data !== undefined) ui.sheetData = data;
  renderSheet();
}

function closeSheet() {
  if (ui.sheet === 'export') resetExports();
  ui.sheet = null;
  ui.sheetData = null;
  const sh = document.getElementById('sheet');
  sh.classList.add('hidden');
  sh.innerHTML = '';
}

function renderSheet() {
  const sh = document.getElementById('sheet');
  if (!ui.sheet) { sh.classList.add('hidden'); sh.innerHTML = ''; return; }
  sh.classList.remove('hidden');
  if (ui.sheet === 'confirm') sh.innerHTML = confirmHtml();
  else if (ui.sheet === 'names') sh.innerHTML = namesHtml();
  else if (ui.sheet === 'export') sh.innerHTML = exportHtml();
  else sh.innerHTML = '';
  sh.scrollTop = 0;
}

function rowReady(cls, r) {
  if (!r.studentId) return false;
  if (r.absent) return true;
  return typeof r.value === 'number' && isFinite(r.value) && r.value >= 0 && r.value <= cls.max;
}

function confirmHtml() {
  const cls = activeClass();
  if (!cls || !ui.sheetData) return '';
  const rows = ui.sheetData.rows;
  const tooBig = rows.some(function (r) { return !r.absent && typeof r.value === 'number' && r.value > cls.max; });
  const body = rows.map(function (r, i) {
    const ok = rowReady(cls, r);
    const opts = ['<option value="">' + esc(t('unknown')) + '</option>'].concat(
      cls.students.map(function (s) {
        return '<option value="' + s.id + '"' + (r.studentId === s.id ? ' selected' : '') + '>' + esc(s.name) + '</option>';
      })
    ).join('');
    return '<div class="parse-row' + (ok ? '' : ' flag') + '">' +
      '<div class="spoken">' + esc(t('spokenWas')) + ': ' + esc(r.spoken || (r.absent ? t('absentCol') : '—')) + '</div>' +
      '<div class="line">' +
        '<select data-row-name="' + i + '" aria-label="' + esc(t('nameCol')) + '">' + opts + '</select>' +
        '<input type="number" inputmode="decimal" step="0.5" min="0" max="' + cls.max + '" data-row-mark="' + i + '"' +
          ' value="' + (r.absent || r.value == null ? '' : r.value) + '" aria-label="' + esc(t('markCol')) + '"' +
          (r.absent ? ' disabled' : '') + '>' +
        '<button class="del" data-row-del="' + i + '" aria-label="' + esc(t('rowDelete')) + '">×</button>' +
      '</div>' +
      '<button class="toggle-abs" data-row-abs="' + i + '" aria-pressed="' + r.absent + '" style="margin-top:8px">' +
        esc(t('absentCol')) + '</button>' +
      '</div>';
  }).join('');

  const ready = rows.length > 0 && rows.every(function (r) { return rowReady(cls, r); });

  return '<div class="sheet-inner">' +
    '<div class="sheet-head"><h2 id="sheet-title">' + esc(t('confirmTitle')) + '</h2>' +
      '<button class="btn-quiet" data-close-sheet>' + esc(t('close')) + '</button></div>' +
    (tooBig ? '<div class="notice">' + esc(t('useScale20')) +
      ' <button class="btn-quiet" data-max20>' + esc(t('switchTo20')) + '</button></div>' : '') +
    (rows.length ? body : '<p class="muted">' + esc(t('nothingToApply')) + '</p>') +
    '<div class="footer-actions">' +
      '<button data-cancel-sheet>' + esc(t('cancel')) + '</button>' +
      '<button class="btn-primary" data-confirm' + (ready ? '' : ' disabled') + '>' + esc(t('confirm')) + '</button>' +
    '</div>' +
    '<p class="muted small center" id="confirm-hint" style="margin-top:8px">' + (ready ? '' : esc(t('rowsIncomplete'))) + '</p>' +
    '</div>';
}

function refreshConfirmButton() {
  const cls = activeClass();
  const btn = document.querySelector('[data-confirm]');
  const hint = document.getElementById('confirm-hint');
  if (!cls || !btn || !ui.sheetData) return;
  const rows = ui.sheetData.rows;
  const ready = rows.length > 0 && rows.every(function (r) { return rowReady(cls, r); });
  if (ready) btn.removeAttribute('disabled');
  else btn.setAttribute('disabled', 'disabled');
  if (hint) hint.textContent = ready ? '' : t('rowsIncomplete');
}

function namesHtml() {
  const cls = activeClass();
  if (!cls) return '';
  const list = cls.students.map(function (s, i) {
    return '<li style="margin-bottom:8px" class="row spread"><span class="grow">' + (i + 1) + '. ' + esc(s.name) + '</span>' +
      '<button class="btn-quiet" data-del-student="' + s.id + '" aria-label="' + esc(t('rowDelete')) + '">×</button></li>';
  }).join('');
  return '<div class="sheet-inner">' +
    '<div class="sheet-head"><h2 id="sheet-title">' + esc(t('namesTitle')) + '</h2>' +
      '<button class="btn-quiet" data-close-sheet>' + esc(t('close')) + '</button></div>' +
    '<p class="muted small">' + esc(t('namesHint')) + '</p>' +
    '<textarea id="names-text" placeholder="أحمد بناني&#10;سلمى العلمي"></textarea>' +
    '<button class="btn-primary" data-add-names style="width:100%;margin-top:8px">' + esc(t('addNames')) + '</button>' +
    '<div class="card" style="margin-top:14px">' +
      '<div class="row" style="gap:8px"><input id="one-name" type="text" placeholder="' + esc(t('oneName')) + '">' +
      '<button data-add-one>' + esc(t('addOne')) + '</button></div>' +
    '</div>' +
    '<h3 style="margin:14px 0 8px">' + esc(t('currentList')) + ' (' + cls.students.length + ')</h3>' +
    (cls.students.length ? '<ol style="list-style:none;padding:0;margin:0">' + list + '</ol>'
      : '<p class="muted">' + esc(t('noStudents')) + '</p>') +
    '</div>';
}

/* ---------------- export: sheet on screen, copy, share ---------------- */
let exportScope = 'one';

function exportClasses(scope) {
  if (scope === 'all') return state.classes.filter(function (c) { return c.students.length; });
  const cls = activeClass();
  return cls && cls.students.length ? [cls] : [];
}

/* The sheet as rows of text: this is both what is shown and what is copied. */
function sheetRows(scope) {
  const rows = [[t('classLabel'), t('dateLabel'), '#', t('nameCol'), t('markCol'), t('absentCol')]];
  exportClasses(scope).forEach(function (cls) {
    cls.students.forEach(function (s, i) {
      const absent = s.mark === ABSENT;
      rows.push([
        cls.name, cls.sessionDate, String(i + 1), s.name,
        absent || s.mark == null ? '' : String(s.mark),
        absent ? t('absentCol') : ''
      ]);
    });
  });
  return rows;
}

function tsvText(rows) {
  return rows.map(function (r) { return r.join('\t'); }).join('\r\n') + '\r\n';
}

function sheetHtml(scope) {
  const classes = exportClasses(scope);
  if (!classes.length) return '<p class="muted">' + esc(t('exportEmpty')) + '</p>';
  const showClass = scope === 'all';
  const head = (showClass ? '<th class="c-class">' + esc(t('classLabel')) + '</th>' : '') +
    '<th class="c-idx">#</th><th class="c-name">' + esc(t('nameCol')) + '</th>' +
    '<th class="c-mark">' + esc(t('markCol')) + '</th><th class="c-abs">' + esc(t('absentCol')) + '</th>';
  let body = '';
  let total = 0;
  classes.forEach(function (cls) {
    cls.students.forEach(function (s, i) {
      const absent = s.mark === ABSENT;
      total++;
      body += '<tr>' + (showClass ? '<td class="c-class">' + esc(cls.name) + '</td>' : '') +
        '<td class="c-idx num">' + (i + 1) + '</td>' +
        '<td class="c-name">' + esc(s.name) + '</td>' +
        '<td class="c-mark num">' + (absent || s.mark == null ? '' : esc(String(s.mark))) + '</td>' +
        '<td class="c-abs">' + (absent ? esc(t('absentCol')) : '') + '</td></tr>';
    });
  });
  const sub = scope === 'one'
    ? '<p class="muted small" style="margin:0 0 8px">' + esc(classes[0].name) + ' · <bdi dir="ltr">' + esc(classes[0].sessionDate) + '</bdi></p>'
    : '';
  return sub + '<div class="sheet-table-wrap"><table class="sheet-table">' +
    '<thead><tr>' + head + '</tr></thead><tbody>' + body + '</tbody></table></div>' +
    '<p class="muted small" style="margin:8px 0 0">' + total + ' ' + esc(t('rowsCount')) + '</p>';
}

async function copySheet(scope) {
  const rows = sheetRows(scope);
  const count = rows.length - 1;
  if (!count) { setExportStatus(t('exportEmpty'), '', false); return; }
  const text = tsvText(rows);
  let ok = false;
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(text);
      ok = true;
    }
  } catch (e) { ok = false; }
  const ta = document.getElementById('copy-fallback');
  if (!ok && ta) {
    ta.value = text;
    ta.classList.add('show');
    try {
      ta.focus();
      ta.select();
      ta.setSelectionRange(0, text.length);
      ok = document.execCommand('copy');
    } catch (e) { ok = false; }
  }
  if (ok) {
    setExportStatus('Copied ' + count + ' ' + t('rowsCount') + '. Paste into Excel, Google Sheets or WhatsApp.', 'ok', false);
  } else {
    setExportStatus(t('copyBlocked'), 'info', false);
    if (ta) { ta.value = text; ta.classList.add('show'); }
  }
}

async function shareSheet(scope) {
  const classes = exportClasses(scope);
  if (!classes.length) { setExportStatus(t('exportEmpty'), '', false); return; }
  const label = scope === 'all' ? 'all-classes' : classes[0].name;
  const name = 'marks-' + safeFile(label) + '-' + todayStr() + '.xlsx';
  let file = null;
  try {
    const blob = buildXlsx(classes);
    if (typeof File === 'function' && navigator.canShare) {
      const candidate = new File([blob], name, { type: XLSX_TYPE });
      if (navigator.canShare({ files: [candidate] })) file = candidate;
    }
  } catch (e) { file = null; }
  if (file && typeof navigator.share === 'function') {
    try {
      await navigator.share({ files: [file], title: name });
      setExportStatus('Sent to the share menu: ' + name + '. Pick Excel, Drive, WhatsApp or Gmail.', 'ok', false);
      return;
    } catch (e) {
      if (e && e.name === 'AbortError') { setExportStatus('Share canceled.', '', false); return; }
    }
  }
  if (typeof navigator.share === 'function') {
    try {
      await navigator.share({ title: 'Marks', text: tsvText(sheetRows(scope)) });
      setExportStatus('Sent to the share menu.', 'ok', false);
      return;
    } catch (e) {
      if (e && e.name === 'AbortError') { setExportStatus('Share canceled.', '', false); return; }
    }
  }
  await copySheet(scope);
  setExportStatus(t('shareNoApi') + ' Copied the sheet instead: paste it into WhatsApp or Excel.', 'ok', false);
}

function exportHtml() {
  const cls = activeClass();
  if (!cls) return '';
  const rows = sheetRows(exportScope);
  const count = rows.length - 1;
  const error = exportProblems.length ? 'Could not prepare ' + Array.from(new Set(exportProblems)).join(' or ') + '. Tap Retry.' : '';
  const dl = [['xlsx', 'Excel'], ['csv', 'CSV']].map(function (e) {
    const key = exportScope + '-' + e[0];
    const item = exportFiles[key];
    if (!item || !item.url) return '';
    return '<a class="btn" data-download="' + key + '" href="' + esc(item.url) + '" download="' + esc(item.name) + '">' + e[1] + '</a>';
  }).join('');
  return '<div class="sheet-inner">' +
    '<div class="sheet-head"><h2 id="sheet-title">' + esc(t('exportTitle')) + '</h2>' +
      '<button class="btn-quiet" data-close-sheet>' + esc(t('close')) + '</button></div>' +
    '<div class="sheet-scope">' +
      '<button class="chip plain" data-scope="one" aria-pressed="' + (exportScope === 'one') + '">' + esc(t('thisClass')) + '</button>' +
      '<button class="chip plain" data-scope="all" aria-pressed="' + (exportScope === 'all') + '">' + esc(t('allClasses')) + ' (' + state.classes.length + ')</button>' +
    '</div>' +
    sheetHtml(exportScope) +
    '<div class="sheet-actions">' +
      '<button class="btn-primary" data-copy-sheet' + (count ? '' : ' disabled') + '>' + esc(t('copyBtn')) + '</button>' +
      '<button data-share-sheet' + (count ? '' : ' disabled') + '>' + esc(t('shareBtn')) + '</button>' +
    '</div>' +
    '<div id="export-status" role="status" class="export-status' + (error ? ' notice err' : '') + '">' +
      (error ? '<div>' + esc(error) + '</div><button class="btn-quiet" data-export-retry>Retry</button>' : '') + '</div>' +
    '<textarea id="copy-fallback" class="copy-fallback" readonly aria-label="' + esc(t('copyBtn')) + '"></textarea>' +
    (dl ? '<details style="margin-top:12px"><summary class="muted">' + esc(t('downloadInstead')) + '</summary>' +
      '<p class="muted small" style="margin:8px 0">' + esc(t('downloadHint')) + '</p>' +
      '<div class="export-actions">' + dl + '</div></details>' : '') +
    (androidStandalone() ? '<p class="muted small">No file? Open this page in a Chrome tab.</p>' : '') +
    '</div>';
}

/* =========================================================
   Actions
   ========================================================= */
function toast(msg) {
  const el = document.getElementById('toast');
  if (!el) return;
  el.textContent = msg;
  el.classList.remove('hidden');
  if (toast.timer) clearTimeout(toast.timer);
  toast.timer = setTimeout(function () { el.classList.add('hidden'); }, 3600);
}

function pushHistory(cls) {
  history.push({
    classId: cls.id,
    marks: cls.students.map(function (s) { return { id: s.id, mark: s.mark }; })
  });
  if (history.length > MAX_HISTORY) history.shift();
}

function undoLast() {
  const h = history.pop();
  if (!h) { toast(t('undoEmpty')); return; }
  const cls = state.classes.filter(function (c) { return c.id === h.classId; })[0];
  if (!cls) return;
  h.marks.forEach(function (m) {
    const st = cls.students.filter(function (s) { return s.id === m.id; })[0];
    if (st) st.mark = m.mark;
  });
  save();
  render();
  toast(t('undoDone'));
}

function addClass() {
  const inp = document.getElementById('new-class-name');
  const name = ((inp && inp.value) || '').trim();
  if (!name) { if (inp) inp.focus(); return; }
  const cls = { id: uid(), name: name, max: 10, sessionDate: todayStr(), students: [] };
  state.classes.push(cls);
  ui.classId = cls.id;
  ui.view = 'class';
  save();
  render();
  window.scrollTo(0, 0);
}

function addNamesFromText(text) {
  const cls = activeClass();
  if (!cls) return 0;
  const seen = {};
  cls.students.forEach(function (s) { seen[normBase(s.name)] = true; });
  let added = 0;
  String(text || '').split(/[\r\n]+/).forEach(function (line) {
    let raw = line.replace(/^\s*\d+\s*[.)\-\u2013]\s*/, '');
    const cells = raw.split('\t').map(function (c) { return c.trim(); }).filter(Boolean);
    let name = (cells[0] || raw).replace(/\s+/g, ' ').trim();
    if (!name) return;
    const key = normBase(name);
    if (!key || seen[key]) return;
    seen[key] = true;
    cls.students.push({ id: uid(), name: name, mark: null });
    added++;
  });
  if (added) save();
  return added;
}

function setMarkValue(sid, raw) {
  const cls = activeClass();
  if (!cls) return;
  const st = cls.students.filter(function (s) { return s.id === sid; })[0];
  if (!st) return;
  if (raw === '' || raw === null || raw === undefined) {
    st.mark = null;
  } else {
    const n = Number(String(raw).replace(',', '.'));
    st.mark = isFinite(n) ? n : null;
  }
  save();
  updateStatsOnly();
}

function toggleAbsent(sid) {
  const cls = activeClass();
  if (!cls) return;
  const st = cls.students.filter(function (s) { return s.id === sid; })[0];
  if (!st) return;
  pushHistory(cls);
  st.mark = st.mark === ABSENT ? null : ABSENT;
  save();
  render();
}

function openConfirmFromText(text) {
  const cls = activeClass();
  if (!cls) return;
  const src = String(text || '').trim();
  if (!src) { toast(t('nothingToApply')); return; }
  const items = parseTranscript(src);
  if (!items.length) { toast(t('nothingToApply')); return; }
  ui.sheetData = {
    source: src,
    rows: items.map(function (it) {
      const m = it.spoken ? matchStudent(it.spoken, cls.students) : { id: null, cands: [] };
      return { spoken: it.spoken, studentId: m.id, cands: m.cands, value: it.value, absent: it.absent };
    })
  };
  openSheet('confirm');
}

function applyPending() {
  const cls = activeClass();
  if (!cls || !ui.sheetData) return;
  const rows = ui.sheetData.rows.filter(function (r) { return rowReady(cls, r); });
  if (!rows.length) { toast(t('nothingToApply')); return; }
  pushHistory(cls);
  let n = 0;
  rows.forEach(function (r) {
    const st = cls.students.filter(function (s) { return s.id === r.studentId; })[0];
    if (!st) return;
    st.mark = r.absent ? ABSENT : Number(r.value);
    n++;
  });
  save();
  finalText = '';
  closeSheet();
  render();
  toast(n + ' ' + t('applied'));
}

function flagRow(el) {
  const cls = activeClass();
  if (!cls || !ui.sheetData) return;
  const holder = el.closest('[data-row-name],[data-row-mark]');
  if (!holder) return;
  const attr = holder.hasAttribute('data-row-name') ? 'data-row-name' : 'data-row-mark';
  const i = Number(holder.getAttribute(attr));
  const r = ui.sheetData.rows[i];
  const wrap = holder.closest('.parse-row');
  if (r && wrap) wrap.classList.toggle('flag', !rowReady(cls, r));
}

/* =========================================================
   Speech
   ========================================================= */
function speechCtor() {
  return window.SpeechRecognition || window.webkitSpeechRecognition || null;
}

function updateMicUI() {
  const mic = document.querySelector('[data-mic]');
  const label = document.getElementById('mic-label');
  if (mic) mic.classList.toggle('rec', listening);
  if (label) label.textContent = listening ? t('listening') : t('tapToSpeak');
}

function updateSpeechChips() {
  const chips = document.querySelectorAll('[data-speech-lang]');
  for (let i = 0; i < chips.length; i++) {
    chips[i].setAttribute('aria-pressed', String(chips[i].getAttribute('data-speech-lang') === state.speechLang));
  }
}

function startMic() {
  if (!activeClass()) return;
  const SR = speechCtor();
  if (!SR) { setSpeechNotice(t('speechUnsupported'), 'err'); return; }
  finalText = '';
  setSpeechNotice('', '');
  const live = document.getElementById('live');
  if (live) live.textContent = '';
  try {
    rec = new SR();
  } catch (err) {
    setSpeechNotice(t('speechUnsupported'), 'err');
    return;
  }
  rec.lang = state.speechLang || 'ar-MA';
  rec.continuous = true;
  rec.interimResults = true;
  rec.maxAlternatives = 1;
  rec.onstart = function () { listening = true; updateMicUI(); };
  rec.onresult = function (ev) {
    let interim = '';
    for (let i = ev.resultIndex; i < ev.results.length; i++) {
      const res = ev.results[i];
      const txt = res[0] && res[0].transcript ? res[0].transcript : '';
      if (res.isFinal) finalText += ' ' + txt;
      else interim += ' ' + txt;
    }
    const box = document.getElementById('live');
    if (box) box.textContent = (finalText + ' ' + interim).trim();
  };
  rec.onerror = function (ev) {
    listening = false;
    updateMicUI();
    const code = ev && ev.error ? ev.error : '';
    if (code === 'not-allowed' || code === 'service-not-allowed') setSpeechNotice(t('speechDenied'), 'err');
    else if (code === 'network') setSpeechNotice(t('speechNetwork'), '');
    else if (code === 'language-not-supported') setSpeechNotice(t('speechLangErr'), '');
    else if (code === 'no-speech' || code === 'aborted') { /* stay quiet */ }
    else setSpeechNotice(t('speechGeneric'), '');
  };
  rec.onend = function () {
    listening = false;
    updateMicUI();
    const said = finalText.trim();
    if (said) {
      finalText = '';
      openConfirmFromText(said);
    }
  };
  try {
    rec.start();
  } catch (err) {
    setSpeechNotice(t('speechGeneric'), '');
  }
}

function stopMic() {
  if (rec) { try { rec.stop(); } catch (e) { /* ignore */ } }
  listening = false;
  updateMicUI();
}

/* =========================================================
   Events
   ========================================================= */
document.addEventListener('click', function (e) {
  const link = e.target.closest('a[data-download]');
  if (link) {
    const item = exportFiles[link.getAttribute('data-download')];
    if (!item) { e.preventDefault(); setExportStatus('Could not start the download. Try again.', 'err', true); return; }
    if (item.format === 'xlsx' && !savePickerFailed && typeof window.showSaveFilePicker === 'function') {
      e.preventDefault();
      chooseSave(item, document.getElementById('export-status'));
    } else {
      // A normal browser download has no web API that confirms it was saved.
      setExportStatus('Download requested: ' + item.name + '. Check Downloads. If it is not there, tap Download again or try the other format.', 'info', false);
    }
    return;
  }
  const el = e.target.closest('button');
  if (!el) return;
  const cls = activeClass();

  if (el.hasAttribute('data-open')) {
    ui.classId = el.getAttribute('data-open');
    ui.view = 'class';
    speechNotice = '';
    render();
    window.scrollTo(0, 0);
    return;
  }
  if (el.hasAttribute('data-back')) { ui.view = 'classes'; ui.classId = null; closeSheet(); render(); window.scrollTo(0, 0); return; }
  if (el.hasAttribute('data-add-class')) { addClass(); return; }
  if (el.hasAttribute('data-mic')) { if (listening) stopMic(); else startMic(); return; }
  if (el.hasAttribute('data-speech-lang')) { state.speechLang = el.getAttribute('data-speech-lang'); save(); updateSpeechChips(); return; }
  if (el.hasAttribute('data-parse')) {
    const ta = document.getElementById('manual');
    openConfirmFromText(ta ? ta.value : '');
    return;
  }
  if (el.hasAttribute('data-names')) { openSheet('names'); return; }
  if (el.hasAttribute('data-add-names')) {
    const ta = document.getElementById('names-text');
    const n = addNamesFromText(ta ? ta.value : '');
    if (ta) ta.value = '';
    render();
    toast(n ? n + ' ' + t('studentsCount') : t('noStudents'));
    return;
  }
  if (el.hasAttribute('data-add-one')) {
    const inp = document.getElementById('one-name');
    const n = addNamesFromText(inp ? inp.value : '');
    if (inp) inp.value = '';
    render();
    if (!n) toast(t('noStudents'));
    return;
  }
  if (el.hasAttribute('data-del-student')) {
    if (!cls) return;
    const sid = el.getAttribute('data-del-student');
    pushHistory(cls);
    cls.students = cls.students.filter(function (s) { return s.id !== sid; });
    save();
    render();
    return;
  }
  if (el.hasAttribute('data-undo')) { undoLast(); return; }
  if (el.hasAttribute('data-export') && cls) { exportScope = 'one'; prepareExports(cls); openSheet('export'); return; }
  if (el.hasAttribute('data-scope')) { exportScope = el.getAttribute('data-scope') === 'all' ? 'all' : 'one'; renderSheet(); return; }
  if (el.hasAttribute('data-copy-sheet')) { copySheet(exportScope); return; }
  if (el.hasAttribute('data-share-sheet')) { shareSheet(exportScope); return; }
  if (el.hasAttribute('data-export-retry') && cls) { prepareExports(cls); renderSheet(); return; }
  if (el.hasAttribute('data-share-export')) {
    const item = exportFiles[el.getAttribute('data-share-export')];
    if (item && item.file) shareExport(item);
    return;
  }
  if (el.hasAttribute('data-max')) {
    if (!cls) return;
    const m = Number(el.getAttribute('data-max')) === 20 ? 20 : 10;
    if (cls.max !== m) { cls.max = m; save(); render(); }
    return;
  }
  if (el.hasAttribute('data-max20')) {
    if (!cls) return;
    cls.max = 20;
    save();
    render();
    return;
  }
  if (el.hasAttribute('data-abs')) { toggleAbsent(el.getAttribute('data-abs')); return; }
  if (el.hasAttribute('data-clear-marks')) {
    if (!cls) return;
    if (window.confirm(t('clearMarksConfirm'))) {
      pushHistory(cls);
      cls.students.forEach(function (s) { s.mark = null; });
      save();
      render();
    }
    return;
  }
  if (el.hasAttribute('data-del-class')) {
    if (!cls) return;
    if (window.confirm(t('deleteClassConfirm'))) {
      state.classes = state.classes.filter(function (c) { return c.id !== cls.id; });
      ui.view = 'classes';
      ui.classId = null;
      save();
      render();
    }
    return;
  }
  if (el.hasAttribute('data-close-sheet') || el.hasAttribute('data-cancel-sheet')) { closeSheet(); return; }
  if (el.hasAttribute('data-confirm')) { applyPending(); return; }
  if (el.hasAttribute('data-row-del')) {
    if (!ui.sheetData) return;
    ui.sheetData.rows.splice(Number(el.getAttribute('data-row-del')), 1);
    renderSheet();
    return;
  }
  if (el.hasAttribute('data-row-abs')) {
    if (!ui.sheetData) return;
    const r = ui.sheetData.rows[Number(el.getAttribute('data-row-abs'))];
    if (!r) return;
    r.absent = !r.absent;
    if (r.absent) r.value = null;
    renderSheet();
    return;
  }
});

document.addEventListener('input', function (e) {
  const markEl = e.target.closest('[data-mark]');
  if (markEl) { setMarkValue(markEl.getAttribute('data-mark'), markEl.value); return; }
  const rowMark = e.target.closest('[data-row-mark]');
  if (rowMark && ui.sheetData) {
    const i = Number(rowMark.getAttribute('data-row-mark'));
    const r = ui.sheetData.rows[i];
    if (r) {
      r.value = rowMark.value === '' ? null : Number(String(rowMark.value).replace(',', '.'));
      flagRow(rowMark);
      refreshConfirmButton();
    }
  }
});

document.addEventListener('change', function (e) {
  const sel = e.target.closest('[data-row-name]');
  if (sel && ui.sheetData) {
    const i = Number(sel.getAttribute('data-row-name'));
    const r = ui.sheetData.rows[i];
    if (r) {
      r.studentId = sel.value || null;
      flagRow(sel);
      refreshConfirmButton();
    }
    return;
  }
  if (e.target.id === 'session-date') {
    const cls = activeClass();
    if (cls) { cls.sessionDate = e.target.value || todayStr(); save(); }
  }
});

document.addEventListener('keydown', function (e) {
  if (e.key === 'Escape' && ui.sheet) closeSheet();
});

/* =========================================================
   Boot
   ========================================================= */
function init() {
  render();
  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    navigator.serviceWorker.register('./sw.js').catch(function () { /* offline mode unavailable */ });
  }
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
else init();
