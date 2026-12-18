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
  rowOne: 'row',
  rowsSaved: 'rows saved',
  fromFile: 'From a file (.xlsx or .csv)',
  importTitle: 'Add names from a file',
  namesFound: 'names found',
  oneNameFound: 'name found',
  noNamesFound: 'No names found in that file. Try another column or another file.',
  columnLabel: 'Column',
  columnWord: 'Column',
  addThese: 'Add',
  xlsOld: 'That is an old .xls file. Open it in Excel and save it as .xlsx or CSV, then pick the new file. You can also paste the names below.',
  xlsxNoSupport: 'This browser cannot read .xlsx here. Save the file as CSV and pick that instead.',
  badFile: 'That file could not be read. Try an .xlsx or a .csv file.',
  fileEmpty: 'That file has no names in it.',
  pickRight: 'Pick the right student',
  leftOut: 'not matched to a student, left out of this sheet',
  rowSaved: 'row saved',
  copyBlocked: 'Your browser blocked the automatic copy. The text is below: long-press it, Select all, Copy.',
  shareNoApi: 'This browser has no share menu.',
  downloadInstead: 'Download a file instead',
  downloadHint: 'Only if you want the file itself. Many phones block downloads; Copy and Share always work.',
  build: 'v3',
  plainTextBtn: 'Plain text',
  selectAll: 'Select all',
  plainHint: 'Long-press the text, then tap Copy.',
  rosterTitle: 'Class list',
  rosterHint: 'Paste the names, one per line or separated by commas. Arabic or Latin, in the order you want.',
  dictateNames: 'Dictate names',
  addNamesShort: 'Add names',
  keepAsTyped: 'Not in list',
  moreNames: 'More…',
  matchName: 'Match to',
  notMatched: 'Not matched',
  noNamesExport: 'No names in this class yet. Paste or dictate the list here, then the sheet appears.',
  savedUnmatched: 'saved as typed (not in the list)',
  skipNoMark: 'Rows with no mark are skipped.',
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
    const asNumber = word.replace(/[\u0660-\u0669]/g, function (d) { return String(d.charCodeAt(0) - 0x0660); })
      .replace(/[\u06F0-\u06F9]/g, function (d) { return String(d.charCodeAt(0) - 0x06F0); })
      .replace(/^[^\d]+/, '')
      .replace(/[^\d]+$/, '');
    if (/^\d+[.,]\d+$/.test(asNumber)) {
      out.push({ n: asNumber, raw: asNumber });
      return;
    }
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

/* Arabic letter to Latin, so an Arabic name spoken aloud can meet the same
   name written in Latin letters on the roster. */
const AR_LATIN = {
  '\u0627': 'a', '\u0628': 'b', '\u062A': 't', '\u062B': 't', '\u062C': 'j',
  '\u062D': 'h', '\u062E': 'kh', '\u062F': 'd', '\u0630': 'd', '\u0631': 'r',
  '\u0632': 'z', '\u0633': 's', '\u0634': 'sh', '\u0635': 's', '\u0636': 'd',
  '\u0637': 't', '\u0638': 'd', '\u0639': 'a', '\u063A': 'gh', '\u0641': 'f',
  '\u0642': 'k', '\u0643': 'k', '\u0644': 'l', '\u0645': 'm', '\u0646': 'n',
  '\u0647': 'h', '\u0648': 'u', '\u064A': 'i', '\u0621': '', '\u0626': 'i',
  '\u0624': 'u', '\u067E': 'p', '\u0686': 'ch', '\u06A4': 'v', '\u06AF': 'g'
};

function translit(input) {
  const src = String(input == null ? '' : input);
  let out = '';
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (ch === '\u064A' && i === 0) { out += 'y'; continue; }
    if (ch === '\u0648' && i === 0) { out += 'w'; continue; }
    out += (AR_LATIN[ch] !== undefined ? AR_LATIN[ch] : ch);
  }
  return out;
}

/* Sounds that Arabic and Latin spell differently, folded to one form. */
const PHON_FOLD = [
  [/ch/g, 'sh'], [/ph/g, 'f'], [/ck/g, 'k'], [/c/g, 'k'], [/q/g, 'k'],
  [/x/g, 'ks'], [/th/g, 't'], [/dh/g, 'd'], [/kh/g, 'k'], [/gh/g, 'g'],
  [/ou/g, 'u'], [/oo/g, 'u'], [/ee/g, 'i'], [/ea/g, 'i'], [/aa/g, 'a'],
  [/ii/g, 'i'], [/uu/g, 'u'], [/y/g, 'i'], [/(.)\1+/g, '$1']
];

function foldName(input) {
  let x = translit(normBase(input)).toLowerCase();
  for (let i = 0; i < PHON_FOLD.length; i++) x = x.replace(PHON_FOLD[i][0], PHON_FOLD[i][1]);
  return x.replace(/[^a-z ]/g, '').replace(/\s+/g, ' ').trim();
}

function nameSim(x, y) {
  if (!x || !y) return 0;
  if (x === y) return 1;
  let sc;
  if (x.length >= 3 && y.indexOf(x) === 0) sc = 0.92 - Math.min(0.16, (y.length - x.length) * 0.04);
  else if (y.length >= 3 && x.indexOf(y) === 0) sc = 0.92 - Math.min(0.16, (x.length - y.length) * 0.04);
  else {
    const d = lev(x, y);
    sc = Math.max(0, 1 - d / Math.max(x.length, y.length));
  }
  // A different first sound means a different name far more often than a
  // different middle letter does.
  if (x.charAt(0) !== y.charAt(0)) sc *= 0.55;
  return sc;
}

/* 0..100. Compares the folded sound of both names, whole and word by word,
   so an Arabic name meets its Latin spelling. */
function scoreName(spoken, name) {
  const a = foldName(spoken);
  const b = foldName(name);
  if (!a || !b) return 0;
  let best = nameSim(a, b);
  const at = a.split(' ');
  const bt = b.split(' ');
  for (let i = 0; i < at.length; i++) {
    if (at[i].length < 2) continue;
    for (let j = 0; j < bt.length; j++) {
      if (bt[j].length < 2) continue;
      best = Math.max(best, nameSim(at[i], bt[j]) * 0.97);
    }
  }
  const sa = a.replace(/[aeiou]/g, '');
  const sb = b.replace(/[aeiou]/g, '');
  if (sa.length >= 2 && sa === sb) best = Math.max(best, 0.9);
  return Math.round(best * 100);
}

/* Same name once the sounds are folded: خالد = خالد, or the first name of
   خالد بناني said on its own. */
function isExactName(spoken, name) {
  const a = foldName(spoken);
  const b = foldName(name);
  if (!a || !b) return false;
  if (a === b) return true;
  const parts = b.split(' ');
  return parts.length > 1 && parts[0] === a;
}

/* One letter apart, same first sound, same length: Khalid / Khaled. */
function isNearExactName(spoken, name) {
  const a = foldName(spoken);
  const b = foldName(name);
  if (!a || !b) return false;
  if (a === b) return true;
  if (a.charAt(0) !== b.charAt(0)) return false;
  if (Math.abs(a.length - b.length) > 1) return false;
  return lev(a, b) <= 1;
}

/* Best pick plus the next two names to tap, for the check sheet.
   A name is only picked for him when it is exact or one letter off and no
   other name is anywhere near: a mark on the wrong pupil is the one mistake
   this app cannot make. Everything else asks him to choose. */
function matchStudent(spoken, students) {
  const list = students.filter(function (st) { return !st.unassigned; });
  const scored = list.map(function (st) {
    return {
      id: st.id,
      name: st.name,
      score: scoreName(spoken, st.name),
      exact: isExactName(spoken, st.name),
      near: isNearExactName(spoken, st.name)
    };
  });
  scored.sort(function (a, b) {
    const rank = function (c) { return (c.exact ? 2 : 0) + (c.near ? 1 : 0); };
    return rank(b) - rank(a) || b.score - a.score || String(a.name).localeCompare(String(b.name));
  });
  const top = scored[0] || null;
  const runner = scored[1] || null;
  const competing = !!runner && (runner.exact || runner.near ||
    (!top.exact && runner.score >= 70));
  const confident = !!top && (top.exact || top.near) && !competing;
  const cands = scored.filter(function (c, i) {
    return i < 3 && (c.exact || c.near || c.score >= 35);
  }).slice(0, 3);
  return {
    id: confident ? top.id : null,
    best: confident ? top : null,
    ask: !!top && !confident,
    cands: cands
  };
}

/* =========================================================
   Class list from a file (.xlsx, .csv), read in the browser
   ========================================================= */
const HEADER_WORDS = ['name', 'names', 'nom', 'noms', 'prenom', 'prenoms', 'pr\u00e9nom', 'pr\u00e9noms',
  'student', 'students', 'pupil', 'pupils', 'eleve', 'eleves', '\u00e9l\u00e8ve', '\u00e9l\u00e8ves',
  'id', 'no', 'num', 'number', 'numero', 'num\u00e9ro', 'index', 'ordre', 'mark', 'marks', 'note', 'notes',
  'classe', 'class', 'level', 'niveau', 'list', 'liste', 'full', 'first', 'last', 'surname',
  'complet', 'complete', 'الكامل', 'كامل',
  '\u0627\u0633\u0645', '\u0627\u0644\u0627\u0633\u0645', '\u0627\u0644\u0623\u0633\u0645\u0627\u0621',
  '\u0627\u0644\u062a\u0644\u0645\u064a\u0630', '\u0627\u0644\u062a\u0644\u0627\u0645\u064a\u0630',
  '\u0627\u0644\u0645\u062a\u0639\u0644\u0645', '\u0627\u0644\u0645\u062a\u0639\u0644\u0645\u0648\u0646',
  '\u0631\u0642\u0645', '\u0627\u0644\u0646\u0642\u0637\u0629', '\u0627\u0644\u0646\u0642\u0637',
  '\u0627\u0644\u0642\u0633\u0645', '\u0627\u0644\u0645\u0633\u062a\u0648\u0649', '\u0645\u0644\u0627\u062d\u0638\u0629'];

function readAsText(bytes) {
  return new TextDecoder('utf-8').decode(bytes);
}

async function inflateRaw(bytes) {
  if (typeof DecompressionStream !== 'function') throw new Error('no-inflate');
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

/* Minimal zip reader: enough for the XML parts of an .xlsx. */
async function unzipXmlParts(buf) {
  const bytes = new Uint8Array(buf);
  const view = new DataView(buf);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65558); i--) {
    if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('not-zip');
  const count = view.getUint16(eocd + 10, true);
  let off = view.getUint32(eocd + 16, true);
  const parts = {};
  for (let i = 0; i < count; i++) {
    if (off + 46 > bytes.length || view.getUint32(off, true) !== 0x02014b50) break;
    const method = view.getUint16(off + 10, true);
    const compSize = view.getUint32(off + 20, true);
    const nameLen = view.getUint16(off + 28, true);
    const extraLen = view.getUint16(off + 30, true);
    const commentLen = view.getUint16(off + 32, true);
    const localOff = view.getUint32(off + 42, true);
    const name = readAsText(bytes.subarray(off + 46, off + 46 + nameLen));
    off += 46 + nameLen + extraLen + commentLen;
    if (!/^xl\/(worksheets\/sheet\d+\.xml|sharedStrings\.xml)$/.test(name)) continue;
    const lNameLen = view.getUint16(localOff + 26, true);
    const lExtraLen = view.getUint16(localOff + 28, true);
    const start = localOff + 30 + lNameLen + lExtraLen;
    const raw = bytes.subarray(start, start + compSize);
    parts[name] = method === 0 ? raw : await inflateRaw(raw);
  }
  return parts;
}

function colIndexFromRef(ref) {
  const m = /^([A-Z]+)/.exec(String(ref || '').toUpperCase());
  if (!m) return 0;
  let n = 0;
  for (let i = 0; i < m[1].length; i++) n = n * 26 + (m[1].charCodeAt(i) - 64);
  return n - 1;
}

function xmlDoc(text) {
  return new DOMParser().parseFromString(text, 'application/xml');
}

function gridNormalise(rows) {
  const out = [];
  (rows || []).forEach(function (r) {
    if (!r) return;
    const row = [];
    for (let i = 0; i < r.length; i++) row[i] = String(r[i] == null ? '' : r[i]);
    out.push(row);
  });
  return out;
}

async function parseXlsxBuffer(buf) {
  const parts = await unzipXmlParts(buf);
  const shared = [];
  if (parts['xl/sharedStrings.xml']) {
    const sis = xmlDoc(readAsText(parts['xl/sharedStrings.xml'])).getElementsByTagName('si');
    for (let i = 0; i < sis.length; i++) {
      const ts = sis[i].getElementsByTagName('t');
      let str = '';
      for (let j = 0; j < ts.length; j++) str += ts[j].textContent;
      shared.push(str);
    }
  }
  const sheetName = Object.keys(parts).filter(function (n) { return n.indexOf('worksheets/') > 0; })
    .sort(function (a, b) { return a.localeCompare(b, undefined, { numeric: true }); })[0];
  if (!sheetName) throw new Error('no-sheet');
  const doc = xmlDoc(readAsText(parts[sheetName]));
  const rows = [];
  const rowEls = doc.getElementsByTagName('row');
  for (let i = 0; i < rowEls.length; i++) {
    const rowEl = rowEls[i];
    const rIdx = Number(rowEl.getAttribute('r') || (i + 1)) - 1;
    const cells = [];
    const cellEls = rowEl.getElementsByTagName('c');
    for (let j = 0; j < cellEls.length; j++) {
      const c = cellEls[j];
      const ci = colIndexFromRef(c.getAttribute('r') || '');
      const type = c.getAttribute('t');
      let value = '';
      if (type === 's') {
        const vEl = c.getElementsByTagName('v')[0];
        value = shared[Number(vEl ? vEl.textContent : -1)] || '';
      } else if (type === 'inlineStr') {
        const ts = c.getElementsByTagName('t');
        for (let k = 0; k < ts.length; k++) value += ts[k].textContent;
      } else {
        const vEl = c.getElementsByTagName('v')[0];
        value = vEl ? vEl.textContent : '';
      }
      cells[ci] = value;
    }
    rows[rIdx] = cells;
  }
  return gridNormalise(rows);
}

function parseCsvText(text) {
  const src = String(text || '').replace(/^\uFEFF/, '');
  const firstLine = src.split(/\r?\n/)[0] || '';
  const counts = [
    [',', (firstLine.match(/,/g) || []).length],
    [';', (firstLine.match(/;/g) || []).length],
    ['\t', (firstLine.match(/\t/g) || []).length]
  ];
  counts.sort(function (a, b) { return b[1] - a[1]; });
  const delim = counts[0][1] ? counts[0][0] : ',';
  const rows = [];
  let row = [];
  let field = '';
  let quoted = false;
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (quoted) {
      if (ch === '"') {
        if (src[i + 1] === '"') { field += '"'; i++; } else quoted = false;
      } else field += ch;
    } else if (ch === '"') {
      quoted = true;
    } else if (ch === delim) {
      row.push(field);
      field = '';
    } else if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else if (ch !== '\r') {
      field += ch;
    }
  }
  if (field.length || row.length) { row.push(field); rows.push(row); }
  return gridNormalise(rows);
}

/* An .xls exported by many school systems is really an HTML table. */
function parseHtmlTable(text) {
  const doc = new DOMParser().parseFromString(text, 'text/html');
  const table = doc.querySelector('table');
  if (!table) throw new Error('no-table');
  const rows = [];
  const trs = table.querySelectorAll('tr');
  for (let i = 0; i < trs.length; i++) {
    const cells = [];
    const tds = trs[i].querySelectorAll('td,th');
    for (let j = 0; j < tds.length; j++) cells.push(tds[j].textContent);
    rows.push(cells);
  }
  return gridNormalise(rows);
}

function nameLike(value) {
  const s = String(value == null ? '' : value).trim();
  if (!s || s.length > 70) return false;
  if (!/[A-Za-z\u0600-\u06FF]/.test(s)) return false;
  if (/^[\d\s.,:/+()\-]+$/.test(s)) return false;
  const bare = s.replace(/\s/g, '');
  const digits = (s.match(/\d/g) || []).length;
  if (digits > bare.length * 0.4) return false;
  return true;
}

function isHeaderCell(value) {
  const words = String(value || '').toLowerCase().replace(/[._:\-()\[\]]/g, ' ').split(/\s+/).filter(Boolean);
  if (!words.length || words.length > 5) return false;
  return words.some(function (w) { return HEADER_WORDS.indexOf(w) >= 0; });
}

function columnCandidates(grid) {
  const width = grid.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
  const cols = [];
  for (let c = 0; c < width; c++) {
    let filled = 0;
    let names = 0;
    const samples = [];
    for (let r = 0; r < grid.length; r++) {
      const v = String((grid[r] && grid[r][c]) || '').replace(/\s+/g, ' ').trim();
      if (!v) continue;
      filled++;
      if (r === 0 && isHeaderCell(v)) continue;
      if (!nameLike(v)) continue;
      names++;
      if (samples.length < 3) samples.push(v);
    }
    if (names) cols.push({ index: c, names: names, ratio: names / Math.max(1, filled), samples: samples });
  }
  cols.sort(function (a, b) { return b.names - a.names || b.ratio - a.ratio; });
  if (cols.length > 1) {
    // A single stray cell is not a name column once a real one exists.
    return cols.filter(function (c, i) { return i === 0 || c.names >= 2; });
  }
  return cols;
}

function columnValues(grid, colIndex) {
  const out = [];
  for (let r = 0; r < grid.length; r++) {
    const v = String((grid[r] && grid[r][colIndex]) || '').replace(/\s+/g, ' ').trim();
    if (!v) continue;
    if (r === 0 && isHeaderCell(v)) continue;
    if (!nameLike(v)) continue;
    out.push(v);
  }
  return out;
}

function pickFile() {
  ui.sheetBefore = ui.sheet;
  let el = document.getElementById('roster-file');
  if (!el) {
    el = document.createElement('input');
    el.type = 'file';
    el.id = 'roster-file';
    el.accept = '.xlsx,.csv,.xls,.txt,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    el.style.display = 'none';
    document.body.appendChild(el);
    el.addEventListener('change', function () {
      const file = el.files && el.files[0];
      el.value = '';
      if (file) handleRosterFile(file);
    });
  }
  el.click();
}

async function handleRosterFile(file) {
  const name = String(file.name || '');
  const lower = name.toLowerCase();
  try {
    const buf = await file.arrayBuffer();
    const head = new Uint8Array(buf.slice(0, 8));
    const isOldExcel = head.length >= 4 && head[0] === 0xD0 && head[1] === 0xCF && head[2] === 0x11 && head[3] === 0xE0;
    if (isOldExcel) { toast(t('xlsOld')); return; }
    let grid;
    if (lower.endsWith('.csv') || lower.endsWith('.txt')) {
      grid = parseCsvText(readAsText(new Uint8Array(buf)));
    } else if (lower.endsWith('.xls')) {
      const start = readAsText(new Uint8Array(buf).subarray(0, 200)).trim().toLowerCase();
      grid = start.indexOf('<') === 0 ? parseHtmlTable(readAsText(new Uint8Array(buf))) : parseCsvText(readAsText(new Uint8Array(buf)));
    } else {
      grid = await parseXlsxBuffer(buf);
    }
    const cols = columnCandidates(grid);
    if (!cols.length) { toast(t('fileEmpty')); return; }
    ui.sheetData = { fileName: name, grid: grid, cols: cols, col: cols[0].index };
    openSheet('import');
  } catch (e) {
    toast(e && e.message === 'no-inflate' ? t('xlsxNoSupport') : t('badFile'));
  }
}

function importHtml() {
  const d = ui.sheetData;
  if (!d) return '';
  const col = d.cols.filter(function (c) { return c.index === d.col; })[0] || d.cols[0];
  const values = columnValues(d.grid, col.index);
  const count = values.length;
  const options = d.cols.map(function (c) {
    return '<option value="' + c.index + '"' + (c.index === col.index ? ' selected' : '') + '>' +
      esc(t('columnWord') + ' ' + colName(c.index + 1)) + ' — ' + esc(c.samples.join(', ')) + '</option>';
  }).join('');
  const preview = values.slice(0, 100).map(function (v, i) {
    return '<li><span class="idx">' + (i + 1) + '</span> <span class="nm">' + esc(v) + '</span></li>';
  }).join('');
  return '<div class="sheet-inner">' +
    '<div class="sheet-head"><h2 id="sheet-title">' + esc(t('importTitle')) + '</h2>' +
      '<button class="btn-quiet" data-close-sheet>' + esc(t('close')) + '</button></div>' +
    '<p class="muted small" style="margin:0 0 8px">' + esc(d.fileName) + '</p>' +
    '<div class="notice ' + (count ? 'ok' : 'err') + '"><b>' + (count
      ? count + ' ' + esc(t(count === 1 ? 'oneNameFound' : 'namesFound'))
      : esc(t('noNamesFound'))) + '</b></div>' +
    (d.cols.length > 1
      ? '<label class="field"><span>' + esc(t('columnLabel')) + '</span><select data-import-col>' + options + '</select></label>'
      : '') +
    (count ? '<ol class="import-list">' + preview + '</ol>' : '') +
    '<div class="footer-actions">' +
      '<button data-cancel-sheet>' + esc(t('cancel')) + '</button>' +
      '<button class="btn-primary" data-import-add' + (count ? '' : ' disabled') + '>' +
        esc(t('addThese')) + ' ' + count + '</button>' +
    '</div>' +
    '</div>';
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
  cls.students.filter(function (s) { return !s.unassigned; }).forEach(function (s, i) {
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
    cls.students.filter(function (s) { return !s.unassigned; }).forEach(function (s, i) {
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
  const named = cls.students.filter(function (s) { return !s.unassigned; });
  const nums = named.filter(function (s) { return typeof s.mark === 'number' && isFinite(s.mark); });
  const sum = nums.reduce(function (a, s) { return a + s.mark; }, 0);
  const avg = nums.length ? Math.round((sum / nums.length) * 10) / 10 : null;
  const pass = nums.filter(function (s) { return s.mark >= cls.max / 2; }).length;
  const weakest = nums.slice().sort(function (a, b) { return a.mark - b.mark; }).slice(0, 3);
  return {
    avg: avg,
    pass: pass,
    total: named.length,
    marked: nums.length,
    absent: named.filter(function (s) { return s.mark === ABSENT; }).length,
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
let micMode = 'marks';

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
  const named = cls.students.filter(function (x) { return !x.unassigned; });
  const rows = cls.students.map(function (s, i) {
    const absent = s.mark === ABSENT;
    let nameCell = esc(s.name);
    if (s.unassigned) {
      const opts = ['<option value="">' + esc(t('matchName')) + '…</option>'].concat(
        named.map(function (x) {
          return '<option value="' + esc(x.id) + '">' + esc(x.name) + '</option>';
        })
      ).join('');
      nameCell = '<span class="loose-name">' + esc(s.name) + '</span>' +
        '<span class="badge">' + esc(t('notMatched')) + '</span>' +
        '<select class="assign" data-assign="' + esc(s.id) + '" aria-label="' + esc(t('matchName')) + '">' + opts + '</select>';
    }
    return '<tr class="' + (absent ? 'is-absent' : '') + (s.unassigned ? ' is-loose' : '') + '">' +
      '<td class="idx">' + (i + 1) + '</td>' +
      '<td class="name">' + nameCell + '</td>' +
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

    '<div class="card" id="roster-card">' +
      '<div class="row spread" style="margin-bottom:6px">' +
        '<h3>' + esc(t('rosterTitle')) + ' (' + cls.students.length + ')</h3>' +
        '<button class="btn-quiet" data-names>' + esc(t('namesTitle')) + '</button>' +
      '</div>' +
      '<p class="muted small" style="margin:0 0 8px">' + esc(t('rosterHint')) + '</p>' +
      '<textarea id="roster-text" placeholder="خالد بناني&#10;سلمى العلمي"></textarea>' +
      '<div class="row" style="gap:8px;margin-top:8px">' +
        '<button class="btn-primary" data-add-names style="flex:1">' + esc(t('addNamesShort')) + '</button>' +
        '<button data-dictate-names style="flex:1">' + esc(t('dictateNames')) + '</button>' +
      '</div>' +
      '<button class="file-btn" data-pick-file>' + esc(t('fromFile')) + '</button>' +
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
  else if (ui.sheet === 'import') sh.innerHTML = importHtml();
  else sh.innerHTML = '';
  sh.scrollTop = 0;
}

function rowPickedName(cls, r) {
  const st = r.studentId ? cls.students.filter(function (x) { return x.id === r.studentId; })[0] : null;
  return st ? st.name : '';
}

function confirmHtml() {
  const cls = activeClass();
  if (!cls || !ui.sheetData) return '';
  const rows = ui.sheetData.rows;
  const tooBig = rows.some(function (r) { return !r.absent && typeof r.value === 'number' && r.value > cls.max; });
  const body = rows.map(function (r, i) {
    const picked = rowPickedName(cls, r);
    const shown = (r.cands || []).filter(function (c) {
      return c.score >= 35 || c.id === r.studentId;
    }).slice(0, 3);
    const chips = shown.map(function (c) {
      const on = r.studentId === c.id;
      return '<button class="pick' + (on ? ' on' : '') + '" data-pick="' + i + '" data-pick-id="' + esc(c.id) + '"' +
        ' aria-pressed="' + on + '">' + esc(c.name) + (on ? ' ✓' : '') + '</button>';
    }).join('');
    const keep = r.studentId ? '' :
      '<button class="pick keep on" data-pick="' + i + '" data-pick-id="__none" aria-pressed="true">' + esc(t('keepAsTyped')) + '</button>';
    const options = ['<option value="__none"' + (r.studentId ? '' : ' selected') + '>' + esc(t('keepAsTyped')) + '</option>']
      .concat(cls.students.filter(function (x) { return !x.unassigned; }).map(function (x) {
        return '<option value="' + esc(x.id) + '"' + (r.studentId === x.id ? ' selected' : '') + '>' + esc(x.name) + '</option>';
      })).join('');
    return '<div class="parse-row' + (picked ? '' : ' loose-row') + '">' +
      '<div class="spoken">' + esc(t('spokenWas')) + ': ' + esc(r.spoken || (r.absent ? t('absentCol') : '—')) + '</div>' +
      (picked ? '<div class="picked">' + esc(picked) + '</div>'
        : (r.ask && (r.cands || []).length ? '<div class="ask">' + esc(t('pickRight')) + '</div>' : '')) +
      '<div class="pick-row">' + chips + keep +
        '<button class="pick more" data-more="' + i + '">' + esc(t('moreNames')) + '</button>' +
      '</div>' +
      '<select class="more-list" data-row-name="' + i + '" aria-label="' + esc(t('matchName')) + '" hidden>' + options + '</select>' +
      '<div class="line">' +
        '<input type="number" inputmode="decimal" step="0.5" min="0" max="' + cls.max + '" data-row-mark="' + i + '"' +
          ' value="' + (r.absent || r.value == null ? '' : r.value) + '" aria-label="' + esc(t('markCol')) + '"' +
          (r.absent ? ' disabled' : '') + '>' +
        '<button class="toggle-abs" data-row-abs="' + i + '" aria-pressed="' + r.absent + '">' + esc(t('absentShort')) + '</button>' +
        '<button class="del" data-row-del="' + i + '" aria-label="' + esc(t('rowDelete')) + '">×</button>' +
      '</div>' +
      '</div>';
  }).join('');

  return '<div class="sheet-inner">' +
    '<div class="sheet-head"><h2 id="sheet-title">' + esc(t('confirmTitle')) + '</h2>' +
      '<button class="btn-quiet" data-close-sheet>' + esc(t('close')) + '</button></div>' +
    (tooBig ? '<div class="notice">' + esc(t('useScale20')) +
      ' <button class="btn-quiet" data-max20>' + esc(t('switchTo20')) + '</button></div>' : '') +
    (rows.length ? body : '<p class="muted">' + esc(t('nothingToApply')) + '</p>') +
    (rows.some(function (r) { return !r.absent && (r.value == null || !isFinite(r.value)); })
      ? '<p class="muted small center" style="margin-top:10px">' + esc(t('skipNoMark')) + '</p>' : '') +
    '<div class="footer-actions">' +
      '<button data-cancel-sheet>' + esc(t('cancel')) + '</button>' +
      '<button class="btn-primary" data-confirm' + (rows.length ? '' : ' disabled') + '>' + esc(t('confirm')) + '</button>' +
    '</div>' +
    '</div>';
}

function namesHtml() {
  const cls = activeClass();
  if (!cls) return '';
  const list = cls.students.map(function (s, i) {
    return '<li style="margin-bottom:8px" class="row spread"><span class="grow">' + (i + 1) + '. ' + esc(s.name) +
      (s.unassigned ? ' <span class="badge">' + esc(t('notMatched')) + '</span>' : '') + '</span>' +
      '<button class="btn-quiet" data-del-student="' + s.id + '" aria-label="' + esc(t('rowDelete')) + '">×</button></li>';
  }).join('');
  return '<div class="sheet-inner">' +
    '<div class="sheet-head"><h2 id="sheet-title">' + esc(t('namesTitle')) + '</h2>' +
      '<button class="btn-quiet" data-close-sheet>' + esc(t('close')) + '</button></div>' +
    '<p class="muted small">' + esc(t('rosterHint')) + '</p>' +
    '<textarea id="names-text" placeholder="خالد بناني&#10;سلمى العلمي"></textarea>' +
    '<div class="row" style="gap:8px;margin-top:8px">' +
      '<button class="btn-primary" data-add-names style="flex:1">' + esc(t('addNames')) + '</button>' +
      '<button data-dictate-names style="flex:1">' + esc(t('dictateNames')) + '</button>' +
    '</div>' +
    '<button class="file-btn" data-pick-file>' + esc(t('fromFile')) + '</button>' +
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
    cls.students.filter(function (s) { return !s.unassigned; }).forEach(function (s, i) {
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
    cls.students.filter(function (s) { return !s.unassigned; }).forEach(function (s, i) {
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

function showPlainText(select, scope) {
  const ta = document.getElementById('copy-fallback');
  const block = document.getElementById('plain-block');
  if (!ta || !block) return;
  ta.value = tsvText(sheetRows(scope || exportScope));
  block.classList.add('show');
  if (select !== false) {
    try {
      ta.focus();
      ta.select();
      ta.setSelectionRange(0, ta.value.length);
    } catch (e) { /* selection is a convenience, not a requirement */ }
  }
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
  if (!ok) {
    showPlainText(true, scope);
    try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
  }
  if (ok) {
    setExportStatus('Copied ' + count + ' ' + t(count === 1 ? 'rowOne' : 'rowsCount') + '. Paste into Excel, Google Sheets or WhatsApp.', 'ok', false);
  } else {
    setExportStatus(t('copyBlocked'), 'info', false);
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

function unmatchedCount(scope) {
  return exportClasses(scope).reduce(function (n, cls) {
    return n + cls.students.filter(function (s) { return s.unassigned; }).length;
  }, 0);
}

function exportHtml() {
  const cls = activeClass();
  if (!cls) return '';
  if (!cls.students.length) {
    return '<div class="sheet-inner">' +
      '<div class="sheet-head"><h2 id="sheet-title">' + esc(t('exportTitle')) + '</h2>' +
        '<button class="btn-quiet" data-close-sheet>' + esc(t('close')) + '</button></div>' +
      '<p class="muted">' + esc(t('noNamesExport')) + '</p>' +
      '<textarea id="roster-sheet-text" placeholder="خالد بناني&#10;سلمى العلمي"></textarea>' +
      '<div class="row" style="gap:8px;margin-top:8px">' +
        '<button class="btn-primary" data-add-names style="flex:1">' + esc(t('addNamesShort')) + '</button>' +
        '<button data-dictate-names style="flex:1">' + esc(t('dictateNames')) + '</button>' +
      '</div>' +
      '<button class="file-btn" data-pick-file>' + esc(t('fromFile')) + '</button>' +
      '</div>';
  }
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
    (unmatchedCount(exportScope)
      ? '<p class="muted small" style="margin:8px 0 0">' + unmatchedCount(exportScope) + ' ' + esc(t('leftOut')) + '</p>'
      : '') +
    '<div class="sheet-actions">' +
      '<button class="btn-primary" data-copy-sheet' + (count ? '' : ' disabled') + '>' + esc(t('copyBtn')) + '</button>' +
      '<button data-share-sheet' + (count ? '' : ' disabled') + '>' + esc(t('shareBtn')) + '</button>' +
    '</div>' +
    '<div id="export-status" role="status" class="export-status' + (error ? ' notice err' : '') + '">' +
      (error ? '<div>' + esc(error) + '</div><button class="btn-quiet" data-export-retry>Retry</button>' : '') + '</div>' +
    '<button class="plain-btn" data-plain-text>' + esc(t('plainTextBtn')) + '</button>' +
    '<div id="plain-block" class="plain-block">' +
      '<button class="btn-select-all btn-primary" data-select-all>' + esc(t('selectAll')) + '</button>' +
      '<textarea id="copy-fallback" class="copy-fallback" readonly spellcheck="false" aria-label="' + esc(t('plainTextBtn')) + '"></textarea>' +
      '<p class="muted small" style="margin:8px 0 0">' + esc(t('plainHint')) + '</p>' +
    '</div>' +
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

/* Adds names in the order given, skipping ones already in the class. */
function addStudentNames(names) {
  const cls = activeClass();
  if (!cls) return 0;
  const seen = {};
  cls.students.forEach(function (s) { seen[normBase(s.name)] = true; });
  let added = 0;
  (names || []).forEach(function (raw) {
    const name = String(raw == null ? '' : raw).replace(/\s+/g, ' ').trim();
    if (!name) return;
    if (/^[\d\s.,]+$/.test(name)) return;
    const key = normBase(name);
    if (!key || seen[key]) return;
    seen[key] = true;
    cls.students.push({ id: uid(), name: name, mark: null });
    added++;
  });
  if (added) save();
  return added;
}

function splitRosterText(text) {
  return String(text || '')
    .replace(/\s+\u0648\s+/g, '\n')
    .split(/[\r\n,;\u060C\u061B\t]+/)
    .map(function (line) {
      const raw = String(line || '').replace(/^\s*\d+\s*[.)\-\u2013]\s*/, '');
      const cells = raw.split(/\t/).map(function (c) { return c.trim(); }).filter(Boolean);
      return (cells[0] || raw).replace(/\s+/g, ' ').trim();
    })
    .filter(Boolean);
}

function addNamesFromText(text) {
  return addStudentNames(splitRosterText(text));
}

function assignLoose(select) {
  const cls = activeClass();
  if (!cls) return;
  const looseId = select.getAttribute('data-assign');
  const targetId = select.value;
  if (!targetId) return;
  const loose = cls.students.filter(function (x) { return x.id === looseId; })[0];
  const target = cls.students.filter(function (x) { return x.id === targetId; })[0];
  if (!loose || !target) return;
  pushHistory(cls);
  target.mark = loose.mark;
  target.unassigned = false;
  cls.students = cls.students.filter(function (x) { return x.id !== looseId; });
  save();
  render();
  toast(t('matchName') + ' ' + target.name);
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
      return { spoken: it.spoken, studentId: m.id, cands: m.cands, ask: !!m.ask, value: it.value, absent: it.absent };
    })
  };
  openSheet('confirm');
}

function applyPending() {
  const cls = activeClass();
  if (!cls || !ui.sheetData) return;
  const rows = ui.sheetData.rows.filter(function (r) {
    return r.absent || (typeof r.value === 'number' && isFinite(r.value));
  });
  if (!rows.length) { toast(t('nothingToApply')); return; }
  pushHistory(cls);
  let n = 0;
  let loose = 0;
  rows.forEach(function (r) {
    const mark = r.absent ? ABSENT : Number(r.value);
    if (r.studentId) {
      const st = cls.students.filter(function (x) { return x.id === r.studentId; })[0];
      if (!st) return;
      st.mark = mark;
      st.unassigned = false;
      n++;
      return;
    }
    const typed = String(r.spoken || '').trim();
    cls.students.push({
      id: uid(),
      name: typed || (t('nameCol') + ' ' + (n + 1)),
      mark: mark,
      unassigned: true
    });
    n++;
    loose++;
  });
  save();
  finalText = '';
  closeSheet();
  render();
  toast(t(n === 1 ? 'rowSaved' : 'rowsSaved').replace(/^/, n + ' ') +
    (loose ? ' · ' + loose + ' ' + t('savedUnmatched') : ''));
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

function startMic(mode) {
  if (!activeClass()) return;
  micMode = mode === 'names' ? 'names' : 'marks';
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
    finalText = '';
    if (!said) return;
    if (micMode === 'names') {
      const n = addNamesFromText(said);
      render();
      toast(n ? n + ' ' + t('studentsCount') : t('noStudents'));
      return;
    }
    openConfirmFromText(said);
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
    const ta = document.getElementById('roster-sheet-text') ||
      document.getElementById('names-text') ||
      document.getElementById('roster-text');
    const n = addNamesFromText(ta ? ta.value : '');
    if (ta) ta.value = '';
    if (ui.sheet === 'export' && cls) prepareExports(cls);
    render();
    toast(n ? n + ' ' + t('studentsCount') : t('noStudents'));
    return;
  }
  if (el.hasAttribute('data-dictate-names')) { startMic('names'); return; }
  if (el.hasAttribute('data-pick-file')) { pickFile(); return; }
  if (el.hasAttribute('data-import-add')) {
    const d = ui.sheetData;
    if (!d) return;
    const col = d.cols.filter(function (c) { return c.index === d.col; })[0] || d.cols[0];
    const values = columnValues(d.grid, col.index);
    const from = ui.sheetBefore;
    const n = addStudentNames(values);
    ui.sheetData = null;
    ui.sheetBefore = null;
    if (from === 'export' && cls) {
      prepareExports(cls);
      openSheet('export');
    } else {
      closeSheet();
    }
    render();
    toast(n ? n + ' ' + t('studentsCount') : t('noStudents'));
    return;
  }
  if (el.hasAttribute('data-pick')) {
    if (!ui.sheetData) return;
    const i = Number(el.getAttribute('data-pick'));
    const r = ui.sheetData.rows[i];
    if (!r) return;
    const id = el.getAttribute('data-pick-id');
    r.studentId = id === '__none' ? null : id;
    renderSheet();
    return;
  }
  if (el.hasAttribute('data-more')) {
    const i = Number(el.getAttribute('data-more'));
    const sel = document.querySelector('select[data-row-name="' + i + '"]');
    if (sel) { sel.hidden = false; sel.focus(); }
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
  if (el.hasAttribute('data-plain-text')) { showPlainText(true, exportScope); return; }
  if (el.hasAttribute('data-select-all')) { showPlainText(true, exportScope); return; }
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
    }
  }
});

document.addEventListener('change', function (e) {
  const importCol = e.target.closest('[data-import-col]');
  if (importCol && ui.sheetData && ui.sheet === 'import') {
    ui.sheetData.col = Number(importCol.value);
    renderSheet();
    return;
  }
  const assignSel = e.target.closest('[data-assign]');
  if (assignSel) { assignLoose(assignSel); return; }
  const sel = e.target.closest('[data-row-name]');
  if (sel && ui.sheetData) {
    const i = Number(sel.getAttribute('data-row-name'));
    const r = ui.sheetData.rows[i];
    if (r) {
      r.studentId = sel.value && sel.value !== '__none' ? sel.value : null;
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
  const noSW = !!document.querySelector('meta[name="no-sw"]');
  if (noSW && 'serviceWorker' in navigator) {
    // This copy must never be served from a worker or a stale cache: drop any
    // registration from a parent folder that would cover this page.
    navigator.serviceWorker.getRegistrations().then(function (regs) {
      regs.forEach(function (r) {
        const scopePath = new URL(r.scope).pathname;
        if (scopePath !== location.pathname && location.pathname.indexOf(scopePath) === 0) {
          r.unregister().catch(function () { /* nothing else to do */ });
        }
      });
    }).catch(function () { /* no worker support, nothing to clear */ });
  }
  if (!noSW && 'serviceWorker' in navigator && location.protocol !== 'file:') {
    navigator.serviceWorker.register('./sw.js').catch(function () { /* offline mode unavailable */ });
  }
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
else init();
