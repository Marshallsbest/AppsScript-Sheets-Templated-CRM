'use strict';
/**
 * Test harness: in-memory mocks of the Apps Script services the
 * library and bound scripts reference, plus a vm loader that
 * evaluates the real source files against those mocks.
 *
 * Mock scope (what is modelled, and how faithfully):
 * - SpreadsheetApp: spreadsheets/sheets/ranges over a 2-D grid.
 *   Values and formulas are stored separately (a string starting
 *   with '=' is a formula; getValue() of a formula cell is ''
 *   because nothing is calculated — IMPORTRANGE spill and status
 *   formulas are asserted as formula text, never as results).
 *   getLastRow/getLastColumn scan for non-empty cells. Column
 *   insert/delete-row/delete-cells shift the grid. Formatting,
 *   checkboxes, data validation and filters are recorded as
 *   metadata, not rendered. insertCheckboxes does not write FALSE
 *   into empty cells (real Sheets does); this keeps getLastRow
 *   meaningful for the 999-row checkbox preparation.
 * - DriveApp: files by ID with text content; makeCopy deep-clones
 *   a registered spreadsheet under a fresh ID (bound script and
 *   library pin travelling with a copy is not modelled).
 * - GmailApp: alias list + recorded sends. CalendarApp: event
 *   list, getEventsForDay by overlap, recorded creates. Tasks
 *   advanced service: recorded inserts, optional failure.
 * - HtmlService / Ui: dialogue, sidebar, menu, alert, prompt and
 *   toast calls recorded; prompt answers are queued by the test.
 *   HTML itself is not rendered and dialogue client JS is not run.
 * - Session, Utilities.formatDate (yyyy-MM-dd style tokens),
 *   PropertiesService (script properties), LockService, Logger,
 *   ScriptApp triggers.
 */
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const ROOT = path.join(__dirname, '..', '..');

/** Deep-copy a vm-realm value into a plain local object/array. */
function plain(value) {
  return value === undefined ? undefined
    : JSON.parse(JSON.stringify(value));
}

function colToLetters(col) {
  let s = '';
  while (col > 0) {
    const m = (col - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    col = Math.floor((col - 1) / 26);
  }
  return s;
}
function parseA1(ref) {
  const m = String(ref).trim().toUpperCase()
    .match(/^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/);
  if (!m) throw new Error('Bad A1 reference: ' + ref);
  const col = (letters) => letters.split('')
    .reduce((n, ch) => n * 26 + (ch.charCodeAt(0) - 64), 0);
  const row = parseInt(m[2], 10);
  const c = col(m[1]);
  return {
    row, col: c,
    numRows: m[4] ? parseInt(m[4], 10) - row + 1 : 1,
    numCols: m[3] ? col(m[3]) - c + 1 : 1,
  };
}

class MockRange {
  constructor(sheet, row, col, numRows, numCols) {
    this.sheet = sheet;
    this.row = row; this.col = col;
    this.numRows = numRows || 1; this.numCols = numCols || 1;
  }
  getSheet() { return this.sheet; }
  getRow() { return this.row; }
  getColumn() { return this.col; }
  getNumRows() { return this.numRows; }
  getNumColumns() { return this.numCols; }
  getA1Notation() {
    const a = colToLetters(this.col) + this.row;
    return (this.numRows === 1 && this.numCols === 1) ? a
      : a + ':' + colToLetters(this.col + this.numCols - 1) +
        (this.row + this.numRows - 1);
  }
  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const row = [];
      for (let c = 0; c < this.numCols; c++) {
        row.push(this.sheet._valueAt(this.row + r, this.col + c));
      }
      out.push(row);
    }
    return out;
  }
  getValue() { return this.sheet._valueAt(this.row, this.col); }
  getFormula() { return this.sheet._formulaAt(this.row, this.col); }
  getFormulas() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const row = [];
      for (let c = 0; c < this.numCols; c++) {
        row.push(this.sheet._formulaAt(this.row + r, this.col + c));
      }
      out.push(row);
    }
    return out;
  }
  setValue(value) {
    this.sheet._setCell(this.row, this.col, value);
    return this;
  }
  setValues(values) {
    if (values.length !== this.numRows ||
        values.some((r) => r.length !== this.numCols)) {
      throw new Error('setValues dimension mismatch for ' +
        this.getA1Notation() + ' on ' + this.sheet.getName() +
        ': range is ' + this.numRows + 'x' + this.numCols +
        ', values are ' + values.length + 'x' +
        (values[0] ? values[0].length : 0));
    }
    values.forEach((row, r) => row.forEach((v, c) =>
      this.sheet._setCell(this.row + r, this.col + c, v)));
    return this;
  }
  setFormula(formula) {
    this.sheet._setFormula(this.row, this.col, formula);
    return this;
  }
  clearContent() {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._setCell(this.row + r, this.col + c, '');
      }
    }
    return this;
  }
  clearDataValidations() {
    this._eachMeta((m) => { delete m.validation; });
    return this;
  }
  deleteCells(dimension) {
    if (dimension !== 'ROWS') {
      throw new Error('Mock deleteCells only supports ROWS');
    }
    for (let c = 0; c < this.numCols; c++) {
      const col = this.col + c;
      const last = Math.max(this.sheet.getLastRow(),
        this.row + this.numRows);
      for (let r = this.row; r <= last; r++) {
        const src = r + this.numRows;
        this.sheet._setCell(r, col, this.sheet._valueAt(src, col));
        const f = this.sheet._formulaAt(src, col);
        if (f) this.sheet._setFormula(r, col, f);
      }
    }
    return this;
  }
  insertCheckboxes() {
    this._eachMeta((m) => { m.checkboxes = true; });
    return this;
  }
  createFilter() {
    const filter = new MockFilter(this.sheet, this);
    this.sheet._filter = filter;
    return filter;
  }
  _eachMeta(fn) {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        fn(this.sheet._metaAt(this.row + r, this.col + c));
      }
    }
  }
  _meta(key, value) {
    this._eachMeta((m) => { m[key] = value; });
    return this;
  }
  _metaGrid(key) {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const row = [];
      for (let c = 0; c < this.numCols; c++) {
        row.push(this.sheet.metaAt(this.row + r, this.col + c)[key]);
      }
      out.push(row);
    }
    return out;
  }
  _setMetaGrid(key, grid) {
    grid.forEach((row, r) => row.forEach((v, c) => {
      if (v !== undefined) {
        this.sheet._metaAt(this.row + r, this.col + c)[key] = v;
      }
    }));
    return this;
  }
  getFontWeights() { return this._metaGrid('fontWeight'); }
  setFontWeights(g) { return this._setMetaGrid('fontWeight', g); }
  getFontSizes() { return this._metaGrid('fontSize'); }
  setFontSizes(g) { return this._setMetaGrid('fontSize', g); }
  getFontFamilies() { return this._metaGrid('fontFamily'); }
  setFontFamilies(g) { return this._setMetaGrid('fontFamily', g); }
  getBackgrounds() { return this._metaGrid('background'); }
  setBackgrounds(g) { return this._setMetaGrid('background', g); }
  getNumberFormats() { return this._metaGrid('numberFormat'); }
  setNumberFormats(g) { return this._setMetaGrid('numberFormat', g); }
  getWraps() { return this._metaGrid('wrap'); }
  setWraps(g) { return this._setMetaGrid('wrap', g); }
  getHorizontalAlignments() { return this._metaGrid('hAlign'); }
  setHorizontalAlignments(g) { return this._setMetaGrid('hAlign', g); }
  setFontWeight(v) { return this._meta('fontWeight', v); }
  setFontSize(v) { return this._meta('fontSize', v); }
  setFontFamily(v) { return this._meta('fontFamily', v); }
  setBackground(v) { return this._meta('background', v); }
  setBorder(...args) { return this._meta('border', args); }
  setDataValidation(v) { return this._meta('validation', v); }
  setNumberFormat(v) { return this._meta('numberFormat', v); }
  setHorizontalAlignment(v) { return this._meta('hAlign', v); }
  setVerticalAlignment(v) { return this._meta('vAlign', v); }
  getFontSize() {
    return this.sheet.metaAt(this.row, this.col).fontSize || 10;
  }
  merge() {
    this.sheet.merged = this.sheet.merged || [];
    this.sheet.merged.push([this.row, this.col,
      this.numRows, this.numCols]);
    return this;
  }
  breakApart() {
    if (this.sheet.merged) {
      this.sheet.merged = this.sheet.merged.filter((m) =>
        !(m[0] === this.row && m[1] === this.col));
    }
    return this;
  }
  setWrap(v) { return this._meta('wrap', v); }
  setRichTextValue(v) {
    this.sheet._setCell(this.row, this.col, v.text);
    this._meta('richText', v);
    return this._meta('linkUrl', v.linkUrl);
  }
}

class MockFilter {
  constructor(sheet, range) {
    this.sheet = sheet; this.range = range; this.criteria = {};
  }
  setColumnFilterCriteria(col, criteria) {
    this.criteria[col] = criteria;
    return this;
  }
  remove() {
    if (this.sheet._filter === this) this.sheet._filter = null;
  }
}

class MockSheet {
  constructor(name) {
    this.name = name;
    this.values = [];    // [row-1][col-1]
    this.formulas = [];  // [row-1][col-1]
    this.meta = new Map(); // "row,col" -> formatting record
    this.maxColumns = 26;
    this.maxRows = 1000;
    this.hidden = false;
    this.frozenRows = 0;
    this.frozenColumns = 0;
    this.columnWidths = {};
    this._filter = null;
  }
  getName() { return this.name; }
  setName(name) { this.name = name; return this; }
  getSheetId() { return this.sheetId || 0; }
  _valueAt(row, col) {
    const r = this.values[row - 1];
    const v = r ? r[col - 1] : undefined;
    return v === undefined || v === null ? '' : v;
  }
  _formulaAt(row, col) {
    const r = this.formulas[row - 1];
    return (r && r[col - 1]) || '';
  }
  _setCell(row, col, value) {
    if (typeof value === 'string' && value.length > 1 &&
        value.charAt(0) === '=') {
      this._setFormula(row, col, value);
      return;
    }
    this._ensureGrid(row, col);
    this.values[row - 1][col - 1] = value;
    if (this.formulas[row - 1]) this.formulas[row - 1][col - 1] = '';
    if (col > this.maxColumns) this.maxColumns = col;
    if (row > this.maxRows) this.maxRows = row;
  }
  _setFormula(row, col, formula) {
    this._ensureGrid(row, col);
    this.formulas[row - 1][col - 1] = formula;
    this.values[row - 1][col - 1] = '';
    if (col > this.maxColumns) this.maxColumns = col;
  }
  _ensureGrid(row, col) {
    while (this.values.length < row) this.values.push([]);
    while (this.formulas.length < row) this.formulas.push([]);
  }
  _metaAt(row, col) {
    const key = row + ',' + col;
    if (!this.meta.has(key)) this.meta.set(key, {});
    return this.meta.get(key);
  }
  metaAt(row, col) { return this.meta.get(row + ',' + col) || {}; }
  getRange(a, b, c, d) {
    if (typeof a === 'string') {
      const p = parseA1(a);
      return new MockRange(this, p.row, p.col, p.numRows, p.numCols);
    }
    return new MockRange(this, a, b, c || 1, d || 1);
  }
  getDataRange() {
    return new MockRange(this, 1, 1,
      Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1));
  }
  getLastRow() {
    let last = 0;
    const scan = (grid) => grid.forEach((row, i) => {
      if (row && row.some((v) => v !== '' && v !== undefined &&
          v !== null)) last = Math.max(last, i + 1);
    });
    scan(this.values); scan(this.formulas);
    return last;
  }
  getLastColumn() {
    let last = 0;
    const scan = (grid) => grid.forEach((row) => {
      if (!row) return;
      row.forEach((v, i) => {
        if (v !== '' && v !== undefined && v !== null) {
          last = Math.max(last, i + 1);
        }
      });
    });
    scan(this.values); scan(this.formulas);
    return last;
  }
  getMaxColumns() { return this.maxColumns; }
  getMaxRows() { return this.maxRows; }
  appendRow(row) {
    const at = this.getLastRow() + 1;
    this.getRange(at, 1, 1, row.length).setValues([row]);
    return this;
  }
  deleteRows(row, count) {
    this.values.splice(row - 1, count);
    this.formulas.splice(row - 1, count);
    this.maxRows -= count;
    return this;
  }
  deleteColumns(col, count) {
    this.values.forEach((r) => { if (r) r.splice(col - 1, count); });
    this.formulas.forEach((r) => { if (r) r.splice(col - 1, count); });
    this.maxColumns -= count;
    return this;
  }
  deleteRow(row) {
    this.values.splice(row - 1, 1);
    this.formulas.splice(row - 1, 1);
    this._shiftMeta((r, c) => r > row ? [r - 1, c] : (r === row ? null : [r, c]));
    return this;
  }
  insertRowsBefore(row, n) {
    for (let i = 0; i < n; i++) {
      this.values.splice(row - 1, 0, []);
      this.formulas.splice(row - 1, 0, []);
    }
    this._shiftMeta((r, c) => [r >= row ? r + n : r, c]);
    this.maxRows += n;
    return this;
  }
  insertRowsAfter(row, n) {
    for (let i = 0; i < n; i++) {
      this.values.splice(row, 0, []);
      this.formulas.splice(row, 0, []);
    }
    this._shiftMeta((r, c) => [r > row ? r + n : r, c]);
    this.maxRows += n;
    return this;
  }
  insertColumnsBefore(col, n) {
    this._shiftColumns(col, n);
    this.maxColumns += n;
    return this;
  }
  insertColumnsAfter(col, n) {
    this._shiftColumns(col + 1, n);
    this.maxColumns += n;
    return this;
  }
  _shiftColumns(fromCol, n) {
    [this.values, this.formulas].forEach((grid) => {
      grid.forEach((row) => {
        if (!row) return;
        for (let i = 0; i < n; i++) row.splice(fromCol - 1, 0, '');
      });
    });
    this._shiftMeta((r, c) => [r, c >= fromCol ? c + n : c]);
  }
  _shiftMeta(fn) {
    const next = new Map();
    this.meta.forEach((m, key) => {
      const [r, c] = key.split(',').map(Number);
      const to = fn(r, c);
      if (to) next.set(to[0] + ',' + to[1], m);
    });
    this.meta = next;
  }
  clear() {
    this.values = []; this.formulas = []; this.meta = new Map();
    this._filter = null;
    return this;
  }
  hideSheet() {
    // Real Sheets refuses to hide the active sheet or the only
    // visible sheet; modelling that caught the v23 claim bug
    // (guide hidden before other sheets were exposed).
    const ss = this.spreadsheet;
    if (ss) {
      const othersVisible = ss.sheets.some(
        (sh) => sh !== this && !sh.hidden);
      if (!othersVisible) {
        throw new Error("You can't hide the only visible sheet");
      }
      if (ss.activeSheet === this) {
        throw new Error("You can't hide the active sheet");
      }
    }
    this.hidden = true; return this;
  }
  activate() {
    this.activated = true;
    if (this.spreadsheet) this.spreadsheet.activeSheet = this;
    return this;
  }
  showSheet() { this.hidden = false; return this; }
  isSheetHidden() { return this.hidden; }
  setFrozenRows(n) { this.frozenRows = n; return this; }
  getFrozenRows() { return this.frozenRows || 0; }
  getFrozenColumns() { return this.frozenColumns || 0; }
  setHiddenGridlines(v) { this.hiddenGridlines = v; return this; }
  setFrozenColumns(n) { this.frozenColumns = n; return this; }
  setColumnWidth(col, width) { this.columnWidths[col] = width; return this; }
  getFilter() { return this._filter; }
  clone() {
    const copy = new MockSheet(this.name);
    copy.values = this.values.map((r) => (r || []).slice());
    copy.formulas = this.formulas.map((r) => (r || []).slice());
    copy.maxColumns = this.maxColumns;
    copy.maxRows = this.maxRows;
    copy.hidden = this.hidden;
    return copy;
  }
}

class MockSpreadsheet {
  constructor(env, id, name) {
    this.env = env; this.id = id; this.name = name || id;
    this.sheets = [];
    this.toasts = [];
  }
  getId() { return this.id; }
  getName() { return this.name; }
  getSheetId() { return this.sheetId || 0; }
  getUrl() { return 'https://docs.google.com/spreadsheets/d/' + this.id; }
  getSheetByName(name) {
    return this.sheets.find((s) => s.name === name) || null;
  }
  insertSheet(name, index) {
    if (this.getSheetByName(name)) {
      throw new Error('Sheet already exists: ' + name);
    }
    const sheet = new MockSheet(name);
    sheet.spreadsheet = this;
    sheet.sheetId = 1000 + this.sheets.length;
    if (index == null) this.sheets.push(sheet);
    else this.sheets.splice(index, 0, sheet);
    return sheet;
  }
  deleteSheet(sheet) {
    if (this.sheets.length <= 1) {
      throw new Error("You can't delete the only sheet");
    }
    this.sheets = this.sheets.filter((s) => s !== sheet);
    if (this.activeSheet === sheet) {
      this.activeSheet = this.sheets[0] || null;
    }
  }
  setActiveSheet(sheet) { this.activeSheet = sheet; return sheet; }
  moveActiveSheet(index) {
    const sheet = this.activeSheet;
    if (!sheet) return;
    this.sheets = this.sheets.filter((s) => s !== sheet);
    this.sheets.splice(index, 0, sheet);
  }
  getSheets() { return this.sheets.slice(); }
  getActiveSheet() { return this.activeSheet || null; }
  toast(message, title, seconds) {
    this.toasts.push({ message, title, seconds });
  }
  clone(env, id, name) {
    const copy = new MockSpreadsheet(env, id, name);
    copy.sheets = this.sheets.map((s) => s.clone());
    copy.sheets.forEach((s) => { s.spreadsheet = copy; });
    return copy;
  }
}

class MockMenu {
  constructor(name) { this.name = name; this.items = []; this.added = false; }
  addItem(label, handler) {
    this.items.push({ type: 'item', label, handler });
    return this;
  }
  addSeparator() { this.items.push({ type: 'separator' }); return this; }
  addSubMenu(menu) {
    this.items.push({ type: 'submenu', menu });
    return this;
  }
  addToUi() { this.added = true; return this; }
  handlers() {
    const out = [];
    this.items.forEach((i) => {
      if (i.type === 'item') out.push(i.handler);
      if (i.type === 'submenu') out.push(...i.menu.handlers());
    });
    return out;
  }
  labels() {
    const out = [];
    this.items.forEach((i) => {
      if (i.type === 'item') out.push(i.label);
      if (i.type === 'submenu') out.push(...i.menu.labels());
    });
    return out;
  }
}

class MockHtmlOutput {
  constructor(file) {
    this.file = file; this.width = null; this.height = null;
    this.title = null; this.xFrameMode = null; this.metaTags = [];
  }
  setWidth(w) { this.width = w; return this; }
  setHeight(h) { this.height = h; return this; }
  setTitle(t) { this.title = t; return this; }
  setXFrameOptionsMode(m) { this.xFrameMode = m; return this; }
  addMetaTag(name, content) {
    this.metaTags.push({ name, content });
    return this;
  }
}

function formatDate(date, pattern) {
  const pad = (n) => String(n).padStart(2, '0');
  return String(pattern)
    .replace(/yyyy/g, String(date.getFullYear()))
    .replace(/MM/g, pad(date.getMonth() + 1))
    .replace(/dd/g, pad(date.getDate()))
    .replace(/HH/g, pad(date.getHours()))
    .replace(/mm/g, pad(date.getMinutes()))
    .replace(/ss/g, pad(date.getSeconds()));
}

/**
 * Create a fresh mocked Apps Script environment.
 * opts: { email, aliases, activeId }
 */
function createEnv(opts) {
  opts = opts || {};
  const env = {
    spreadsheets: new Map(),
    driveFiles: new Map(), // id -> { name, content }
    activeId: opts.activeId || null,
    email: opts.email || 'owner@example.com',
    aliases: opts.aliases || [],
    sentMail: [],
    calendarEvents: [],
    tasksInserted: [],
    tasksThrow: false,
    scriptProperties: new Map(),
    scriptCache: new Map(),
    batchGets: [],
    batchUpdates: [],
    userProperties: new Map(),
    userPropertiesThrow: false,
    triggers: [],
    menus: [],
    alerts: [],
    alertQueue: [], // button answers for ui.alert YES_NO etc.
    dialogs: [],
    sidebars: [],
    promptQueue: [], // { button: 'OK'|'CANCEL', text }
    prompts: [],
    htmlThrows: false,
    logs: [],
    copyCounter: 0,
    driveFolders: new Map(), // path -> folder mock
    driveFileCounter: 0,
    eventCounter: 0,
    taskCounter: 0,
  };

  env.addSpreadsheet = (id, name) => {
    const ss = new MockSpreadsheet(env, id, name);
    env.spreadsheets.set(id, ss);
    if (!env.activeId) env.activeId = id;
    return ss;
  };
  env.spreadsheet = (id) => env.spreadsheets.get(id);
  env.sheet = (id, name) => {
    const ss = env.spreadsheets.get(id);
    return ss ? ss.getSheetByName(name) : null;
  };
  /** Seed a tab with rows (created when missing); rows are padded. */
  env.seed = (id, tabName, rows) => {
    const ss = env.spreadsheets.get(id);
    const sheet = ss.getSheetByName(tabName) || ss.insertSheet(tabName);
    if (rows.length) {
      const width = Math.max(...rows.map((r) => r.length));
      const padded = rows.map((r) =>
        r.concat(Array(width - r.length).fill('')));
      sheet.getRange(1, 1, padded.length, width).setValues(padded);
    }
    return sheet;
  };
  /** Write rows starting at a 1-based row/column. */
  env.write = (id, tabName, row, col, rows) => {
    const sheet = env.sheet(id, tabName);
    const width = Math.max(...rows.map((r) => r.length));
    const padded = rows.map((r) =>
      r.concat(Array(width - r.length).fill('')));
    sheet.getRange(row, col, padded.length, width).setValues(padded);
    return sheet;
  };
  env.cell = (id, tabName, ref) => {
    const sheet = env.sheet(id, tabName);
    return typeof ref === 'string'
      ? sheet.getRange(ref).getValue()
      : sheet.getRange(ref[0], ref[1]).getValue();
  };
  /** Trimmed value grid of a tab (up to last row/column). */
  env.grid = (id, tabName) => {
    const sheet = env.sheet(id, tabName);
    if (!sheet || sheet.getLastRow() < 1) return [];
    return sheet.getRange(1, 1, sheet.getLastRow(),
      Math.max(sheet.getLastColumn(), 1)).getValues();
  };
  env.addDriveFile = (id, content, name) => {
    env.driveFiles.set(id, { name: name || id, content });
  };
  env._driveFolder = (path) => {
    // Reuse the DriveApp mock factory via a throwaway env ref.
    return env._driveApp._folder(path);
  };
  env._driveFile = (id, f) => ({
    getId: () => id,
    getName: () => f.name,
    getUrl: () => 'https://drive.example.com/' + id,
    getBlob: () => ({ getDataAsString: () => f.content }),
    setContent: (content) => { f.content = content; },
  });

  const ui = {
    Button: { OK: 'OK', CANCEL: 'CANCEL', YES: 'YES', NO: 'NO' },
    ButtonSet: { OK_CANCEL: 'OK_CANCEL', OK: 'OK', YES_NO: 'YES_NO' },
    createMenu(name) {
      const menu = new MockMenu(name);
      env.menus.push(menu);
      return menu;
    },
    alert(...args) {
      env.alerts.push(args.map(String).join(' '));
      return env.alertQueue.shift() || 'OK';
    },
    prompt(title, message, buttons) {
      env.prompts.push({ title, message, buttons });
      const answer = env.promptQueue.shift() ||
        { button: 'CANCEL', text: '' };
      return {
        getSelectedButton: () => answer.button,
        getResponseText: () => answer.text || '',
      };
    },
    showModalDialog(html, title) { env.dialogs.push({ html, title }); },
    showSidebar(html) { env.sidebars.push(html); },
  };
  env.ui = ui;

  env.globals = {
    console,
    Logger: { log: (...args) => env.logs.push(args.join(' ')) },
    SpreadsheetApp: {
      Dimension: { ROWS: 'ROWS', COLUMNS: 'COLUMNS' },
      BorderStyle: { SOLID: 'SOLID', DASHED: 'DASHED' },
      openById(id) {
        const ss = env.spreadsheets.get(id);
        if (!ss) throw new Error('No spreadsheet with ID ' + id);
        return ss;
      },
      getActiveSpreadsheet() {
        const ss = env.spreadsheets.get(env.activeId);
        if (!ss) throw new Error('No active spreadsheet');
        return ss;
      },
      getUi: () => ui,
      newRichTextValue() {
        const rich = { text: '', linkUrl: '', textStyles: [] };
        return {
          setText(v) { rich.text = v; return this; },
          setLinkUrl(v) { rich.linkUrl = v; return this; },
          setTextStyle(start, end, style) {
            rich.textStyles.push({ start, end, style });
            return this;
          },
          build() { return rich; },
        };
      },
      newTextStyle() {
        const style = {};
        return {
          setBold(v) { style.bold = v; return this; },
          build() { return style; },
        };
      },
      newFilterCriteria() {
        const criteria = { value: null };
        return {
          whenTextEqualTo(v) { criteria.value = v; return this; },
          build() { return { type: 'textEqualTo', value: criteria.value }; },
        };
      },
      newDataValidation() {
        const rule = { list: null, allowInvalid: null };
        return {
          requireValueInList(list, showDropdown) {
            rule.list = list; rule.showDropdown = showDropdown;
            return this;
          },
          requireValueInRange(range, showDropdown) {
            rule.range = range; rule.showDropdown = showDropdown;
            return this;
          },
          setAllowInvalid(v) { rule.allowInvalid = v; return this; },
          build() { return Object.assign({ type: 'list' }, rule); },
        };
      },
    },
    MimeType: { HTML: 'text/html', JPEG: 'image/jpeg', PNG: 'image/png', GIF: 'image/gif' },
    DriveApp: {
      _folder(path) {
        if (!env.driveFolders.has(path)) {
          const folder = {
            path,
            getName: () => path.split('/').pop(),
            getFoldersByName(name) {
              const child = env.driveFolders.get(path + '/' + name);
              const items = child ? [child] : [];
              return { hasNext: () => items.length > 0,
                next: () => items.shift() };
            },
            createFolder(name) {
              return env._driveFolder(path + '/' + name);
            },
            getFilesByName(name) {
              const items = [...env.driveFiles.entries()]
                .filter(([, f]) => f.folder === path &&
                  f.name === name)
                .map(([id, f]) => env._driveFile(id, f));
              return { hasNext: () => items.length > 0,
                next: () => items.shift() };
            },
            createFile(name, content, mime) {
              if (name && typeof name === 'object') {
                mime = name.type; content = name.bytes;
                name = name.name;
              }
              const id = 'drive-file-' + (++env.driveFileCounter);
              env.driveFiles.set(id,
                { name, content, folder: path, mime });
              return env._driveFile(id, env.driveFiles.get(id));
            },
          };
          env.driveFolders.set(path, folder);
        }
        return env.driveFolders.get(path);
      },
      getFoldersByName(name) {
        const folder = env.driveFolders.get(name);
        const items = folder ? [folder] : [];
        return { hasNext: () => items.length > 0,
          next: () => items.shift() };
      },
      createFolder(name) { return this._folder(name); },
      getFilesByType(type) {
        const list = [...env.driveFiles.entries()]
          .filter(([, f]) => f.mime === type)
          .map(([id, f]) => env._driveFile(id, f));
        let i = 0;
        return { hasNext: () => i < list.length,
                 next: () => list[i++] };
      },
      getFileById(id) {
        const file = env.driveFiles.get(id);
        const ss = env.spreadsheets.get(id);
        if (!file && !ss) throw new Error('No Drive file ' + id);
        return {
          getId: () => id,
          getName: () => file ? file.name : ss.getName(),
          getBlob: () => ({
            getDataAsString: () => file ? file.content : '',
          }),
          setContent: (content) => { if (file) file.content = content; },
          makeCopy(name) {
            if (!ss) throw new Error('makeCopy needs a spreadsheet');
            const copyId = id + '-copy' + (++env.copyCounter);
            const copy = ss.clone(env, copyId, name);
            env.spreadsheets.set(copyId, copy);
            return {
              getId: () => copyId,
              getName: () => name,
              getUrl: () => copy.getUrl(),
            };
          },
        };
      },
    },
    GmailApp: {
      getAliases: () => env.aliases.slice(),
      sendEmail(to, subject, body, options) {
        env.sentMail.push({ to, subject, body, options: options || {} });
      },
    },
    CalendarApp: {
      getDefaultCalendar() {
        return {
          getName: () => 'Primary',
          getEventsForDay(day) {
            const start = new Date(day.getFullYear(), day.getMonth(),
              day.getDate()).getTime();
            const end = start + 24 * 3600000;
            return env.calendarEvents
              .filter((ev) => ev.start.getTime() < end &&
                ev.end.getTime() > start)
              .map((ev) => ({
                getId: () => ev.id,
                getStartTime: () => ev.start,
                getEndTime: () => ev.end,
              }));
          },
          createEvent(title, start, end, options) {
            const ev = {
              id: 'event-' + (++env.eventCounter),
              title, start, end, options: options || {},
            };
            env.calendarEvents.push(ev);
            return {
              getId: () => ev.id,
              getStartTime: () => start,
              getEndTime: () => end,
            };
          },
        };
      },
    },
    Tasks: {
      Tasklists: { list: () => ({ items: [{ id: '@default' }] }) },
      Tasks: {
        insert(task, listId) {
          if (env.tasksThrow) throw new Error('Tasks unavailable');
          const record = Object.assign(
            { id: 'task-' + (++env.taskCounter), listId }, task);
          env.tasksInserted.push(record);
          return record;
        },
      },
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => env.email }),
      getScriptTimeZone: () => 'America/Toronto',
    },
    Utilities: {
      formatDate: (date, tz, pattern) => formatDate(date, pattern),
      base64Decode: (b64) => Buffer.from(b64, 'base64'),
      newBlob: (bytes, type, name) => ({ bytes, type, name }),
    },
    PropertiesService: {
      getUserProperties: () => {
        if (env.userPropertiesThrow) {
          throw new Error('user properties unavailable');
        }
        return {
          getProperty: (k) => env.userProperties.has(k)
            ? env.userProperties.get(k) : null,
          setProperty: (k, v) => { env.userProperties.set(k, v); },
          deleteProperty: (k) => { env.userProperties.delete(k); },
          getProperties: () =>
            Object.fromEntries(env.userProperties),
        };
      },
      getScriptProperties: () => ({
        getProperty: (k) => env.scriptProperties.has(k)
          ? env.scriptProperties.get(k) : null,
        setProperty: (k, v) => { env.scriptProperties.set(k, v); },
        deleteProperty: (k) => { env.scriptProperties.delete(k); },
      }),
    },
    Sheets: {
      Spreadsheets: { Values: {
        batchGet: (id, req) => { env.batchGets.push({id, ranges:req.ranges});
          const ss = env.spreadsheets.get(id);
          return { valueRanges: req.ranges.map((range) => {
            const bang = range.lastIndexOf('!');
            const sh = ss && ss.getSheetByName(range.slice(0, bang));
            if (!sh) return { values: [] };
            const ref = range.slice(bang + 1);
            const a = parseA1(ref.includes(':') ? ref : ref + ':' + ref);
            const rows = Math.min(a.numRows, Math.max(sh.getLastRow() - a.row + 1, 0));
            return { values: rows > 0
              ? sh.getRange(a.row, a.col, rows, a.numCols).getValues() : [] };
          }) }; },
        batchUpdate: (body, id) => { env.batchUpdates.push({id, body});
          const ss = env.spreadsheets.get(id);
          (body.data || []).forEach(({range, values}) => {
            const bang = range.lastIndexOf('!');
            const sh = ss && ss.getSheetByName(range.slice(0, bang));
            if (!sh) return;
            const a = parseA1(range.slice(bang + 1));
            sh.getRange(a.row, a.col, values.length, values[0].length)
              .setValues(values);
          });
          return {}; },
      } },
    },
    CacheService: {
      getScriptCache: () => ({
        get: (k) => env.scriptCache.has(k) ? env.scriptCache.get(k) : null,
        put: (k, v) => { env.scriptCache.set(k, String(v)); },
        remove: (k) => { env.scriptCache.delete(k); },
        removeAll: (ks) => { (ks||[]).forEach(k=>env.scriptCache.delete(k)); },
      }),
    },
    LockService: {
      getScriptLock: () => ({
        waitLock() {}, releaseLock() {}, tryLock: () => true,
      }),
    },
    ScriptApp: {
      getProjectTriggers: () => env.triggers.slice(),
      newTrigger(handler) {
        const builder = {
          forSpreadsheet() { return builder; },
          onOpen() { return builder; },
          onEdit() { return builder; },
          create() {
            const trigger = { getHandlerFunction: () => handler };
            env.triggers.push(trigger);
            return trigger;
          },
        };
        return builder;
      },
      deleteTrigger(trigger) {
        env.triggers = env.triggers.filter((t) => t !== trigger);
      },
    },
    HtmlService: {
      XFrameOptionsMode: { ALLOWALL: 'ALLOWALL', DEFAULT: 'DEFAULT' },
      createHtmlOutputFromFile(file) {
        if (env.htmlThrows) throw new Error('HTML unavailable');
        return new MockHtmlOutput(file);
      },
      createTemplateFromFile(file) {
        if (env.htmlThrows) throw new Error('HTML unavailable');
        const tpl = {
          evaluate() {
            const out = new MockHtmlOutput(file);
            out.templateProps = Object.assign({}, tpl);
            delete out.templateProps.evaluate;
            return out;
          },
        };
        return tpl;
      },
    },
  };
  env._driveApp = env.globals.DriveApp;
  return env;
}

function loadFiles(env, relativePaths, extraGlobals) {
  const sandbox = Object.assign({}, env.globals, extraGlobals || {});
  const ctx = vm.createContext(sandbox);
  relativePaths.forEach((rel) => {
    const code = fs.readFileSync(path.join(ROOT, rel), 'utf8');
    vm.runInContext(code, ctx, { filename: rel });
  });
  return ctx;
}

/** Evaluate the library modules (Blueprints, Shared, Feeder, Working). */
function loadLibrary(env) {
  return loadFiles(env, [
    'next/library/Blueprints.js',
    'next/library/Types.js',
    'next/library/Shared.js',
    'next/library/Feeder.js',
    'next/library/Working.js',
  ]);
}

/** Evaluate the bound template scripts with a mock MSCRM library. */
function loadTemplate(env, mscrm) {
  return loadFiles(env, [
    'next/template/MS_CRM_Menu_Script.js',
    'next/template/MS_CRM_Sidebar_Script.js',
    'next/template/MS_CRM_WebApp_Script.js',
  ], { MSCRM: mscrm });
}

/**
 * Recording MSCRM stub for bound-script tests. `returns` maps a
 * method name to a value or function; every call is recorded on
 * stub.calls as { method, args }.
 */
function mscrmStub(returns) {
  returns = returns || {};
  const calls = [];
  const stub = new Proxy({}, {
    get(target, prop) {
      if (prop === 'calls') return calls;
      if (typeof prop !== 'string') return undefined;
      return (...args) => {
        calls.push({ method: prop, args });
        const r = returns[prop];
        if (typeof r === 'function') return r(...args);
        if (r instanceof Error) throw r;
        return r;
      };
    },
  });
  return stub;
}

module.exports = {
  ROOT, plain, createEnv, loadLibrary, loadTemplate, mscrmStub,
  MockSheet, MockSpreadsheet,
};
