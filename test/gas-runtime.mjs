/**
 * In-memory stand-in for the Apps Script services this project calls.
 * The real S&S sheet stays in the Airbus Helicopters domain; tests talk to this
 * workbook instead, through the same Code.gs the browser app will run.
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const MASTER_ID = '1ankQ_155NccRpJF9uuQn0dkcOHoKDZYeSCVUe19PiZ0';

function colToNumber(letters) {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function numberToCol(n) {
  let letters = '';
  let col = n;
  while (col > 0) {
    const rem = (col - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    col = Math.floor((col - 1) / 26);
  }
  return letters;
}

function shiftFormula(formula, dRow, dCol) {
  if (!formula || (dRow === 0 && dCol === 0)) return formula;
  return formula.replace(/(\$?)([A-Z]+)(\$?)(\d+)/g, (_m, colAbs, col, rowAbs, row) => {
    const nextCol = colAbs ? col : numberToCol(colToNumber(col) + dCol);
    const nextRow = rowAbs ? row : String(Number(row) + dRow);
    return colAbs + nextCol + rowAbs + nextRow;
  });
}

function emptyCell() {
  return { v: '', f: '', dv: null };
}

function cellHasContent(cell) {
  if (!cell) return false;
  if (cell.f) return true;
  return cell.v !== '' && cell.v !== null && cell.v !== undefined;
}

// Dates made inside the vm come from another realm: test the tag, not instanceof.
function isDate(value) {
  return Object.prototype.toString.call(value) === '[object Date]';
}

function dateSerial(value) {
  const utc = Date.UTC(value.getFullYear(), value.getMonth(), value.getDate());
  return Math.round((utc - Date.UTC(1899, 11, 30)) / 86400000);
}

// dateTimeRenderOption SERIAL_NUMBER: whole days plus the time of day as a
// fraction, counted on the clock of the spreadsheet's time zone, as Sheets does.
function dateTimeSerial(value, timeZone) {
  const parts = {};
  new Intl.DateTimeFormat('en-GB', {
    timeZone: timeZone || 'Europe/Paris', year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23'
  }).formatToParts(value).forEach(p => { parts[p.type] = Number(p.value); });
  const utc = Date.UTC(parts.year, parts.month - 1, parts.day, parts.hour, parts.minute, parts.second);
  return (utc - Date.UTC(1899, 11, 30)) / 86400000;
}

function displayOf(cell) {
  if (!cell || cell.v === null || cell.v === undefined || cell.v === '') return '';
  if (isDate(cell.v)) {
    const y = cell.v.getFullYear();
    const m = String(cell.v.getMonth() + 1).padStart(2, '0');
    const d = String(cell.v.getDate()).padStart(2, '0');
    if (!/h/i.test(cell.nf || '')) return y + '-' + m + '-' + d;
    const t = [cell.v.getHours(), cell.v.getMinutes(), cell.v.getSeconds()].map(n => String(n).padStart(2, '0')).join(':');
    return y + '-' + m + '-' + d + ' ' + t;
  }
  if (typeof cell.v === 'boolean') return cell.v ? 'TRUE' : 'FALSE';
  return String(cell.v);
}

function rawOf(cell, render, timeZone) {
  if (!cell) return '';
  if (render === 'FORMULA' && cell.f) return cell.f;
  if (render === 'SERIAL' && isDate(cell.v)) return dateTimeSerial(cell.v, timeZone);
  if (cell.v instanceof Date) {
    return render === 'FORMATTED' ? displayOf(cell) : dateSerial(cell.v);
  }
  if (render === 'FORMATTED') return displayOf(cell);
  if (cell.v === null || cell.v === undefined) return '';
  return cell.v;
}

function writeCell(cell, value, parseFormulas) {
  if (parseFormulas && typeof value === 'string' && value.charAt(0) === "'") {
    cell.f = '';
    cell.v = value.slice(1);
    return;
  }
  if (parseFormulas && typeof value === 'string' && value.charAt(0) === '=') {
    cell.f = value;
    cell.v = '';
    return;
  }
  cell.f = '';
  cell.v = value;
}

export function createRuntime(files, options = {}) {
  const state = {
    activeEmail: options.activeEmail || 'admin.deploy@airbus.com',
    effectiveEmail: options.effectiveEmail || 'admin.deploy@airbus.com',
    cache: new Map(),
    props: new Map(),
    locked: false,
    toasts: [],
    workbooks: new Map(),
    folder: null,
    nextSheetId: 1,
    nextFileId: 1,
    directorySearches: []
  };

  const master = options.workbook || { id: MASTER_ID, title: 'S&S Portfolio', timeZone: 'Europe/Paris', sheets: [] };
  master.sheets.forEach(sheet => {
    sheet.workbook = master;
    if (sheet.sheetId >= state.nextSheetId) state.nextSheetId = sheet.sheetId + 1;
  });
  state.workbooks.set(master.id, master);

  function blankSheet(workbook, name) {
    const sheet = {
      workbook,
      name,
      sheetId: state.nextSheetId++,
      hidden: false,
      maxRows: 1000,
      cells: [],
      merges: []
    };
    workbook.sheets.push(sheet);
    return sheet;
  }

  function lastRow(sheet) {
    for (let r = sheet.cells.length - 1; r >= 0; r--) {
      const row = sheet.cells[r] || [];
      for (let c = 0; c < row.length; c++) {
        if (cellHasContent(row[c])) return r + 1;
      }
    }
    return 0;
  }

  function lastColumn(sheet) {
    let max = 0;
    for (const row of sheet.cells) {
      if (!row) continue;
      for (let c = row.length - 1; c >= 0; c--) {
        if (cellHasContent(row[c])) {
          if (c + 1 > max) max = c + 1;
          break;
        }
      }
    }
    for (const merge of sheet.merges) {
      if ((merge.endColumnIndex || 0) > max) max = merge.endColumnIndex;
    }
    return max;
  }

  function ensureCell(sheet, row, col) {
    while (sheet.cells.length < row) sheet.cells.push([]);
    const line = sheet.cells[row - 1];
    while (line.length < col) line.push(emptyCell());
    return line[col - 1];
  }

  function readCell(sheet, row, col) {
    const line = sheet.cells[row - 1];
    if (!line || col < 1 || col > line.length) return null;
    return line[col - 1];
  }

  function makeRange(sheet, row, col, numRows, numCols) {
    const range = {
      sheet,
      row,
      col,
      numRows,
      numCols,
      getRow: () => row,
      getColumn: () => col,
      getNumRows: () => numRows,
      getNumColumns: () => numCols,
      getLastRow: () => row + numRows - 1,
      getLastColumn: () => col + numCols - 1,
      getSheet: () => sheetApi(sheet),
      getA1Notation: () => {
        const a = numberToCol(col) + row;
        const b = numberToCol(col + numCols - 1) + (row + numRows - 1);
        return a === b ? a : a + ':' + b;
      },
      getValue: () => rawOf(readCell(sheet, row, col), 'RAW'),
      getDisplayValue: () => displayOf(readCell(sheet, row, col)),
      setValue(value) {
        writeCell(ensureCell(sheet, row, col), value, true);
        return range;
      },
      getValues() {
        return grid(sheet, row, col, numRows, numCols, 'RAW');
      },
      getDisplayValues() {
        return grid(sheet, row, col, numRows, numCols, 'FORMATTED');
      },
      getNumberFormats() {
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const line = [];
          for (let c = 0; c < numCols; c++) line.push((readCell(sheet, row + r, col + c) || {}).nf || 'General');
          out.push(line);
        }
        return out;
      },
      setNumberFormat(format) {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) ensureCell(sheet, row + r, col + c).nf = format;
        }
        return range;
      },
      setNumberFormats(formats) {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) ensureCell(sheet, row + r, col + c).nf = formats[r][c];
        }
        return range;
      },
      getFormulas() {
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const line = [];
          for (let c = 0; c < numCols; c++) {
            const cell = readCell(sheet, row + r, col + c);
            line.push(cell && cell.f ? cell.f : '');
          }
          out.push(line);
        }
        return out;
      },
      setValues(values) {
        for (let r = 0; r < values.length; r++) {
          for (let c = 0; c < values[r].length; c++) {
            writeCell(ensureCell(sheet, row + r, col + c), values[r][c], true);
          }
        }
        return range;
      },
      setFontWeight() {
        return range;
      },
      clearDataValidations() {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) {
            const cell = readCell(sheet, row + r, col + c);
            if (cell) cell.dv = null;
          }
        }
        return range;
      },
      setDataValidations(rules) {
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numCols; c++) ensureCell(sheet, row + r, col + c).dv = (rules[r] && rules[r][c]) || null;
        }
        return range;
      },
      getDataValidations() {
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const line = [];
          for (let c = 0; c < numCols; c++) {
            const cell = readCell(sheet, row + r, col + c);
            line.push(cell ? cell.dv : null);
          }
          out.push(line);
        }
        return out;
      },
      getMergedRanges() {
        const r2 = row + numRows - 1;
        const c2 = col + numCols - 1;
        const found = [];
        for (const merge of sheet.merges) {
          const mr1 = (merge.startRowIndex || 0) + 1;
          const mr2 = merge.endRowIndex || mr1;
          const mc1 = (merge.startColumnIndex || 0) + 1;
          const mc2 = merge.endColumnIndex || mc1;
          const hit = mr1 <= r2 && mr2 >= row && mc1 <= c2 && mc2 >= col;
          if (hit) found.push(makeRange(sheet, mr1, mc1, mr2 - mr1 + 1, mc2 - mc1 + 1));
        }
        return found;
      },
      // Like Apps Script, a destination that is a multiple of the source repeats it.
      copyTo(dest, type) {
        const outRows = dest.numRows > numRows && dest.numRows % numRows === 0 ? dest.numRows : numRows;
        const outCols = dest.numCols > numCols && dest.numCols % numCols === 0 ? dest.numCols : numCols;
        for (let r = 0; r < outRows; r++) {
          for (let c = 0; c < outCols; c++) {
            const sr = row + (r % numRows);
            const sc = col + (c % numCols);
            const dRow = dest.row + r - sr;
            const dCol = dest.col + c - sc;
            const src = readCell(sheet, sr, sc) || emptyCell();
            const dst = ensureCell(dest.sheet, dest.row + r, dest.col + c);
            if (type === 'PASTE_FORMULA') {
              if (src.f) {
                dst.f = shiftFormula(src.f, dRow, dCol);
                dst.v = src.v;
              }
            } else if (type === 'PASTE_DATA_VALIDATION') {
              dst.dv = src.dv;
            } else if (type === 'PASTE_FORMAT') {
              dst.format = true;
            } else {
              dst.v = src.v;
              dst.f = src.f ? shiftFormula(src.f, dRow, dCol) : '';
              dst.dv = src.dv;
            }
          }
        }
        return dest;
      }
    };
    return range;
  }

  function grid(sheet, row, col, numRows, numCols, render) {
    const out = [];
    for (let r = 0; r < numRows; r++) {
      const line = [];
      for (let c = 0; c < numCols; c++) line.push(rawOf(readCell(sheet, row + r, col + c), render, sheet.workbook && sheet.workbook.timeZone));
      out.push(line);
    }
    return out;
  }

  function sheetApi(sheet) {
    const api = {
      getName: () => sheet.name,
      getSheetId: () => sheet.sheetId,
      getParent: () => workbookApi(sheet.workbook),
      hideSheet() {
        sheet.hidden = true;
      },
      getLastRow: () => lastRow(sheet),
      getLastColumn: () => lastColumn(sheet),
      getMaxRows: () => sheet.maxRows,
      insertRowAfter(afterRow) {
        while (sheet.cells.length < afterRow) sheet.cells.push([]);
        sheet.cells.splice(afterRow, 0, []);
        sheet.maxRows += 1;
      },
      insertRowsAfter(afterRow, howMany) {
        for (let i = 0; i < howMany; i++) api.insertRowAfter(afterRow);
      },
      deleteRow(row) {
        if (row >= 1 && row <= sheet.cells.length) sheet.cells.splice(row - 1, 1);
      },
      appendRow(values) {
        const dest = lastRow(sheet) + 1;
        for (let c = 0; c < values.length; c++) writeCell(ensureCell(sheet, dest, c + 1), values[c], true);
      },
      getDataRange() {
        const rows = Math.max(1, lastRow(sheet));
        const cols = Math.max(1, lastColumn(sheet));
        return makeRange(sheet, 1, 1, rows, cols);
      },
      getRange(...args) {
        if (args.length === 1 && typeof args[0] === 'string') {
          const parsed = parseA1(args[0]);
          return makeRange(sheet, parsed.row, parsed.col, parsed.numRows, parsed.numCols);
        }
        if (args.length === 2) return makeRange(sheet, args[0], args[1], 1, 1);
        if (args.length === 3) return makeRange(sheet, args[0], args[1], args[2], 1);
        return makeRange(sheet, args[0], args[1], args[2], args[3]);
      }
    };
    return api;
  }

  function parseA1(input) {
    const text = String(input).replace(/\$/g, '');
    const rowsOnly = text.match(/^(\d+):(\d+)$/);
    if (rowsOnly) {
      const row = Number(rowsOnly[1]);
      const end = Number(rowsOnly[2]);
      return { row, col: 1, numRows: end - row + 1, numCols: 26 };
    }
    const single = text.match(/^([A-Z]+)(\d+)$/);
    if (single) return { row: Number(single[2]), col: colToNumber(single[1]), numRows: 1, numCols: 1 };
    const span = text.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
    if (!span) throw new Error('Unsupported A1 range: ' + input);
    const row = Number(span[2]);
    const col = colToNumber(span[1]);
    const row2 = Number(span[4]);
    const col2 = colToNumber(span[3]);
    return { row, col, numRows: row2 - row + 1, numCols: col2 - col + 1 };
  }

  function workbookApi(workbook) {
    return {
      getName: () => workbook.title,
      getId: () => workbook.id,
      getSpreadsheetTimeZone: () => workbook.timeZone,
      getSheetByName: (name) => {
        const found = workbook.sheets.find(s => s.name === name);
        return found ? sheetApi(found) : null;
      },
      getSheets: () => workbook.sheets.map(sheetApi),
      insertSheet(name) {
        return sheetApi(blankSheet(workbook, name));
      },
      deleteSheet(sheetObj) {
        const name = sheetObj.getName();
        const idx = workbook.sheets.findIndex(s => s.name === name);
        if (idx !== -1) workbook.sheets.splice(idx, 1);
      },
      toast(message, title) {
        state.toasts.push({ message, title: title || '' });
      }
    };
  }

  function cloneWorkbook(source, id, title) {
    const copy = { id, title, timeZone: source.timeZone, sheets: [] };
    for (const sheet of source.sheets) {
      copy.sheets.push({
        workbook: copy,
        name: sheet.name,
        sheetId: state.nextSheetId++,
        hidden: sheet.hidden,
        maxRows: sheet.maxRows,
        merges: sheet.merges.map(m => ({ ...m })),
        cells: sheet.cells.map(row => row.map(cell => ({
          v: cell.v instanceof Date ? new Date(cell.v.getTime()) : cell.v,
          f: cell.f,
          dv: cell.dv
        })))
      });
    }
    state.workbooks.set(id, copy);
    return copy;
  }

  function fileFor(workbook) {
    const file = {
      id: workbook.id,
      name: workbook.title,
      trashed: false,
      getId: () => file.id,
      getName: () => file.name,
      getUrl: () => 'https://docs.google.com/spreadsheets/d/' + file.id + '/edit',
      setName(name) {
        file.name = name;
        workbook.title = name;
      },
      isTrashed: () => file.trashed,
      setTrashed(flag) {
        file.trashed = Boolean(flag);
      },
      makeCopy(title, _folder) {
        const id = 'snap-' + state.nextFileId++;
        const copy = cloneWorkbook(workbook, id, title);
        return fileFor(copy);
      }
    };
    return file;
  }

  function parseSheetsRange(a1) {
    let sheetName = '';
    let rest = a1;
    if (a1.charAt(0) === "'") {
      let name = '';
      let i = 1;
      while (i < a1.length) {
        if (a1.charAt(i) === "'") {
          if (a1.charAt(i + 1) === "'") {
            name += "'";
            i += 2;
            continue;
          }
          i += 1;
          if (a1.charAt(i) === '!') i += 1;
          sheetName = name;
          rest = a1.slice(i);
          break;
        }
        name += a1.charAt(i);
        i += 1;
      }
    } else if (a1.includes('!')) {
      const cut = a1.indexOf('!');
      sheetName = a1.slice(0, cut);
      rest = a1.slice(cut + 1);
    }
    return { sheetName, rest };
  }

  function valuesFor(workbook, a1, render) {
    const { sheetName, rest } = parseSheetsRange(a1);
    const sheet = workbook.sheets.find(s => s.name === sheetName);
    if (!sheet) throw new Error('Sheet not found: ' + sheetName);
    if (!rest) {
      const rows = lastRow(sheet);
      const cols = lastColumn(sheet);
      return rows && cols ? grid(sheet, 1, 1, rows, cols, render) : [];
    }
    const parsed = parseA1(rest);
    const cols = rest.match(/^\d+:\d+$/) ? Math.max(1, lastColumn(sheet)) : parsed.numCols;
    const col = rest.match(/^\d+:\d+$/) ? 1 : parsed.col;
    return grid(sheet, parsed.row, col, parsed.numRows, cols, render);
  }

  function writeValues(workbook, a1, values, parseFormulas) {
    const { sheetName, rest } = parseSheetsRange(a1);
    const sheet = workbook.sheets.find(s => s.name === sheetName);
    if (!sheet) throw new Error('Sheet not found: ' + sheetName);
    const parsed = parseA1(rest);
    for (let r = 0; r < values.length; r++) {
      for (let c = 0; c < values[r].length; c++) {
        writeCell(ensureCell(sheet, parsed.row + r, parsed.col + c), values[r][c], parseFormulas);
      }
    }
  }

  const cacheApi = {
    get(key) {
      const hit = state.cache.get(key);
      if (!hit) return null;
      if (hit.expires < Date.now()) {
        state.cache.delete(key);
        return null;
      }
      return hit.value;
    },
    put(key, value, ttl) {
      state.cache.set(key, { value: String(value), expires: Date.now() + (ttl || 600) * 1000 });
    },
    getAll(keys) {
      const out = {};
      for (const key of keys) {
        const value = cacheApi.get(key);
        if (value != null) out[key] = value;
      }
      return out;
    },
    putAll(entries, ttl) {
      for (const key of Object.keys(entries)) cacheApi.put(key, entries[key], ttl);
    },
    remove(key) {
      state.cache.delete(key);
    },
    removeAll(keys) {
      for (const key of keys) state.cache.delete(key);
    }
  };

  const propsApi = {
    getProperty: (key) => (state.props.has(key) ? state.props.get(key) : null),
    setProperty: (key, value) => {
      state.props.set(key, String(value));
    },
    deleteProperty: (key) => {
      state.props.delete(key);
    },
    getProperties: () => Object.fromEntries(state.props.entries()),
    setProperties(entries) {
      for (const key of Object.keys(entries)) state.props.set(key, String(entries[key]));
    }
  };

  const directory = options.directory || [
    { name: 'Lea Martin', email: 'lea.martin@airbus.com' }
  ];

  function dvToApi(dv) {
    if (!dv || typeof dv.getCriteriaType !== 'function') return null;
    const type = dv.getCriteriaType();
    if (type === 'VALUE_IN_LIST') {
      const opts = (dv.getCriteriaValues()[0] || []);
      return {
        condition: {
          type: 'ONE_OF_LIST',
          values: opts.map(value => ({ userEnteredValue: String(value) }))
        }
      };
    }
    if (type === 'CHECKBOX') return { condition: { type: 'BOOLEAN' } };
    if (type === 'VALUE_IN_RANGE') {
      const range = dv.getCriteriaValues()[0];
      const a1 = range && range.getA1Notation ? range.getA1Notation() : String(range || '');
      const sheetName = range && range.getSheet ? range.getSheet().getName() : '';
      const formula = sheetName ? "='" + String(sheetName).replace(/'/g, "''") + "'!" + a1 : '=' + a1;
      return { condition: { type: 'ONE_OF_RANGE', values: [{ userEnteredValue: formula }] } };
    }
    if (String(type).indexOf('DATE') !== -1) return { condition: { type: 'DATE_IS_VALID_DATE' } };
    return null;
  }

  function gridDataFor(sheet, a1) {
    const cols = Math.max(lastColumn(sheet), 1);
    const rowData = [];
    for (let r = 0; r < a1.numRows; r++) {
      const values = [];
      for (let c = 0; c < cols; c++) {
        const cell = readCell(sheet, a1.row + r, c + 1);
        const apiDv = cell && cell.dv ? dvToApi(cell.dv) : null;
        values.push(apiDv ? { dataValidation: apiDv } : {});
      }
      rowData.push({ values });
    }
    return { startRow: a1.row - 1, startColumn: a1.col - 1, rowData };
  }

  const sandbox = {
    console: options.console || console,
    MASTER_ID,
    CacheService: { getScriptCache: () => cacheApi },
    PropertiesService: { getScriptProperties: () => propsApi },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => {
          if (state.locked) return false;
          state.locked = true;
          return true;
        },
        releaseLock: () => {
          state.locked = false;
        }
      })
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => state.activeEmail }),
      getEffectiveUser: () => ({ getEmail: () => state.effectiveEmail }),
      getScriptTimeZone: () => 'Europe/Paris'
    },
    Utilities: {
      formatDate(date, tz, pattern) {
        const fmt = new Intl.DateTimeFormat('en-GB', {
          timeZone: tz || 'Europe/Paris',
          year: 'numeric',
          month: '2-digit',
          day: '2-digit',
          hour: '2-digit',
          minute: '2-digit',
          second: '2-digit',
          hourCycle: 'h23'
        });
        const parts = {};
        for (const part of fmt.formatToParts(date)) parts[part.type] = part.value;
        return pattern
          .replace('yyyy', parts.year)
          .replace('MM', parts.month)
          .replace('dd', parts.day)
          .replace('HH', parts.hour)
          .replace('mm', parts.minute)
          .replace('ss', parts.second);
      }
    },
    SpreadsheetApp: {
      CopyPasteType: {
        PASTE_FORMAT: 'PASTE_FORMAT',
        PASTE_FORMULA: 'PASTE_FORMULA',
        PASTE_DATA_VALIDATION: 'PASTE_DATA_VALIDATION'
      },
      DataValidationCriteria: {
        VALUE_IN_LIST: 'VALUE_IN_LIST',
        VALUE_IN_RANGE: 'VALUE_IN_RANGE',
        CHECKBOX: 'CHECKBOX',
        DATE_IS_VALID_DATE: 'DATE_IS_VALID_DATE'
      },
      openById: (id) => {
        const workbook = state.workbooks.get(id);
        if (!workbook) throw new Error('Spreadsheet not found: ' + id);
        return workbookApi(workbook);
      },
      getActiveSpreadsheet: () => workbookApi(master),
      flush() {}
    },
    DriveApp: {
      getFileById: (id) => fileFor(state.workbooks.get(id)),
      getFolderById: (id) => {
        if (!state.folder || state.folder.id !== id) throw new Error('Folder not found: ' + id);
        return state.folder;
      },
      getFoldersByName: (name) => {
        const matches = state.folder && state.folder.name === name ? [state.folder] : [];
        let i = 0;
        return { hasNext: () => i < matches.length, next: () => matches[i++] };
      },
      createFolder: (name) => {
        state.folder = {
          id: 'folder-' + state.nextFileId++,
          name,
          trashed: false,
          getId() { return this.id; },
          isTrashed() { return this.trashed; }
        };
        return state.folder;
      }
    },
    HtmlService: {
      XFrameOptionsMode: { ALLOWALL: 'ALLOWALL' },
      createHtmlOutputFromFile(name) {
        const content = files[name];
        if (content == null) throw new Error('HTML file not found: ' + name);
        return { getContent: () => content };
      },
      createTemplateFromFile(name) {
        return {
          evaluate() {
            const raw = files[name];
            if (raw == null) throw new Error('HTML file not found: ' + name);
            const content = raw.replace(/<\?!=\s*include\('([^']+)'\)\s*;?\s*\?>/g, (_m, included) => {
              if (files[included] == null) throw new Error('HTML file not found: ' + included);
              return files[included];
            });
            const output = {
              getContent: () => content,
              setTitle() { return output; },
              addMetaTag() { return output; },
              setXFrameOptionsMode() { return output; }
            };
            return output;
          }
        };
      }
    },
    Sheets: {
      Spreadsheets: {
        get(id, options) {
          const workbook = state.workbooks.get(id);
          if (!workbook) throw new Error('Spreadsheet not found: ' + id);
          return {
            properties: { title: workbook.title, timeZone: workbook.timeZone },
            sheets: workbook.sheets.map(sheet => {
              const entry = {
                properties: { sheetId: sheet.sheetId, title: sheet.name },
                merges: sheet.merges
              };
              if (options && options.includeGridData) {
                const data = [];
                for (const range of options.ranges || []) {
                  const parsed = parseSheetsRange(range);
                  if (parsed.sheetName && parsed.sheetName !== sheet.name) continue;
                  data.push(gridDataFor(sheet, parseA1(parsed.rest || '1:1')));
                }
                entry.data = data;
              }
              return entry;
            })
          };
        },
        batchUpdate(body, id) {
          const workbook = state.workbooks.get(id);
          for (const request of body.requests || []) {
            if (!request.deleteDimension) continue;
            const range = request.deleteDimension.range;
            const sheet = workbook.sheets.find(s => s.sheetId === range.sheetId);
            const start = range.startIndex;
            const end = range.endIndex;
            sheet.cells.splice(start, end - start);
          }
          return {};
        },
        Values: {
          get(id, range, options = {}) {
            const workbook = state.workbooks.get(id);
            const render = options.valueRenderOption === 'FORMULA'
              ? 'FORMULA'
              : (options.valueRenderOption === 'FORMATTED_VALUE' ? 'FORMATTED'
                : (options.dateTimeRenderOption === 'SERIAL_NUMBER' ? 'SERIAL' : 'RAW'));
            return { values: valuesFor(workbook, range, render) };
          },
          batchGet(id, request) {
            const workbook = state.workbooks.get(id);
            const render = request.valueRenderOption === 'FORMATTED_VALUE' ? 'FORMATTED' : 'RAW';
            return {
              valueRanges: request.ranges.map(range => ({ values: valuesFor(workbook, range, render) }))
            };
          },
          update(body, id, range, options = {}) {
            const workbook = state.workbooks.get(id);
            writeValues(workbook, range, body.values || [], options.valueInputOption !== 'RAW');
            return {};
          },
          append(body, id, range) {
            const workbook = state.workbooks.get(id);
            const { sheetName } = parseSheetsRange(range);
            const sheet = workbook.sheets.find(s => s.name === sheetName);
            const dest = lastRow(sheet) + 1;
            const values = body.values || [];
            for (let r = 0; r < values.length; r++) {
              for (let c = 0; c < values[r].length; c++) {
                writeCell(ensureCell(sheet, dest + r, c + 1), values[r][c], false);
              }
            }
            return {};
          }
        }
      }
    },
    People: {
      People: {
        searchDirectoryPeople({ query, sources }) {
          state.directorySearches.push({ query: query, sources: sources || [] });
          const q = String(query || '').toLowerCase();
          const people = directory.filter(person =>
            person.email.toLowerCase().includes(q) || person.name.toLowerCase().includes(q)
          );
          return {
            people: people.map(person => ({
              names: [{ displayName: person.name }],
              emailAddresses: [{ value: person.email }]
            }))
          };
        },
        searchContacts() {
          return { results: [] };
        }
      },
      OtherContacts: {
        search() {
          return { results: [] };
        }
      }
    }
  };

  return { sandbox, state, master };
}

export function validationList(options) {
  return {
    getCriteriaType: () => 'VALUE_IN_LIST',
    getCriteriaValues: () => [options.slice()]
  };
}

export function validationCheckbox() {
  return {
    getCriteriaType: () => 'CHECKBOX',
    getCriteriaValues: () => []
  };
}

function putPlainRow(sheet, rowNumber, values) {
  sheet.cells[rowNumber - 1] = values.map(value => ({ v: value, f: '', dv: null }));
}

function addSystemSheets(workbook, lastEsSeq) {
  const snapshots = {
    workbook,
    name: '_SYS_SNAPSHOTS',
    sheetId: 2,
    hidden: true,
    maxRows: 100,
    cells: [],
    merges: []
  };
  putPlainRow(snapshots, 1, ['MilestoneId', 'Label', 'Period', 'Order', 'Status', 'FileId', 'FileUrl', 'FrozenAt', 'FrozenBy', '', 'LastEsSeq']);
  const milestones = [
    ['REQUEST', 'request', 'Before OP', 0],
    ['OP', 'OP', 'January', 1],
    ['FC1', 'FC1', 'February \u2022 Call For Proj.', 2],
    ['FC2', 'FC2', 'May', 3],
    ['FC3', 'FC3', 'July', 4],
    ['LANDING', 'Landing', 'October', 5]
  ];
  milestones.forEach((item, index) => {
    putPlainRow(snapshots, index + 2, [item[0], item[1], item[2], item[3], 'LOCKED', '', '', '', '', '', index === 0 ? lastEsSeq : '']);
  });

  const users = {
    workbook,
    name: '_SYS_USERS',
    sheetId: 3,
    hidden: true,
    maxRows: 100,
    cells: [],
    merges: []
  };
  putPlainRow(users, 1, ['Email', 'Role', 'Allowed3Digits', 'DisplayName', 'UpdatedAt']);
  putPlainRow(users, 2, ['admin.deploy@airbus.com', 'ADMIN', 'ALL', 'Admin Deploy', '2026-01-01T00:00:00.000Z']);
  putPlainRow(users, 3, ['editor.esa@airbus.com', 'EDITOR', 'ESA', 'Editor Esa', '2026-01-01T00:00:00.000Z']);
  putPlainRow(users, 4, ['viewer@airbus.com', 'VIEWER', '', 'Viewer User', '2026-01-01T00:00:00.000Z']);

  workbook.sheets.push(snapshots, users);
}

export function buildWorkbook({ withSystemSheets, projects }) {
  const workbook = {
    id: MASTER_ID,
    title: 'S&S Portfolio (local stand-in)',
    timeZone: 'Europe/Paris',
    sheets: []
  };

  const main = {
    workbook,
    name: 'S&S Projects Database',
    sheetId: 1419181878,
    hidden: false,
    maxRows: 1000,
    cells: [],
    merges: [
      { startRowIndex: 1, endRowIndex: 2, startColumnIndex: 0, endColumnIndex: 5 },
      { startRowIndex: 1, endRowIndex: 2, startColumnIndex: 5, endColumnIndex: 10 },
      { startRowIndex: 2, endRowIndex: 3, startColumnIndex: 0, endColumnIndex: 4 },
      { startRowIndex: 2, endRowIndex: 3, startColumnIndex: 4, endColumnIndex: 5 },
      { startRowIndex: 2, endRowIndex: 3, startColumnIndex: 5, endColumnIndex: 8 },
      { startRowIndex: 2, endRowIndex: 3, startColumnIndex: 8, endColumnIndex: 10 }
    ]
  };

  const headerL1 = ['PROJECT BASICS', '', '', '', '', 'BUDGET', '', '', '', ''];
  const headerL2 = ['Identity', '', '', '', 'Narrative', 'Planning', '', '', '2026', ''];
  const headers = [
    'Project ID S&S', 'Project Name', 'Dpt Owner', 'Dpt Owner 3D', 'Description',
    'Start Date', 'Active', 'Status', 'Opex 2026', 'Opex rollup 2026'
  ];
  const listRule = validationList(['Draft', 'Go', 'Hold']);
  const checkRule = validationCheckbox();

  function putRow(sheet, rowNumber, values, formulas) {
    const line = [];
    for (let c = 0; c < values.length; c++) {
      const formula = formulas && formulas[c] ? formulas[c] : '';
      line.push({ v: formula ? '' : values[c], f: formula, dv: null });
    }
    sheet.cells[rowNumber - 1] = line;
  }

  putRow(main, 1, ['', '', '', '', '', '', '', '', 'Total', '']);
  putRow(main, 2, headerL1);
  putRow(main, 3, headerL2);
  putRow(main, 4, headers);

  projects.forEach((project, index) => {
    const rowNumber = 5 + index;
    const formula = '=I' + rowNumber;
    putRow(main, rowNumber, project);
    const line = main.cells[rowNumber - 1];
    line[6].dv = checkRule;
    line[7].dv = listRule;
    line[9] = { v: project[8], f: formula, dv: null };
  });
  workbook.sheets.push(main);

  if (withSystemSheets) addSystemSheets(workbook, 4);

  return workbook;
}

export function buildShiftedTopicWorkbook() {
  const workbook = {
    id: MASTER_ID,
    title: 'S&S Topics (shifted stand-in)',
    timeZone: 'Europe/Paris',
    sheets: []
  };
  const main = {
    workbook,
    name: 'S&S Projects Database',
    sheetId: 1419181878,
    hidden: false,
    maxRows: 1000,
    cells: [],
    merges: [
      { startRowIndex: 1, endRowIndex: 2, startColumnIndex: 12, endColumnIndex: 13 }
    ]
  };
  const headers = [
    'Notes', 'Topic type', 'Topic ID S&S', 'Topic Name', 'Dpt Owner 3D',
    'Project ID internal', 'Forum', 'Forum 2027', 'Funding Level 1', 'Funding Level 1 2027',
    'Status 2027', 'Group S&S level', 'Opex', 'Actuals', 'Commitments', 'Actuals next'
  ];
  const l1 = headers.map(() => '');
  const l2 = headers.map(() => '');
  l1[12] = 'BUDGET';
  l1[13] = 'BUDGET';
  l1[14] = 'BUDGET';
  l1[15] = 'BUDGET';
  l2[12] = '2\u00A0026';
  l2[13] = '2026';
  l2[14] = '2026';
  l2[15] = '2027';
  function putRow(sheet, rowNumber, values) {
    sheet.cells[rowNumber - 1] = values.map(value => ({ v: value, f: '', dv: null }));
  }
  putRow(main, 1, headers.map(() => ''));
  putRow(main, 2, l1);
  putRow(main, 3, l2);
  putRow(main, 4, headers);
  const typeRule = validationList(['Project', 'Operational']);
  const rows = [
    ['', 'Project', 'ES-0001', 'Cockpit lighting retrofit', 'ESA', 'INT-1', 'Aero', 'Later', 'Level A', 'Later A', 'Closed', 'Group X', 80, 15, 4, 99],
    ['', 'Operational', 'ES-0002', 'Cabin', 'ESV', 'INT-2', 'Cabin', 'Later', 'Level B', 'Later B', 'Open', 'Group Y', 20, 3, 1, 50],
    ['', 'Project', '', '', '', '', '', '', '', '', '', '', '', '', '', '']
  ];
  rows.forEach((row, index) => {
    putRow(main, 5 + index, row);
    main.cells[4 + index][1].dv = typeRule;
  });
  workbook.sheets.push(main);

  const snapshots = {
    workbook, name: '_SYS_SNAPSHOTS', sheetId: 2, hidden: true, maxRows: 100, cells: [], merges: []
  };
  putRow(snapshots, 1, ['MilestoneId', 'Label', 'Period', 'Order', 'Status', 'FileId', 'FileUrl', 'FrozenAt', 'FrozenBy', '', 'LastEsSeq']);
  putRow(snapshots, 2, ['OP', 'OP', 'January', 1, 'LOCKED', '', '', '', '', '', 2]);
  const users = {
    workbook, name: '_SYS_USERS', sheetId: 3, hidden: true, maxRows: 100, cells: [], merges: []
  };
  putRow(users, 1, ['Email', 'Role', 'Allowed3Digits', 'DisplayName', 'UpdatedAt']);
  putRow(users, 2, ['admin.deploy@airbus.com', 'ADMIN', 'ALL', 'Admin Deploy', '2026-01-01T00:00:00.000Z']);
  workbook.sheets.push(snapshots, users);
  return workbook;
}

/**
 * The column layout of the Airbus sheet, from test/fixtures/airbus-sheet-structure.csv.
 * Rows 1 to 4 are the sheet's own rows 1 to 4 as exported (totals, categories,
 * years, column titles, spacing and line breaks included). The topic rows are
 * fictional. A CSV export holds no merges, dropdowns or formulas, so those are
 * added below: merges follow the category blocks of rows 2 and 3, dropdowns sit
 * on the columns that hold list values, and four columns plus the totals row
 * carry formulas.
 */
export const AIRBUS_STRUCTURE_CSV = path.join(path.dirname(fileURLToPath(import.meta.url)), 'fixtures', 'airbus-sheet-structure.csv');

/**
 * The BUDGET tab of the same spreadsheet, from test/fixtures/airbus-budget-tab.csv.
 * Rows 1 to 4 are the tab's own header rows; the rows below are fictional, one
 * per funding line, so a topic can appear more than once. The app does not read
 * this tab: it sits in the stand-in so the tests see the workbook as it is.
 * Merges follow the blocks of rows 2 and 3, and Forum and the two Funding
 * columns carry the same dropdowns as on the master tab. Both are assumed.
 */
export const AIRBUS_BUDGET_CSV = path.join(path.dirname(fileURLToPath(import.meta.url)), 'fixtures', 'airbus-budget-tab.csv');
export const AIRBUS_BUDGET_SHEET_ID = 2001;
export const AIRBUS_FOOTPRINT_CSV = path.join(path.dirname(fileURLToPath(import.meta.url)), 'fixtures', 'airbus-footprint-tab.csv');
export const AIRBUS_FOOTPRINT_SHEET_ID = 2003;
// Fictional choices of the FOOTPRINT dropdowns.
export const FOOTPRINT_LISTS = {
  Region: ['Europe', 'Americas', 'Asia'],
  Country: ['France', 'Germany', 'Spain', 'Canada', 'Singapore'],
  Entity: ['Entity Alpha', 'Entity Beta', 'Entity Gamma', 'Entity Delta'],
  Site: ['Site North', 'Site South', 'Site East', 'Site West']
};
export const AIRBUS_FAQ_CSV = path.join(path.dirname(fileURLToPath(import.meta.url)), 'fixtures', 'airbus-faq-tab.csv');
export const AIRBUS_FAQ_SHEET_ID = 2002;

export function parseCsv(text) {
  const rows = [];
  let row = [];
  let field = '';
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') {
        field += '"';
        i += 1;
      } else if (ch === '"') {
        quoted = false;
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      quoted = true;
    } else if (ch === ',') {
      row.push(field);
      field = '';
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i += 1;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }
  if (field !== '' || row.length) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

function cleanHeader(label) {
  return String(label || '').replace(/\s+/g, ' ').trim();
}

const AIRBUS_LISTS = (() => {
  const yesNo = ['Yes', 'No'];
  const gates = ['G0', 'G1', 'G2', 'G3', 'G4', 'G5', 'G6', 'G7', 'G8', 'G9'];
  const forums = ['Forum Alpha', 'Forum Beta', 'Forum Gamma', 'Forum Delta', 'Forum Epsilon', 'Forum Zeta'];
  const statuses = ['To be checked', 'Under arbitration', 'Approved', 'Rejected'];
  const funding1 = ['Program', 'Sustaining'];
  const funding2 = ['Program Kestrel', 'Program Osprey', 'Sustaining'];
  return {
    'Topic type': ['Project', 'Operational'],
    'Operational impacts expected?': yesNo,
    'Financial impacts expected?': yesNo,
    'Any NRC to fund?': yesNo,
    'Any CAPEX for funding NRC?': yesNo,
    'Involvement of Work Councils/ Unions?': yesNo,
    'Impact on organization?': yesNo,
    'Impact on CES processes?': yesNo,
    'Management of suppliers packages?': yesNo,
    'Project duration expected?': ['< 1 year', '1-2 years', '> 2 years'],
    'Internal status ESx': ['Ongoing', 'On hold', 'Closed'],
    'Region': ['Europe', 'Americas', 'Asia'],
    'IM dpt needed (EI)': yesNo,
    'Methodology': ['Quality Gates', 'Agile'],
    'Methodology gate': gates,
    'Maturity harmonized': gates,
    'Forum': forums,
    'Status 2027': statuses,
    'Funding Level 1': funding1,
    'Funding Level 2': funding2,
    'Strategy 2035 Shift': ['Industrial', 'Business'],
    'S&S Priority': ['P1', 'P2', 'P3', 'N/A'],
    'Change effort (results of CM sizing tool) Simple (0/33%) | Important (33/66%) | Complex (66/100%)': ['Simple', 'Important', 'Complex'],
    '\u26A0 Reg. Veto': yesNo,
    'Forum 2028': forums,
    'Status 2028': statuses,
    'Funding Level 1 2028': funding1,
    'Funding Level 2 2028': funding2,
    'Arbitration Level 1': funding1,
    'Arbitration Level 2': funding2
  };
})();

const AIRBUS_FORMULAS = {
  'Project complexity score': r => '=COUNTIF(E' + r + ':N' + r + ',"Yes")',
  'Project complexity label': r => '=IF(P' + r + '>=5,"Complex",IF(P' + r + '>=3,"Important","Simple"))',
  'SCORE /100': r => '=ROUND((DR' + r + '*25+DS' + r + '*25+DT' + r + '*15+DU' + r + '*15+DV' + r + '*10+DW' + r + '*10)/5,0)',
  'Score Priority': r => '=IF(DX' + r + '>=70,"1 Absolute Priority",IF(DX' + r + '>=40,"2 High","3 Medium Priority"))'
};

function blockMerges(rowValues, rowIndex0, limits) {
  const merges = [];
  const starts = [];
  rowValues.forEach((value, c) => {
    if (cleanHeader(value)) starts.push(c);
  });
  starts.forEach((start, i) => {
    let end = i + 1 < starts.length ? starts[i + 1] : rowValues.length;
    const limit = limits ? limits.find(item => start >= item.start && start < item.end) : null;
    if (limit && end > limit.end) end = limit.end;
    if (end - start > 1) {
      merges.push({ startRowIndex: rowIndex0, endRowIndex: rowIndex0 + 1, startColumnIndex: start, endColumnIndex: end });
    }
  });
  return merges;
}

function airbusCellValue(text) {
  if (/^-?\d+(\.\d+)?$/.test(text)) return Number(text);
  const iso = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (iso) return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
  return text;
}

export function readAirbusStructure() {
  const rows = parseCsv(fs.readFileSync(AIRBUS_STRUCTURE_CSV, 'utf8'));
  return {
    totals: rows[0],
    categories: rows[1],
    years: rows[2],
    headers: rows[3],
    topics: rows.slice(4).filter(row => row.some(value => value !== ''))
  };
}

export function readAirbusBudgetTab() {
  const rows = parseCsv(fs.readFileSync(AIRBUS_BUDGET_CSV, 'utf8'));
  return {
    top: rows[0],
    title: rows[1],
    groups: rows[2],
    headers: rows[3],
    lines: rows.slice(4).filter(row => row.some(value => value !== ''))
  };
}

// Fictional choices of the BUDGET tab's "Type" dropdown (the line type).
export const BUDGET_LINE_TYPES = ['NRC OPEX', 'NRC CAPEX', 'RC', 'Savings', 'Revenues'];

function buildAirbusBudgetSheet(workbook) {
  const tab = readAirbusBudgetTab();
  const sheet = {
    workbook,
    name: 'BUDGET',
    sheetId: AIRBUS_BUDGET_SHEET_ID,
    hidden: false,
    maxRows: 1000,
    cells: [],
    merges: blockMerges(tab.title, 1, null).concat(blockMerges(tab.groups, 2, null))
  };
  [tab.top, tab.title, tab.groups, tab.headers].forEach((line, i) => putPlainRow(sheet, i + 1, line.slice()));
  const labels = tab.headers.map(cleanHeader);
  const rules = labels.map(label => {
    if (label === 'Type') return validationList(BUDGET_LINE_TYPES);
    return AIRBUS_LISTS[label] ? validationList(AIRBUS_LISTS[label]) : null;
  });
  tab.lines.forEach((values, index) => {
    sheet.cells[4 + index] = values.map((text, c) => ({ v: airbusCellValue(text), f: '', dv: rules[c] }));
  });
  return sheet;
}

export function readAirbusFaqTab() {
  const rows = parseCsv(fs.readFileSync(AIRBUS_FAQ_CSV, 'utf8'));
  return { top: rows[0], title: rows[1], groups: rows[2], headers: rows[3], entries: rows.slice(4).filter(row => row.some(value => value !== '')) };
}

// The FAQ tab: "FAQ" on rows 2 and 3, titles on row 4, one question per row.
function buildAirbusFaqSheet(workbook) {
  const tab = readAirbusFaqTab();
  const sheet = { workbook, name: 'FAQ', sheetId: AIRBUS_FAQ_SHEET_ID, hidden: false, maxRows: 1000, cells: [], merges: [] };
  [tab.top, tab.title, tab.groups, tab.headers].forEach((line, i) => putPlainRow(sheet, i + 1, line.slice()));
  tab.entries.forEach((values, index) => putPlainRow(sheet, 5 + index, values.slice()));
  return sheet;
}

export function readAirbusFootprintTab() {
  const rows = parseCsv(fs.readFileSync(AIRBUS_FOOTPRINT_CSV, 'utf8'));
  return { top: rows[0], title: rows[1], groups: rows[2], headers: rows[3], lines: rows.slice(4).filter(row => row.some(value => value !== '')) };
}

// The "Footprint" tab: "FOOTPRINT" on row 2, titles on row 4, one row per site
// of a topic. Region, Country, Entity and Site are dropdowns; dates are dates.
function buildAirbusFootprintSheet(workbook) {
  const tab = readAirbusFootprintTab();
  const sheet = {
    workbook, name: 'Footprint', sheetId: AIRBUS_FOOTPRINT_SHEET_ID, hidden: false, maxRows: 1000, cells: [],
    merges: blockMerges(tab.title, 1, null)
  };
  [tab.top, tab.title, tab.groups, tab.headers].forEach((line, i) => putPlainRow(sheet, i + 1, line.slice()));
  const rules = tab.headers.map(label => (FOOTPRINT_LISTS[label] ? validationList(FOOTPRINT_LISTS[label]) : null));
  tab.lines.forEach((values, index) => {
    sheet.cells[4 + index] = values.map((text, c) => {
      const isDate = tab.headers[c] === 'Deployment date' && /^\d{4}-\d{2}-\d{2}$/.test(text);
      const v = isDate ? new Date(Number(text.slice(0, 4)), Number(text.slice(5, 7)) - 1, Number(text.slice(8, 10))) : text;
      return { v, f: '', dv: rules[c], nf: isDate ? 'yyyy-mm-dd' : undefined };
    });
  });
  return sheet;
}

export function buildAirbusWorkbook({ withSystemSheets = true, topics, withBudgetTab = true, withFaqTab = true, withFootprintTab = true } = {}) {
  const structure = readAirbusStructure();
  const width = structure.headers.length;
  const workbook = {
    id: MASTER_ID,
    title: 'S&S Portfolio (Airbus structure, fictional topics)',
    timeZone: 'Europe/Paris',
    sheets: []
  };
  const l1Merges = blockMerges(structure.categories, 1, null);
  const l1Blocks = l1Merges.map(m => ({ start: m.startColumnIndex, end: m.endColumnIndex }));
  const main = {
    workbook,
    name: 'S&S Projects Database',
    sheetId: 1419181878,
    hidden: false,
    maxRows: 1000,
    cells: [],
    merges: l1Merges.concat(blockMerges(structure.years, 2, l1Blocks))
  };

  const labels = structure.headers.map(cleanHeader);
  const dataRows = topics || structure.topics;
  const firstData = 5;
  const lastData = firstData + dataRows.length - 1;

  const totals = structure.totals.map((text, c) => {
    const value = airbusCellValue(text);
    if (typeof value !== 'number') return { v: value, f: '', dv: null };
    const letter = numberToCol(c + 1);
    return { v: value, f: '=SUM(' + letter + firstData + ':' + letter + ')', dv: null };
  });
  main.cells[0] = totals;
  [structure.categories, structure.years, structure.headers].forEach((line, i) => {
    putPlainRow(main, i + 2, line.slice());
  });

  const rules = labels.map(label => (AIRBUS_LISTS[label] ? validationList(AIRBUS_LISTS[label]) : null));
  dataRows.forEach((values, index) => {
    const rowNumber = firstData + index;
    const line = [];
    for (let c = 0; c < width; c++) {
      const text = values[c] == null ? '' : values[c];
      const value = typeof text === 'string' ? airbusCellValue(text) : text;
      const formula = AIRBUS_FORMULAS[labels[c]] ? AIRBUS_FORMULAS[labels[c]](rowNumber) : '';
      line.push({ v: value, f: formula, dv: rules[c] });
    }
    main.cells[rowNumber - 1] = line;
  });
  if (lastData < firstData) {
    main.cells[4] = labels.map((_label, c) => ({ v: '', f: '', dv: rules[c] }));
  }
  workbook.sheets.push(main);
  if (withBudgetTab) workbook.sheets.push(buildAirbusBudgetSheet(workbook));
  if (withFootprintTab) workbook.sheets.push(buildAirbusFootprintSheet(workbook));
  if (withFaqTab) workbook.sheets.push(buildAirbusFaqSheet(workbook));

  if (withSystemSheets) {
    const seq = dataRows.reduce((max, row) => {
      const m = String(row[0] || '').match(/^ES-(\d+)$/);
      return m ? Math.max(max, Number(m[1])) : max;
    }, 0);
    addSystemSheets(workbook, seq);
  }
  return workbook;
}

export const SAMPLE_PROJECTS = [
  ['ES-0001', 'Main rotor', 'ESV', 'ESV', 'Blade program', '2026-01-15', true, 'Go', 100],
  ['ES-0002', 'Avionics', 'ESA', 'ESA', 'Cockpit suite', '2026-02-02', false, 'Draft', 40],
  ['ES-0004', 'Training rigs', 'EST', 'EST', 'Simulator', '2026-03-03', true, 'Hold', 10]
];
