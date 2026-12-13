import { parse } from 'csv-parse/browser/esm/sync';
import { read, write, utils } from 'xlsx';
import { limits, makeSheet, displayValue } from './model.js';

export function readCSV(name, text) {
  const records = parse(text, { bom: true, relax_column_count: true, max_record_size: 120000 });
  const sheet = makeSheet('Data', records);
  if (!sheet) throw new Error('This file has no headers or records to check.');
  return { name, sheets: [sheet] };
}

export function readWorkbook(name, bytes) {
  const book = read(bytes, { type: 'array', cellDates: true, cellFormula: false, sheetRows: limits.rows + 2 });
  if (book.SheetNames.length > limits.sheets) throw new Error('Choose a workbook with up to 12 worksheets.');
  let totalCells = 0;
  const sheets = book.SheetNames.flatMap(sheetName => {
    const page = book.Sheets[sheetName];
    if (!page?.['!ref']) return [];
    const range = utils.decode_range(page['!fullref'] ?? page['!ref']);
    const width = range.e.c - range.s.c + 1;
    const height = range.e.r - range.s.r + 1;
    totalCells += width * height;
    if (width > limits.columns || height > limits.rows + 1 || totalCells > limits.cells) {
      throw new Error('This workbook exceeds the review limits. Use up to 5,000 rows and 80 columns per sheet, and 300,000 cells in total.');
    }
    const records = utils.sheet_to_json(page, { header: 1, raw: true, defval: null, blankrows: true });
    const sheet = makeSheet(sheetName, records, range.s.r + 1);
    return sheet ? [sheet] : [];
  });
  if (!sheets.length) throw new Error('This workbook has no headers or records to check.');
  return { name, sheets };
}

export function importFile(name, bytes) {
  const extension = name.split('.').at(-1).toLowerCase();
  if (bytes.byteLength > limits.bytes) throw new Error('Choose a file up to 5 MB.');
  if (extension === 'csv') {
    const data = new Uint8Array(bytes);
    const encoding = data[0] === 0xff && data[1] === 0xfe ? 'utf-16le'
      : data[0] === 0xfe && data[1] === 0xff ? 'utf-16be' : 'utf-8';
    return readCSV(name, new TextDecoder(encoding, { fatal: true }).decode(data));
  }
  if (extension === 'xlsx') {
    const signature = new Uint8Array(bytes, 0, Math.min(4, bytes.byteLength));
    if (signature[0] !== 0x50 || signature[1] !== 0x4b || signature[2] !== 0x03 || signature[3] !== 0x04) {
      throw new Error('Choose a valid .xlsx workbook.');
    }
    return readWorkbook(name, bytes);
  }
  throw new Error('Choose a .csv or .xlsx file.');
}

function csvCell(value) {
  let text = displayValue(value);
  if (typeof value === 'string') {
    const normalized = value.normalize('NFKC');
    const literalNumber = /^\s*[+-]?\d+(?:\.\d+)?\s*$/.test(normalized);
    if (/^[\t\r\n]/.test(normalized) || (!literalNumber && /^\s*[=+\-@]/.test(normalized))) text = "'" + text;
  }
  return /[,"\r\n]/.test(text) ? '"' + text.replaceAll('"', '""') + '"' : text;
}

export function toCSV(rows) {
  return '\ufeff' + rows.map(row => row.map(csvCell).join(',')).join('\r\n') + '\r\n';
}

export function rowsForExport(sheet) {
  return [sheet.sourceHeaders, ...sheet.rows.map(row => row.cells)];
}

export function toWorkbook(sheets) {
  const book = utils.book_new();
  for (const sheet of sheets) {
    utils.book_append_sheet(book, utils.aoa_to_sheet(rowsForExport(sheet), { cellDates: true }), sheet.name);
  }
  return write(book, { type: 'array', bookType: 'xlsx', compression: true });
}

export function changesToCSV(sheets) {
  const rows = [['Sheet', 'Row', 'Column', 'Before', 'After', 'Change']];
  for (const sheet of sheets) {
    for (const change of sheet.changes) {
      rows.push(change.kind === 'edit'
        ? [sheet.name, change.number, sheet.headers[change.column], change.previous, change.next, change.reason]
        : [sheet.name, change.number, '', '', '', change.reason + ' (matches row ' + change.matchingRow + ')']);
    }
  }
  return toCSV(rows);
}
