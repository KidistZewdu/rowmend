import test from 'node:test';
import assert from 'node:assert/strict';
import { read, write, utils } from 'xlsx';
import { readCSV, importFile, toCSV, toWorkbook, rowsForExport, changesToCSV } from '../src/files.js';
import { adaptRules, applyFixBatch, batchSuggestions, checkSheet, editCell, removeDuplicate, undoChange } from '../src/model.js';

test('applies and undoes only reviewed changes', () => {
  const { sheets: [sheet] } = readCSV('inventory.csv',
    'Record ID,Item,Category,Review date\nA01, Lamp,Facilities,2026-12-01\nA02,Desk,facilities,\nA03,Tray,Facilities,2026-12-02\nA03,Tray,Facilities,2026-12-02\nA01,Other,Facilities,2026-12-03\n');
  const issues = checkSheet(sheet);
  assert.deepEqual(issues.map(issue => issue.rule).sort(), ['category','duplicate','duplicate','required','whitespace']);
  const spacing = issues.find(issue => issue.rule === 'whitespace');
  assert.equal(spacing.row, 2);
  assert.equal(editCell(sheet, spacing.row, spacing.column, spacing.proposed, 'Extra spaces'), true);
  assert.equal(checkSheet(sheet).some(issue => issue.rule === 'whitespace'), false);
  const duplicate = checkSheet(sheet).find(issue => issue.canRemove);
  const conflict = checkSheet(sheet).find(issue => issue.rule === 'duplicate' && !issue.canRemove);
  assert.equal(removeDuplicate(sheet, conflict), false);
  assert.equal(removeDuplicate(sheet, duplicate), true);
  assert.equal(sheet.rows.some(row => row.number === duplicate.row), false);
  assert.match(changesToCSV([sheet]), /Removed identical row/);
  assert.equal(undoChange(sheet), true);
  assert.equal(sheet.rows.some(row => row.number === duplicate.row), true);
  assert.equal(undoChange(sheet), true);
  assert.equal(sheet.rows[0].cells[1], ' Lamp');
});

test('saved rules match normalized headers and identify missing columns', () => {
  const {rules,missing} = adaptRules({
    name:'Monthly inventory', duplicateKey:'Record ID', required:['Review date','Stock'],
    categories:['Category'], trim:true,
  }, ['Item','record id','Category','Stock']);
  assert.equal(rules.duplicateKey, 'record id');
  assert.deepEqual(rules.required, ['Stock']);
  assert.deepEqual(missing, ['Review date']);
});

test('CSV preserves quoted fields and leading zeros, and exports risky strings as text', () => {
  const { sheets: [sheet] } = readCSV('numbers.csv', '\ufeffID,Note,Amount\r\n001,"One, two",0\r\n002,"multi\nline",-12\r\n');
  assert.deepEqual(sheet.rows.map(row => row.cells), [['001','One, two','0'], ['002','multi\nline','-12']]);
  const safe = toCSV([...rowsForExport(sheet), ['003','=1+1','-5'], ['004','＋SUM(1)','@literal']]);
  assert.match(safe, /001,"One, two",0/);
  assert.match(safe, /003,'=1\+1,-5/);
  assert.match(safe, /004,'＋SUM\(1\),'@literal/);
});

test('reads XLSX sheet names, physical row numbers and scalar types, then exports value-only XLSX', () => {
  const book = utils.book_new();
  const inventory = utils.aoa_to_sheet([[],['Record ID','Stock','Comment'],['001',0,'=1+1'],['002',2,true]]);
  utils.book_append_sheet(book, inventory, 'Inventory');
  utils.book_append_sheet(book, utils.aoa_to_sheet([['Day'], [new Date('2026-12-03T00:00:00Z')]], { cellDates: true }), 'Dates');
  const bytes = write(book, { type: 'array', bookType: 'xlsx' });
  const imported = importFile('inventory.xlsx', bytes);
  assert.deepEqual(imported.sheets.map(sheet => sheet.name), ['Inventory','Dates']);
  assert.deepEqual(imported.sheets[0].rows.map(row => row.number), [3,4]);
  assert.deepEqual(imported.sheets[0].rows[0].cells, ['001',0,'=1+1']);
  assert.equal(imported.sheets[1].rows[0].cells[0].toISOString().slice(0,10), '2026-12-03');

  const output = read(toWorkbook(imported.sheets), { type:'array', cellDates:true });
  assert.equal(output.Sheets.Inventory.C2.t, 's');
  assert.equal(output.Sheets.Inventory.C2.f, undefined);
  assert.equal(output.Sheets.Inventory.C2.v, '=1+1');
  assert.equal(output.Sheets.Inventory.B2.v, 0);
  assert.equal(output.Sheets.Inventory.C3.v, true);
  assert.equal(output.Sheets.Dates.A2.v.toISOString().slice(0,10), '2026-12-03');
});

test('rejects unsupported files and workbooks outside the size limits', () => {
  assert.throws(() => importFile('notes.txt', new ArrayBuffer(0)), /CSV|csv/);
  assert.throws(() => importFile('bad.xlsx', new ArrayBuffer(4)), /valid/);
  assert.throws(() => readCSV('blank.csv', '\n'), /no headers/);
  assert.throws(() => readCSV('wide.csv', Array(81).fill('A').join(',')), /80 columns/);
  const book = utils.book_new();
  const rows = [['Record ID'], ...Array.from({ length: 5001 }, (_, index) => [index])];
  utils.book_append_sheet(book, utils.aoa_to_sheet(rows), 'Too many rows');
  const bytes = write(book, { type:'array', bookType:'xlsx' });
  assert.throws(() => importFile('oversize.xlsx', bytes), /review limits/);
});



test('batch applies only selected suggestions, prefers the combined fix, and undoes them together', () => {
  const { sheets: [sheet] } = readCSV('batch.csv', [
    'Record ID,Item,Category,Review date',
    'A01,Lamp,Facilities,2026-12-01',
    'A02, Desk, facilities ,',
    'A03, Tray,Facilities,2026-12-02',
    'A03, Tray,Facilities,2026-12-02',
  ].join('\n'));
  editCell(sheet, 2, 1, 'Desk lamp');
  const allIssues = checkSheet(sheet);
  const rowIssues = allIssues.filter(issue => issue.row === 3);
  const missing = rowIssues.find(issue => issue.rule === 'required');
  const duplicate = allIssues.find(issue => issue.rule === 'duplicate');
  const suggestions = batchSuggestions(allIssues);
  assert.equal(suggestions.find(issue => issue.row === 3 && issue.column === 2).proposed, 'Facilities');
  assert.equal(suggestions.filter(issue => issue.row === 3 && issue.column === 2).length, 1);

  const selected = suggestions.filter(issue => issue.row === 3).map(issue => issue.id);
  assert.equal(applyFixBatch(sheet, [...selected, missing.id, duplicate.id]), 2);
  assert.deepEqual(sheet.rows[1].cells, ['A02','Desk','Facilities','']);
  assert.equal(sheet.rows.length, 4);
  assert.equal(sheet.rows[2].cells[1], ' Tray');
  assert.match(changesToCSV([sheet]), /Inconsistent label \(batch\)/);
  assert.equal(undoChange(sheet), true);
  assert.deepEqual(sheet.rows[1].cells, ['A02',' Desk',' facilities ','']);
  assert.equal(sheet.rows[0].cells[1], 'Desk lamp');
  assert.equal(sheet.changes.length, 1);
});
