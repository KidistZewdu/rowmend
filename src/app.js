import './styles.css';
import sampleText from './inventory-check.csv?raw';
import { changesToCSV, readCSV, rowsForExport, toCSV, toWorkbook } from './files.js';
import { adaptRules, applyFixBatch, batchSuggestions, checkSheet, displayValue, editCell, limits, removeDuplicate, ruleLabels, undoChange } from './model.js';
import { batchPanel, changePanel, frame, pageSize, review, rulesPanel } from './view.js';

const app = document.querySelector('#app');
const fileInput = document.querySelector('#file-picker');
const exportDialog = document.querySelector('#export-dialog');
const batchDialog = document.querySelector('#batch-dialog');
const batchContent = document.querySelector('#batch-content');
const notice = document.querySelector('#notice');
const profilesKey = 'rowmend.rule-sets';
let profiles = readProfiles();
let noticeTimer;
let issues = [];
let batchReview;
const state = {
  workbook: readCSV('inventory-check.csv', sampleText),
  sample: true,
  view: 'review',
  sheetIndex: 0,
  page: 0,
  onlyIssues: false,
  selection: undefined,
  loading: false,
};

function readProfiles() {
  try {
    const saved = JSON.parse(localStorage.getItem(profilesKey) ?? '[]');
    if (!Array.isArray(saved)) return [];
    return saved.filter(profile => profile && typeof profile.name === 'string'
      && typeof profile.duplicateKey === 'string' && typeof profile.trim === 'boolean'
      && Array.isArray(profile.required) && profile.required.every(label => typeof label === 'string')
      && Array.isArray(profile.categories) && profile.categories.every(label => typeof label === 'string'));
  } catch {
    return [];
  }
}

function sheet() {
  return state.workbook.sheets[state.sheetIndex];
}

function tell(message, isError = false) {
  notice.textContent = message;
  notice.dataset.error = String(isError);
  notice.hidden = false;
  clearTimeout(noticeTimer);
  noticeTimer = setTimeout(() => { notice.hidden = true; }, isError ? 6500 : 4200);
}

function currentIssue() {
  return issues.find(issue => issue.id === state.selection?.issueId)
    ?? issues.find(issue => issue.row === state.selection?.row && issue.column === state.selection?.column);
}

function showRow(number) {
  const flaggedRows = new Set(issues.map(issue => issue.row));
  if (state.onlyIssues && !flaggedRows.has(number)) state.onlyIssues = false;
  const rows = state.onlyIssues ? sheet().rows.filter(row => flaggedRows.has(row.number)) : sheet().rows;
  const index = rows.findIndex(row => row.number === number);
  if (index >= 0) state.page = Math.floor(index / pageSize);
}

function selectIssue(issue) {
  if (!issue) return;
  state.selection = { row: issue.row, column: issue.column, issueId: issue.id };
  showRow(issue.row);
}

function render(focus = '') {
  const current = sheet();
  issues = checkSheet(current);
  if (state.selection && !current.rows.some(row => row.number === state.selection.row)) state.selection = undefined;
  if (!state.selection && issues.length) selectIssue(issues[0]);
  const rowCount = state.onlyIssues ? new Set(issues.map(issue => issue.row)).size : current.rows.length;
  state.page = Math.min(state.page, Math.max(0, Math.ceil(rowCount / pageSize) - 1));
  const body = state.view === 'rules' ? rulesPanel(current, profiles)
    : state.view === 'changes' ? changePanel(current, state.workbook) : review(state, current, issues, currentIssue(), batchSuggestions(issues).length);
  app.innerHTML = frame(state, body);
  if (focus) app.querySelector(focus)?.focus();
}

function confirmReplacement() {
  return !state.workbook.sheets.some(current => current.changes.length)
    || window.confirm('Replace the current review? Export your changes first if you want to keep them.');
}

function setWorkbook(workbook, sample = false) {
  Object.assign(state, { workbook, sample, view: 'review', sheetIndex: 0, page: 0, onlyIssues: false, selection: undefined });
}

async function importSpreadsheet(file) {
  if (!file || state.loading) return;
  if (!/\.(csv|xlsx)$/i.test(file.name)) { tell('Choose a CSV or XLSX file.', true); return; }
  if (file.size > limits.bytes) { tell('Choose a file up to 5 MB.', true); return; }
  state.loading = true;
  render();
  let worker;
  let timeout;
  let imported = false;
  try {
    const bytes = await file.arrayBuffer();
    worker = new Worker(new URL('./import-worker.js', import.meta.url), { type: 'module' });
    const workbook = await new Promise((resolve, reject) => {
      timeout = setTimeout(() => reject(new Error('Reading took too long. Try a smaller spreadsheet.')), 15000);
      worker.onmessage = ({ data }) => data.error ? reject(new Error(data.error)) : resolve(data.workbook);
      worker.onerror = () => reject(new Error('The spreadsheet reader could not start.'));
      worker.postMessage({ name: file.name, bytes }, [bytes]);
    });
    if (confirmReplacement()) {
      setWorkbook(workbook);
      imported = true;
      tell('Spreadsheet opened. Review the flagged cells.');
    }
  } catch (error) {
    tell('Could not open this file. ' + error.message, true);
  } finally {
    clearTimeout(timeout);
    worker?.terminate();
    state.loading = false;
    render(imported ? '#workspace' : '[data-open-file]');
  }
}

function filename() {
  return state.workbook.name.replace(/\.[^.]+$/, '').replace(/[^\p{L}\p{N}_-]+/gu, '-').replace(/^-+|-+$/g, '') || 'spreadsheet';
}

function download(data, name, type) {
  const blobUrl = URL.createObjectURL(new Blob([data], { type }));
  const link = document.createElement('a');
  link.href = blobUrl;
  link.download = name;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(blobUrl), 1200);
}

function exportData(format) {
  try {
    if (format === 'xlsx') {
      download(toWorkbook(state.workbook.sheets), filename() + '-reviewed.xlsx',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    } else {
      download(toCSV(rowsForExport(sheet())), filename() + '-reviewed.csv', 'text/csv;charset=utf-8');
    }
    exportDialog.close();
    tell('Export prepared.');
  } catch {
    tell('Could not export this spreadsheet.', true);
  }
}

function filteredFixes() {
  return batchReview.rule ? batchReview.fixes.filter(fix => fix.rule === batchReview.rule) : batchReview.fixes;
}

function updateBatchSelection(filtered) {
  const matchingSelected = filtered.filter(fix => batchReview.selected.has(fix.id)).length;
  const selectAll = batchDialog.querySelector('#batch-select-all');
  selectAll.checked = filtered.length > 0 && matchingSelected === filtered.length;
  selectAll.indeterminate = matchingSelected > 0 && matchingSelected < filtered.length;
  batchDialog.querySelector('#batch-selected').textContent = batchReview.selected.size.toLocaleString() + ' selected';
  batchDialog.querySelector('[data-apply-batch]').disabled = batchReview.selected.size === 0;
}

function renderBatch(focus = '') {
  const filtered = filteredFixes();
  batchContent.innerHTML = batchPanel(sheet(), batchReview, filtered);
  updateBatchSelection(filtered);
  if (focus) {
    const target = batchContent.querySelector(focus);
    (target && !target.disabled ? target : batchContent.querySelector('.batch-table')).focus();
  }
}

function afterChange(message) {
  const remaining = checkSheet(sheet());
  const atRow = state.selection?.row ?? 0;
  const next = remaining.find(item => item.row >= atRow) ?? remaining[0];
  if (next) {
    issues = remaining;
    selectIssue(next);
  }
  render('#issue-heading');
  tell(message);
}

app.addEventListener('click', event => {
  const button = event.target.closest('button');
  if (!button) return;
  if (button.dataset.view) {
    state.view = button.dataset.view;
    render('#workspace');
  } else if (button.hasAttribute('data-open-file')) {
    fileInput.click();
  } else if (button.hasAttribute('data-load-sample')) {
    if (state.loading || !confirmReplacement()) return;
    setWorkbook(readCSV('inventory-check.csv', sampleText), true);
    render('#workspace');
  } else if (button.hasAttribute('data-open-export')) {
    document.querySelector('#export-summary').textContent =
      'Excel includes all worksheets. CSV includes the current sheet. ' +
      (issues.length ? 'The current sheet has ' + issues.length + (issues.length === 1 ? ' open issue.' : ' open issues.') : 'The current sheet has no open issues.');
    exportDialog.showModal();
  } else if (button.hasAttribute('data-open-batch')) {
    const fixes = batchSuggestions(issues);
    if (!fixes.length) return;
    batchReview = { fixes, selected: new Set(), rule: '', page: 0 };
    renderBatch();
    batchDialog.showModal();
  } else if (button.dataset.filter) {
    state.onlyIssues = button.dataset.filter === 'issues';
    state.page = 0;
    render('[data-filter="' + button.dataset.filter + '"]');
  } else if (button.dataset.page) {
    state.page += Number(button.dataset.page);
    const selector = '[data-page="' + button.dataset.page + '"]';
    render(selector);
    if (app.querySelector(selector)?.disabled) app.querySelector('.table-scroll').focus();
  } else if (button.hasAttribute('data-cell')) {
    state.selection = { row: Number(button.dataset.row), column: Number(button.dataset.column) };
    render('#issue-heading');
  } else if (button.dataset.issueStep) {
    const index = issues.findIndex(item => item.id === currentIssue()?.id);
    selectIssue(issues[index + Number(button.dataset.issueStep)]);
    render('#issue-heading');
  } else if (button.dataset.showRow) {
    const issue = currentIssue();
    state.selection = { row: Number(button.dataset.showRow), column: issue.column };
    showRow(state.selection.row);
    render('#issue-heading');
  } else if (button.hasAttribute('data-apply-fix')) {
    const issue = currentIssue();
    if (issue?.proposed !== undefined && editCell(sheet(), issue.row, issue.column, issue.proposed, ruleLabels[issue.rule])) {
      afterChange('Fix applied.');
    }
  } else if (button.hasAttribute('data-remove-row')) {
    if (removeDuplicate(sheet(), currentIssue())) afterChange('Duplicate row removed. You can undo it in Changes.');
  } else if (button.hasAttribute('data-undo')) {
    const wasBatch = Boolean(sheet().changes.at(-1)?.batch);
    if (undoChange(sheet())) {
      tell(wasBatch ? 'Last batch undone.' : 'Last change undone.');
      render('[data-undo]');
    }
  } else if (button.hasAttribute('data-change-log')) {
    download(changesToCSV(state.workbook.sheets), filename() + '-changes.csv', 'text/csv;charset=utf-8');
    tell('Change log prepared.');
  }
});

app.addEventListener('submit', event => {
  const form = event.target;
  if (!['edit-form', 'rules-form'].includes(form.id)) return;
  event.preventDefault();
  const data = new FormData(form);
  const current = sheet();
  if (form.id === 'edit-form') {
    const { row, column } = state.selection;
    const record = current.rows.find(item => item.number === row);
    const value = String(data.get('value') ?? '');
    const original = record.cells[column];
    if (value === displayValue(original)) { tell('The value is unchanged.'); return; }
    const next = value === '' ? null : typeof original === 'number' && value.trim() !== '' && Number.isFinite(Number(value))
      ? Number(value) : value;
    if (editCell(current, row, column, next)) afterChange('Value saved.');
    return;
  }

  const name = String(data.get('profileName') ?? '').trim();
  const duplicate = data.get('duplicate');
  const nextRules = {
    name,
    duplicateKey: duplicate === '' ? '' : current.headers[Number(duplicate)] ?? '',
    required: data.getAll('required').map(index => current.headers[Number(index)]).filter(Boolean),
    categories: data.getAll('categories').map(index => current.headers[Number(index)]).filter(Boolean),
    trim: data.has('trim'),
  };
  const save = event.submitter?.value === 'save';
  if (save && !name) { tell('Enter a name for this rule set.', true); form.querySelector('#profile-name').focus(); return; }
  if (save) {
    const updated = [...profiles.filter(profile => profile.name.toLowerCase() !== name.toLowerCase()), nextRules];
    try {
      localStorage.setItem(profilesKey, JSON.stringify(updated));
      profiles = updated;
    } catch {
      tell('The browser could not save this rule set.', true);
      return;
    }
  }
  current.rules = nextRules;
  state.view = 'review';
  state.selection = undefined;
  state.page = 0;
  render('#workspace');
  tell(save ? 'Rule set saved and applied.' : 'Checks updated.');
});

app.addEventListener('change', event => {
  const target = event.target;
  if (target.id === 'sheet-picker') {
    state.sheetIndex = Number(target.value);
    state.selection = undefined;
    state.page = 0;
    render('#sheet-picker');
  }
  if (target.id === 'saved-rules' && target.value !== '') {
    const profile = profiles[Number(target.value)];
    if (!profile) return;
    const { rules, missing } = adaptRules(profile, sheet().headers);
    sheet().rules = rules;
    state.selection = undefined;
    state.page = 0;
    render('#saved-rules');
    tell(missing.length ? 'Applied matching columns. Missing columns: ' + missing.join(', ') + '.' : 'Saved rule set applied.');
  }
});

fileInput.addEventListener('change', () => {
  const file = fileInput.files[0];
  fileInput.value = '';
  void importSpreadsheet(file);
});
exportDialog.addEventListener('click', event => {
  const format = event.target.closest('[data-export]')?.dataset.export;
  if (format) exportData(format);
});

batchDialog.addEventListener('change', event => {
  if (!batchReview) return;
  const target = event.target;
  if (target.id === 'batch-filter') {
    batchReview.rule = target.value;
    batchReview.page = 0;
    renderBatch('#batch-filter');
    return;
  }
  const filtered = filteredFixes();
  if (target.id === 'batch-select-all') {
    for (const { id } of filtered) {
      if (target.checked) batchReview.selected.add(id);
      else batchReview.selected.delete(id);
    }
    for (const item of batchDialog.querySelectorAll('[data-batch-item]')) {
      item.checked = batchReview.selected.has(item.value);
    }
  } else if (target.hasAttribute('data-batch-item')) {
    if (target.checked) batchReview.selected.add(target.value);
    else batchReview.selected.delete(target.value);
  }
  updateBatchSelection(filtered);
});

batchDialog.addEventListener('click', event => {
  const button = event.target.closest('button');
  if (!button || !batchReview) return;
  if (button.hasAttribute('data-cancel-batch')) batchDialog.close();
  else if (button.dataset.batchPage) {
    batchReview.page += Number(button.dataset.batchPage);
    renderBatch('[data-batch-page="' + button.dataset.batchPage + '"]');
  } else if (button.hasAttribute('data-apply-batch')) {
    const count = applyFixBatch(sheet(), batchReview.selected);
    batchDialog.close();
    if (count) afterChange(count === 1 ? '1 fix applied.' : count.toLocaleString() + ' fixes applied as one batch.');
  }
});
batchDialog.addEventListener('close', () => { batchReview = undefined; });

render();
