import { displayValue, ruleLabels } from './model.js';

export const pageSize = 9;

function html(value) {
  return String(value ?? '').replace(/[&<>"']/g, char => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;',
  })[char]);
}

function cellText(value) {
  return html(displayValue(value)) || '<span class="empty-cell">Empty</span>';
}

function navButton(name, label, icon, current) {
  return `<button type="button" class="nav-button" data-view="${name}" aria-current="${current === name ? 'page' : 'false'}"><span aria-hidden="true">${icon}</span>${label}</button>`;
}

export function frame(state, body) {
  const sheet = state.workbook.sheets[state.sheetIndex];
  const title = state.view === 'review' ? 'Review spreadsheet' : state.view === 'rules' ? 'Rule sets' : 'Change history';
  return `<div class="layout">
    <aside class="sidebar">
      <div class="brand"><span class="brand-mark" aria-hidden="true"><i></i><i></i><i></i><i></i></span><span>RowMend</span></div>
      <nav aria-label="Workspace">
        ${navButton('review','Review','▤',state.view)}
        ${navButton('rules','Rule sets','☷',state.view)}
        ${navButton('changes','Changes','↶',state.view)}
      </nav>
      <div class="sidebar-footer"><span aria-hidden="true"></span> Files stay in this browser</div>
    </aside>
    <main id="workspace" tabindex="-1">
      <header class="workspace-heading">
        <div><h1>${title}</h1><p class="file-name">${html(state.workbook.name)} ${state.sample ? '<span class="sample-label">Sample file</span>' : ''}</p></div>
        <div class="heading-buttons">
          <button type="button" class="text-button" data-load-sample>Load sample</button>
          <button type="button" class="button secondary" data-open-file ${state.loading ? 'disabled' : ''}>${state.loading ? 'Reading file…' : 'Open file'}</button>
          <button type="button" class="button primary" data-open-export>Export data</button>
        </div>
      </header>
      ${state.workbook.sheets.length > 1 ? `<div class="sheet-control"><label for="sheet-picker">Worksheet</label><select id="sheet-picker">${state.workbook.sheets.map((item,index) =>
        `<option value="${index}" ${index === state.sheetIndex ? 'selected' : ''}>${html(item.name)}</option>`).join('')}</select></div>` : ''}
      ${body}
      <footer class="workspace-footer">${html(sheet.rules.name || 'Current checks')} · ${html(sheet.name)}</footer>
    </main>
  </div>`;
}

function summary(sheet, issues) {
  const stats = [
    ['Rows checked', sheet.rows.length, ''],
    ['Open issues', issues.length, 'metric-issues'],
    ['Changes applied', sheet.changes.length, 'metric-changes'],
  ];
  return `<dl class="summary">${stats.map(([label,count,style]) => `<div class="metric ${style}">
    <dt>${label}</dt><dd>${count.toLocaleString()}</dd></div>`).join('')}</dl>`;
}

function grid(state, sheet, issues, availableFixes) {
  const flagged = new Map();
  for (const issue of issues) flagged.set(issue.row + '-' + issue.column, issue);
  const issueRows = new Set(issues.map(issue => issue.row));
  const rows = state.onlyIssues ? sheet.rows.filter(row => issueRows.has(row.number)) : sheet.rows;
  const totalPages = Math.max(1, Math.ceil(rows.length / pageSize));
  const page = Math.min(state.page, totalPages - 1);
  const shown = rows.slice(page * pageSize, (page + 1) * pageSize);

  return `<section class="panel table-panel" aria-labelledby="table-heading">
    <div class="panel-toolbar">
      <h2 id="table-heading">Spreadsheet</h2>
      <div class="review-tools">
        <div class="filter" role="group" aria-label="Filter rows">
          <button type="button" data-filter="all" aria-pressed="${!state.onlyIssues}">All rows</button>
          <button type="button" data-filter="issues" aria-pressed="${state.onlyIssues}">With issues</button>
        </div>
        <button class="button secondary" type="button" data-open-batch ${!availableFixes || state.loading ? 'disabled' : ''}>Batch fixes</button>
      </div>
    </div>
    <div class="table-scroll" tabindex="0" role="region" aria-label="Spreadsheet rows">
      <table><thead><tr><th scope="col">Row</th>${sheet.headers.map(header => `<th scope="col">${html(header)}</th>`).join('')}</tr></thead>
        <tbody>${shown.map(row => `<tr><th scope="row">${row.number}</th>${row.cells.map((value,column) => {
          const flag = flagged.get(row.number + '-' + column);
          const selected = state.selection?.row === row.number && state.selection.column === column;
          return `<td class="${selected ? 'cell-active' : flag ? 'cell-flagged' : ''}"><button type="button" data-cell data-row="${row.number}" data-column="${column}" aria-label="${html('Row ' + row.number + ', ' + sheet.headers[column] + ': ' + (displayValue(value) || 'empty') + (flag ? ', ' + ruleLabels[flag.rule] : ''))}" aria-pressed="${selected}">
            ${cellText(value)}${flag ? '<span class="cell-dot" aria-hidden="true"></span>' : ''}
          </button></td>`;
        }).join('')}</tr>`).join('')}</tbody></table>
      ${shown.length ? '' : `<p class="empty">${state.onlyIssues ? 'No rows with open issues.' : 'This sheet has no data rows.'}</p>`}
    </div>
    <div class="table-footer"><span>${shown.length ? `${page * pageSize + 1}–${page * pageSize + shown.length} of ${rows.length.toLocaleString()} rows` : '0 rows'}</span>
      <div class="pagination"><button type="button" class="button secondary" data-page="-1" ${page === 0 ? 'disabled' : ''} aria-label="Previous table page">‹</button>
      <button type="button" class="button secondary" data-page="1" ${page + 1 >= totalPages ? 'disabled' : ''} aria-label="Next table page">›</button></div>
    </div></section>`;
}

function explanation(issue) {
  if (issue.rule === 'required') return 'This column is required. Add the missing value if you know it.';
  if (issue.rule === 'whitespace') return 'This value has spaces at the start or end.';
  if (issue.rule === 'category') return 'The suggested label matches the most common spelling and capitalization in this column.';
  return issue.canRemove ? 'This row is identical to row ' + issue.matchingRow + '. You can remove the duplicate.'
    : 'Row ' + issue.matchingRow + ' uses the same key with different data. Review both rows before editing.';
}

function inspector(state, sheet, issues, activeIssue) {
  const selected = state.selection;
  const row = sheet.rows.find(item => item.number === selected?.row);
  const issueIndex = activeIssue ? issues.findIndex(issue => issue.id === activeIssue.id) : -1;
  const column = selected?.column;
  const current = row?.cells[column];
  const hasSuggestion = activeIssue?.proposed !== undefined;
  const previousDisabled = issueIndex <= 0;
  const nextDisabled = !issues.length || issueIndex === issues.length - 1;
  return `<aside class="panel inspector" aria-labelledby="issue-heading">
    <div class="panel-toolbar inspector-toolbar"><h2 id="issue-heading" tabindex="-1">${activeIssue || issues.length ? 'Issue review' : 'Cell details'}</h2>
      <div class="issue-nav">
        <button class="button secondary" type="button" data-issue-step="-1" aria-label="Previous issue" ${previousDisabled ? 'disabled' : ''}>‹</button>
        <button class="button secondary" type="button" data-issue-step="1" aria-label="Next issue" ${nextDisabled ? 'disabled' : ''}>›</button>
      </div>
    </div>
    ${row ? `<div class="inspector-body">
      <p class="location">Row ${row.number} · ${html(sheet.headers[column])}</p>
      ${activeIssue ? `<div class="issue-label ${activeIssue.rule === 'required' ? 'issue-required' : ''}">${ruleLabels[activeIssue.rule]}</div>
        <p class="issue-description">${explanation(activeIssue)}</p>` : ''}
      <dl class="value-list"><div><dt>Current value</dt><dd>${cellText(current)}</dd></div>
      ${hasSuggestion ? `<div class="suggested"><dt>Suggested value</dt><dd>${cellText(activeIssue.proposed)}</dd></div>` : ''}</dl>
      ${hasSuggestion ? '<button type="button" class="button primary full" data-apply-fix>Apply fix</button>' : ''}
      ${activeIssue?.canRemove ? '<button type="button" class="button danger full" data-remove-row>Remove duplicate row</button>' : ''}
      ${activeIssue?.matchingRow ? `<button type="button" class="text-button row-link" data-show-row="${activeIssue.matchingRow}">View row ${activeIssue.matchingRow}</button>` : ''}
      <form class="edit-form" id="edit-form">
        <label for="cell-edit">Edit value</label>
        <input id="cell-edit" name="value" value="${html(displayValue(current))}" autocomplete="off">
        <button type="submit" class="button secondary">Save value</button>
      </form>
      ${issueIndex >= 0 ? `<p class="issue-position">Issue ${issueIndex+1} of ${issues.length}</p>` : ''}
    </div>` : `<div class="inspector-body"><p class="empty">${issues.length ? 'Select an issue to review it.' : 'No open issues. Select a cell to make an edit.'}</p></div>`}
  </aside>`;
}

export function review(state, sheet, issues, activeIssue, availableFixes) {
  return `${summary(sheet,issues)}<div class="review-grid">${grid(state,sheet,issues,availableFixes)}${inspector(state,sheet,issues,activeIssue)}</div>`;
}

function columnChecks(id, headers, picked) {
  return `<div class="column-choices">${headers.map((label,index) => `<label><input type="checkbox" name="${id}" value="${index}" ${picked.includes(label) ? 'checked' : ''}>${html(label)}</label>`).join('')}</div>`;
}

export function rulesPanel(sheet, profiles) {
  return `<form class="panel rules-panel" id="rules-form">
    <div class="rules-title"><div><h2>Checks for ${html(sheet.name)}</h2><p>Choose the columns to validate. Save a set to use it on another file.</p></div>
      <div class="profile-control"><label for="saved-rules">Saved rule sets</label><select id="saved-rules"><option value="">Choose a saved set</option>
        ${profiles.map((profile,index) => `<option value="${index}">${html(profile.name)}</option>`).join('')}</select></div></div>
    <div class="rules-grid">
      <fieldset><legend>Required fields</legend><p>Flag empty values in these columns.</p>${columnChecks('required',sheet.headers,sheet.rules.required)}</fieldset>
      <fieldset><legend>Consistent labels</legend><p>Suggest the most common capitalization for matching labels.</p>${columnChecks('categories',sheet.headers,sheet.rules.categories)}</fieldset>
      <fieldset><legend>Duplicate key</legend><p>Flag later rows with the same value in this column.</p><label for="duplicate-key">Unique column</label>
        <select id="duplicate-key" name="duplicate"><option value="">No duplicate check</option>${sheet.headers.map((header,index) => `<option value="${index}" ${header === sheet.rules.duplicateKey ? 'selected' : ''}>${html(header)}</option>`).join('')}</select></fieldset>
      <fieldset><legend>Extra spaces</legend><p>Flag leading and trailing spaces in text cells.</p><label class="check-label"><input type="checkbox" name="trim" ${sheet.rules.trim ? 'checked' : ''}>Check all text columns</label></fieldset>
    </div>
    <div class="rules-footer"><label for="profile-name">Rule set name<input id="profile-name" name="profileName" value="${html(sheet.rules.name)}" placeholder="Monthly inventory" maxlength="60"></label>
      <div class="heading-buttons"><button class="button secondary" type="submit" value="run">Run checks</button>
      <button class="button primary" type="submit" value="save">Save rule set</button></div></div>
  </form>`;
}

export function changePanel(sheet, workbook) {
  const changes = [...sheet.changes].reverse();
  const hasChanges = workbook.sheets.some(item => item.changes.length);
  return `<section class="panel changes-panel" aria-labelledby="changes-heading">
    <div class="panel-toolbar"><h2 id="changes-heading">Changes in ${html(sheet.name)}</h2><div class="heading-buttons">
      <button class="button secondary" type="button" data-undo ${changes.length ? '' : 'disabled'}>${changes[0]?.batch ? 'Undo last batch' : 'Undo last change'}</button>
      <button class="button primary" type="button" data-change-log ${hasChanges ? '' : 'disabled'}>Download change log</button></div></div>
    ${changes.length ? `<div class="table-scroll"><table><thead><tr><th scope="col">Row</th><th scope="col">Column</th><th scope="col">Before</th><th scope="col">After</th><th scope="col">Change</th></tr></thead>
      <tbody>${changes.map(change => `<tr><th scope="row">${change.number}</th>
        <td>${change.kind === 'edit' ? html(sheet.headers[change.column]) : 'Entire row'}</td>
        <td>${change.kind === 'edit' ? cellText(change.previous) : 'Matches row ' + change.matchingRow}</td>
        <td>${change.kind === 'edit' ? cellText(change.next) : 'Removed'}</td><td>${html(change.reason)}</td></tr>`).join('')}</tbody></table></div>`
      : '<p class="empty">Changes will appear here when you apply a fix or edit a value.</p>'}
  </section>`;
}



export function batchPanel(sheet, batch, filtered) {
  const rows = new Map(sheet.rows.map(row => [row.number, row]));
  const first = batch.page * pageSize;
  const shown = filtered.slice(first, first + pageSize);
  return `<header class="batch-header">
    <h2 id="batch-title">Review batch fixes</h2>
    <p>Preview and select the spacing and capitalization edits you want to apply.</p>
  </header>
  <div class="batch-controls">
    <label for="batch-filter">Fix type<select id="batch-filter">
      <option value="">All suggestions</option>
      <option value="whitespace" ${batch.rule === 'whitespace' ? 'selected' : ''}>Extra spaces</option>
      <option value="category" ${batch.rule === 'category' ? 'selected' : ''}>Inconsistent labels</option>
    </select></label>
    <label class="check-label"><input type="checkbox" id="batch-select-all" ${!filtered.length ? 'disabled' : ''}>Select all matching suggestions</label>
  </div>
  <div class="batch-table table-scroll" role="region" aria-label="Suggested edits" tabindex="0">
    <table><thead><tr><th scope="col">Select</th><th scope="col">Row</th><th scope="col">Column</th><th scope="col">Before</th><th scope="col">After</th></tr></thead>
      <tbody>${shown.map(({ id, row, column, proposed }) => `<tr>
        <td><input type="checkbox" data-batch-item value="${id}" aria-label="${html('Select row ' + row + ', ' + sheet.headers[column])}" ${batch.selected.has(id) ? 'checked' : ''}></td>
        <th scope="row">${row}</th>
        <td>${html(sheet.headers[column])}</td>
        <td class="batch-before">${cellText(rows.get(row).cells[column])}</td>
        <td class="batch-after">${cellText(proposed)}</td>
      </tr>`).join('')}</tbody>
    </table>
    ${shown.length ? '' : '<p class="empty">No suggestions match this filter.</p>'}
  </div>
  <div class="table-footer batch-pages">
    <span>${shown.length ? `${first+1}–${first+shown.length} of ${filtered.length.toLocaleString()} suggestions` : '0 suggestions'}</span>
    <div class="pagination">
      <button class="button secondary" type="button" data-batch-page="-1" aria-label="Previous suggestions page" ${first === 0 ? 'disabled' : ''}>‹</button>
      <button class="button secondary" type="button" data-batch-page="1" aria-label="Next suggestions page" ${first + shown.length >= filtered.length ? 'disabled' : ''}>›</button>
    </div>
  </div>
  <div class="dialog-footer batch-footer">
    <span id="batch-selected" role="status"></span>
    <div class="heading-buttons">
      <button class="button secondary" type="button" data-cancel-batch>Cancel</button>
      <button class="button primary" type="button" data-apply-batch>Apply selected</button>
    </div>
  </div>`;
}
