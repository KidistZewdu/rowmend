export const limits = { bytes: 5 * 1024 * 1024, rows: 5000, columns: 80, sheets: 12, cells: 300000 };

export const ruleLabels = {
  required: 'Missing value',
  duplicate: 'Duplicate key',
  whitespace: 'Extra spaces',
  category: 'Inconsistent label',
};

function blank(value) {
  return value == null || (typeof value === 'string' && value.trim() === '');
}

function key(value) {
  return String(value ?? '').normalize('NFKC').trim().toLowerCase();
}

export function displayValue(value) {
  if (value instanceof Date) {
    const timestamp = value.toISOString();
    return timestamp.endsWith('T00:00:00.000Z') ? timestamp.slice(0, 10) : timestamp;
  }
  return String(value ?? '');
}

export function makeSheet(name, records, firstRow = 1) {
  const start = records.findIndex(record => record.some(value => !blank(value)));
  if (start < 0) return null;
  const table = records.slice(start);
  const width = table.reduce((max, record) => Math.max(max, record.length), 0);
  if (width > limits.columns || table.length - 1 > limits.rows) {
    throw new Error('Each sheet supports up to 5,000 data rows and 80 columns.');
  }
  const sourceHeaders = Array.from({ length: width }, (_, column) => table[0][column] ?? null);
  const used = new Set();
  const headers = sourceHeaders.map((value, column) => {
    const base = displayValue(value).trim() || 'Column ' + (column + 1);
    let label = base;
    for (let suffix = 2; used.has(key(label)); suffix += 1) label = base + ' (' + suffix + ')';
    used.add(key(label));
    return label;
  });
  const rows = table.slice(1).flatMap((cells, index) => cells.every(blank) ? [] : [{
    number: firstRow + start + index + 1,
    cells: Array.from({ length: width }, (_, column) => cells[column] ?? null),
  }]);
  return { name, headers, sourceHeaders, rows, rules: defaultRules(headers), changes: [] };
}

export function defaultRules(headers) {
  const duplicateKey = headers.find(label => /^(id|sku|record id|record number|reference|item code|stock code)$/i.test(label)) ?? '';
  return {
    name: '',
    duplicateKey,
    required: headers.filter(label => label === duplicateKey || /(^|\s)date$/i.test(label)),
    categories: headers.filter(label => /^(category|department|location|team|status|class)$/i.test(label)),
    trim: true,
  };
}

export function adaptRules(profile, headers) {
  const byName = new Map(headers.map(label => [key(label), label]));
  const missing = new Set();
  function lookup(label) {
    const match = byName.get(key(label));
    if (label && !match) missing.add(label);
    return match;
  }
  const rules = {
    name: profile.name,
    duplicateKey: lookup(profile.duplicateKey) ?? '',
    required: profile.required.map(lookup).filter(Boolean),
    categories: profile.categories.map(lookup).filter(Boolean),
    trim: profile.trim,
  };
  return { rules, missing: [...missing] };
}

function sameValue(left, right) {
  if (left instanceof Date && right instanceof Date) return left.getTime() === right.getTime();
  return Object.is(left, right);
}

export function checkSheet(sheet) {
  const { rows, headers, rules } = sheet;
  const issues = [];
  const required = new Set(rules.required);
  function add(row, column, rule, options = {}) {
    issues.push({ id: [row.number, column, rule].join('-'), row: row.number, column, rule, ...options });
  }
  for (const row of rows) {
    headers.forEach((header, column) => {
      const value = row.cells[column];
      if (required.has(header) && blank(value)) add(row, column, 'required');
      else if (rules.trim && typeof value === 'string' && value !== value.trim()) {
        add(row, column, 'whitespace', { proposed: value.trim() });
      }
    });
  }
  const duplicateColumn = rules.duplicateKey ? headers.indexOf(rules.duplicateKey) : -1;
  if (duplicateColumn >= 0) {
    const firstByKey = new Map();
    for (const row of rows) {
      const value = row.cells[duplicateColumn];
      if (blank(value)) continue;
      const normalized = key(value);
      const first = firstByKey.get(normalized);
      if (!first) firstByKey.set(normalized, row);
      else {
        add(row, duplicateColumn, 'duplicate', {
          matchingRow: first.number,
          canRemove: row.cells.every((cell, index) => sameValue(cell, first.cells[index])),
        });
      }
    }
  }
  for (const column of rules.categories.map(label => headers.indexOf(label)).filter(index => index >= 0)) {
    const groups = new Map();
    for (const row of rows) {
      const value = row.cells[column];
      if (typeof value !== 'string' || blank(value)) continue;
      const label = value.trim();
      const normalized = key(label);
      if (!groups.has(normalized)) groups.set(normalized, new Map());
      const variants = groups.get(normalized);
      variants.set(label, (variants.get(label) ?? 0) + 1);
    }
    const canonical = new Map();
    for (const [group, variants] of groups) {
      if (variants.size < 2) continue;
      let best = 0;
      for (const [label, count] of variants) {
        if (count > best) {
          canonical.set(group, label);
          best = count;
        }
      }
    }
    for (const row of rows) {
      const value = row.cells[column];
      if (typeof value !== 'string') continue;
      const proposed = canonical.get(key(value));
      if (proposed !== undefined && proposed !== value.trim()) {
        add(row, column, 'category', { proposed });
      }
    }
  }
  return issues.sort((a, b) => a.row - b.row || a.column - b.column || a.rule.localeCompare(b.rule));
}

function recordEdit(sheet, row, column, next, reason, batch) {
  const previous = row.cells[column];
  if (sameValue(previous, next)) return false;
  row.cells[column] = next;
  sheet.changes.push({ kind: 'edit', number: row.number, column, previous, next, reason, batch });
  return true;
}

export function editCell(sheet, number, column, next, reason = 'Manual edit') {
  const row = sheet.rows.find(item => item.number === number);
  if (!row || !Number.isInteger(column) || column < 0 || column >= sheet.headers.length) return false;
  return recordEdit(sheet, row, column, next, reason);
}

export function batchSuggestions(issues) {
  const cells = new Map();
  for (const issue of issues) {
    if (issue.proposed === undefined || !['whitespace', 'category'].includes(issue.rule)) continue;
    const key = issue.row + '-' + issue.column;
    // A label suggestion also trims the cell, so choose it when both checks flag a cell.
    if (!cells.has(key) || issue.rule === 'category') cells.set(key, issue);
  }
  return [...cells.values()];
}

export function applyFixBatch(sheet, selectedIds) {
  const chosen = new Set(selectedIds);
  const suggestions = batchSuggestions(checkSheet(sheet)).filter(issue => chosen.has(issue.id));
  if (!suggestions.length) return 0;

  const rows = new Map(sheet.rows.map(row => [row.number, row]));
  const batch = Symbol();
  let applied = 0;
  for (const { row, column, proposed, rule } of suggestions) {
    if (recordEdit(sheet, rows.get(row), column, proposed, ruleLabels[rule] + ' (batch)', batch)) applied += 1;
  }
  return applied;
}

export function removeDuplicate(sheet, issue) {
  if (issue?.rule !== 'duplicate' || !issue.canRemove) return false;
  const index = sheet.rows.findIndex(row => row.number === issue.row);
  const match = sheet.rows.find(row => row.number === issue.matchingRow);
  if (index < 0 || !match || !sheet.rows[index].cells.every((value, column) => sameValue(value, match.cells[column]))) return false;
  const [row] = sheet.rows.splice(index, 1);
  sheet.changes.push({ kind: 'remove', number: row.number, row, index, matchingRow: match.number, reason: 'Removed identical row' });
  return true;
}

export function undoChange(sheet) {
  const last = sheet.changes.at(-1);
  if (!last) return false;
  if (last.batch) {
    const rows = new Map(sheet.rows.map(row => [row.number, row]));
    while (sheet.changes.at(-1)?.batch === last.batch) {
      const change = sheet.changes.pop();
      rows.get(change.number).cells[change.column] = change.previous;
    }
    return true;
  }

  const change = sheet.changes.pop();
  if (change.kind === 'remove') sheet.rows.splice(change.index, 0, change.row);
  else {
    const row = sheet.rows.find(item => item.number === change.number);
    row.cells[change.column] = change.previous;
  }
  return true;
}
