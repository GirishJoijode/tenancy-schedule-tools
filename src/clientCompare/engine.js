import { differenceBetween } from './values.js';

function groupRecords(records) {
  var map = new Map();
  (records || []).forEach(function (record) {
    if (!record || record.missing || !record.key) return;
    var list = map.get(record.key);
    if (!list) {
      list = [];
      map.set(record.key, list);
    }
    list.push(record);
  });
  return map;
}

function tenantOf(record, fields) {
  if (!record || !record.values || !record.values.tenant_name) return '';
  var value = record.values.tenant_name;
  return value.state === 'value' ? value.display : '';
}

export function statusLabel(status, mode) {
  var ae = mode === 'ae';
  var labels = {
    changed: ae ? 'Differences found' : 'Changed',
    unchanged: ae ? 'Matched' : 'Unchanged',
    currentOnly: ae ? 'Client only' : 'New',
    comparisonOnly: ae ? 'AE only' : 'Removed',
    ambiguous: ae ? 'Ambiguous match' : 'Ambiguous',
    missing: 'Missing identifier',
  };
  return labels[status] || status;
}

export function sideLabels(mode) {
  if (mode === 'ae') return { left: 'Client', right: 'AE' };
  return { left: 'Current', right: 'Previous' };
}

function comparePair(left, right, fields) {
  var differences = [];
  (fields || []).forEach(function (field) {
    var found = differenceBetween(left.values[field.id], right.values[field.id], field.type);
    if (!found || found.kind === 'unmapped') return;
    differences.push({
      fieldId: field.id,
      label: field.label,
      type: field.type,
      kind: found.kind,
      direction: found.direction || '',
      delta: found.delta == null ? null : found.delta,
      left: left.values[field.id],
      right: right.values[field.id],
    });
  });
  return differences;
}

export function compareRecords(leftRecords, rightRecords, fields, mode) {
  var leftGroups = groupRecords(leftRecords);
  var rightGroups = groupRecords(rightRecords);
  var ambiguousKeys = {};
  leftGroups.forEach(function (list, key) {
    if (list.length > 1 || (rightGroups.get(key) && rightGroups.get(key).length > 1)) ambiguousKeys[key] = true;
  });
  rightGroups.forEach(function (list, key) {
    if (list.length > 1 || (leftGroups.get(key) && leftGroups.get(key).length > 1)) ambiguousKeys[key] = true;
  });

  var rows = [];
  var seen = {};
  function pushAmbiguous(record, side) {
    rows.push({
      key: record.key,
      propertyId: record.propertyId,
      unitId: record.unitId,
      tenantName: tenantOf(record, fields),
      status: 'ambiguous',
      side: side,
      sourceRow: record.sourceRow,
      differences: [],
      left: side === 'left' ? record : null,
      right: side === 'right' ? record : null,
    });
  }

  leftGroups.forEach(function (list, key) {
    seen[key] = true;
    if (ambiguousKeys[key]) {
      list.forEach(function (record) { pushAmbiguous(record, 'left'); });
      (rightGroups.get(key) || []).forEach(function (record) { pushAmbiguous(record, 'right'); });
      return;
    }
    var right = rightGroups.get(key);
    var left = list[0];
    if (!right || !right.length) {
      rows.push({
        key: key,
        propertyId: left.propertyId,
        unitId: left.unitId,
        tenantName: tenantOf(left, fields),
        status: 'currentOnly',
        sourceRow: left.sourceRow,
        differences: [],
        left: left,
        right: null,
      });
      return;
    }
    var differences = comparePair(left, right[0], fields);
    rows.push({
      key: key,
      propertyId: left.propertyId,
      unitId: left.unitId,
      tenantName: tenantOf(left, fields) || tenantOf(right[0], fields),
      status: differences.length ? 'changed' : 'unchanged',
      sourceRow: left.sourceRow,
      comparisonRow: right[0].sourceRow,
      differences: differences,
      left: left,
      right: right[0],
    });
  });

  rightGroups.forEach(function (list, key) {
    if (seen[key]) return;
    if (ambiguousKeys[key]) {
      list.forEach(function (record) { pushAmbiguous(record, 'right'); });
      return;
    }
    var right = list[0];
    rows.push({
      key: key,
      propertyId: right.propertyId,
      unitId: right.unitId,
      tenantName: tenantOf(right, fields),
      status: 'comparisonOnly',
      sourceRow: right.sourceRow,
      differences: [],
      left: null,
      right: right,
    });
  });

  (leftRecords || []).forEach(function (record) {
    if (!record.missing) return;
    rows.push({
      key: '',
      propertyId: record.propertyId,
      unitId: record.unitId,
      tenantName: tenantOf(record, fields),
      status: 'missing',
      side: 'left',
      sourceRow: record.sourceRow,
      missingReason: record.missingReason,
      differences: [],
      left: record,
      right: null,
    });
  });
  (rightRecords || []).forEach(function (record) {
    if (!record.missing) return;
    rows.push({
      key: '',
      propertyId: record.propertyId,
      unitId: record.unitId,
      tenantName: tenantOf(record, fields),
      status: 'missing',
      side: 'right',
      sourceRow: record.sourceRow,
      missingReason: record.missingReason,
      differences: [],
      left: null,
      right: record,
    });
  });

  var summary = {
    current: (leftRecords || []).filter(function (record) { return !record.missing; }).length,
    comparison: (rightRecords || []).filter(function (record) { return !record.missing; }).length,
    matched: 0,
    differences: 0,
    currentOnly: 0,
    comparisonOnly: 0,
    ambiguous: 0,
    missing: 0,
    byField: {},
  };
  rows.forEach(function (row) {
    if (row.status === 'changed') {
      summary.differences += 1;
      summary.matched += 1;
      row.differences.forEach(function (diff) {
        summary.byField[diff.fieldId] = summary.byField[diff.fieldId] || { id: diff.fieldId, label: diff.label, count: 0 };
        summary.byField[diff.fieldId].count += 1;
      });
    } else if (row.status === 'unchanged') summary.matched += 1;
    else if (row.status === 'currentOnly') summary.currentOnly += 1;
    else if (row.status === 'comparisonOnly') summary.comparisonOnly += 1;
    else if (row.status === 'ambiguous') summary.ambiguous += 1;
    else if (row.status === 'missing') summary.missing += 1;
  });
  summary.fieldCounts = Object.keys(summary.byField).map(function (key) { return summary.byField[key]; });
  summary.fieldCounts.sort(function (a, b) { return b.count - a.count || a.label.localeCompare(b.label); });

  return { ok: true, mode: mode || 'previous', rows: rows, summary: summary, fields: fields || [] };
}

export function comparableFields(fields, leftKey, rightKey) {
  return (fields || []).filter(function (field) {
    if (field.role === 'identifier') return false;
    var left = field[leftKey];
    var right = field[rightKey];
    var leftReady = leftKey === 'aeMapping' ? !!(left && left.field) : !!(left && left.columnIndex != null);
    var rightReady = rightKey === 'aeMapping' ? !!(right && right.field) : !!(right && right.columnIndex != null);
    return leftReady && rightReady;
  });
}

export function readiness(input) {
  var issues = [];
  if (!input.currentReady) issues.push('Load the current client tenancy schedule.');
  if (!input.rightReady) issues.push(input.mode === 'ae' ? 'Load both AE Property and Unit files.' : 'Load the previous client tenancy schedule.');
  if (input.currentReady && !input.currentSheet) issues.push('Select the current worksheet.');
  if (input.mode !== 'ae' && input.rightReady && !input.previousSheet) issues.push('Select the previous worksheet.');
  if (input.headerInvalid) issues.push('Set the header row before the first data row.');
  var property = input.propertyMapped;
  var unit = input.unitMapped;
  if (!property.left || !property.right) issues.push('Map Property ID on both sides.');
  if (!unit.left || !unit.right) issues.push('Map Unit ID on both sides.');
  var partial = input.partialFields || [];
  partial.forEach(function (label) {
    issues.push(label + ' is mapped on only one side. Map it on both sides or remove it.');
  });
  if (!input.pairedCount) issues.push('Map at least one comparison element on both sides.');
  return {
    ready: issues.length === 0,
    issues: issues,
    pairedCount: input.pairedCount || 0,
    compareCount: input.compareCount || 0,
    partialCount: partial.length,
  };
}
