import { downloadWorkbook, buildDynamicComparisonWorkbook } from '../excel/writer.js';
import { excelDateSerial, formatCurrency, formatNumber } from './values.js';

var STATUS_LABELS = {
  previous: {
    changed: 'CHANGED',
    unchanged: 'UNCHANGED',
    currentOnly: 'NEW',
    comparisonOnly: 'REMOVED',
    ambiguous: 'AMBIGUOUS',
    missing: 'MISSING',
  },
  ae: {
    changed: 'CHANGED',
    unchanged: 'UNCHANGED',
    currentOnly: 'CLIENT ONLY',
    comparisonOnly: 'AE ONLY',
    ambiguous: 'AMBIGUOUS',
    missing: 'MISSING',
  },
};

var VERSION_LABELS = {
  previous: { current: 'CURRENT', previous: 'PREVIOUS' },
  ae: { current: 'CLIENT', previous: 'AE' },
};

function labelsFor(mode) {
  return {
    status: STATUS_LABELS[mode] || STATUS_LABELS.previous,
    version: VERSION_LABELS[mode] || VERSION_LABELS.previous,
  };
}

function changesText(row) {
  if (row.status === 'changed') {
    return (row.differences || []).map(function (diff) { return diff.label; }).join('; ');
  }
  if (row.status === 'ambiguous') return 'Ambiguous match key';
  if (row.status === 'missing') return row.missingReason || 'Missing identifier';
  return '';
}

function exportFieldValue(field, record) {
  if (!record || !record.values) return null;
  var value = record.values[field.id];
  if (!value || value.state === 'blank' || value.state === 'unmapped') return null;
  if (field.type === 'date') {
    if (value.state === 'value' && typeof value.comparable === 'number') return excelDateSerial(new Date(value.comparable));
    return value.display || null;
  }
  if ((field.type === 'currency' || field.type === 'number' || field.type === 'percentage') && value.state === 'value' && typeof value.comparable === 'number') {
    return value.comparable;
  }
  if (value.display == null || value.display === '') return null;
  var text = String(value.display);
  if (text.charAt(0) === '=') return "'" + text;
  return text;
}

function sortRows(rows) {
  var rank = {};
  var order = 0;
  rows.forEach(function (row) {
    var key = row.propertyId || '';
    if (rank[key] == null) rank[key] = order++;
  });
  return rows.slice().sort(function (a, b) {
    if (rank[a.propertyId || ''] !== rank[b.propertyId || '']) return rank[a.propertyId || ''] - rank[b.propertyId || ''];
    return String(a.unitId || '').localeCompare(String(b.unitId || ''), undefined, { numeric: true });
  });
}

function versionRow(row, side, includeStatus, labels, fields) {
  var record = side === 'current' ? row.left : row.right;
  var values = {};
  fields.forEach(function (field) {
    values[field.id] = exportFieldValue(field, record);
  });
  return {
    status: includeStatus ? (labels.status[row.status] || String(row.status || '').toUpperCase()) : '',
    property: row.propertyId == null ? '' : String(row.propertyId),
    unit: row.unitId == null ? '' : String(row.unitId),
    version: labels.version[side],
    changes: includeStatus ? changesText(row) : '',
    values: values,
    bold: side === 'current',
    fill: side === 'current' ? 'F7F9FC' : 'FFFFFF',
    highlight: row.status === 'changed',
    changedFields: row.status === 'changed' ? (row.differences || []).map(function (diff) { return diff.fieldId; }) : [],
  };
}

export function comparisonExportSpec(result) {
  var mode = result && result.mode === 'ae' ? 'ae' : 'previous';
  var labels = labelsFor(mode);
  var fields = (result && result.fields ? result.fields : []).filter(function (field) {
    return field && field.role !== 'identifier';
  });
  var rows = [];
  var summary = [];
  sortRows(result && result.rows ? result.rows : []).forEach(function (row) {
    var paired = row.left && row.right && row.status !== 'ambiguous' && row.status !== 'missing';
    if (paired) {
      rows.push(versionRow(row, 'current', true, labels, fields));
      rows.push(versionRow(row, 'previous', false, labels, fields));
    } else if (row.left) {
      rows.push(versionRow(row, 'current', true, labels, fields));
    } else if (row.right) {
      rows.push(versionRow(row, 'previous', true, labels, fields));
    }
    summary.push([
      labels.status[row.status] || String(row.status || '').toUpperCase(),
      row.propertyId == null ? '' : String(row.propertyId),
      row.unitId == null ? '' : String(row.unitId),
      changesText(row),
    ]);
  });
  return {
    columns: fields.map(function (field) { return { id: field.id, label: field.label, type: field.type }; }),
    rows: rows,
    summary: summary,
  };
}

export function buildComparisonWorkbook(result) {
  return buildDynamicComparisonWorkbook(comparisonExportSpec(result));
}

export function downloadComparison(result) {
  downloadWorkbook(buildComparisonWorkbook(result), 'TS_Difference.xlsx');
}

export function formatDelta(diff) {
  if (!diff || diff.delta == null) return '';
  if (diff.type === 'currency') return formatCurrency(diff.delta);
  if (diff.type === 'percentage') return formatNumber(diff.delta * 100, 2) + ' pp';
  return formatNumber(diff.delta, 2);
}
