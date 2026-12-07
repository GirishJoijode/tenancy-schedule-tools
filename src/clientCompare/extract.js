import { normaliseHeader } from '../schema/text.js';
import { compositeKey, identifierFromCell, interpretValue, normaliseIdentifier } from './values.js';

function cellAt(row, index) {
  if (!row || index == null || index < 0) return null;
  return row[index] || null;
}

function rowIsEmpty(row) {
  if (!row) return true;
  for (var i = 0; i < row.length; i += 1) {
    var cell = row[i];
    if (cell && String(cell.text || '').trim()) return false;
  }
  return true;
}

function readIdentifier(row, mapping, carry, lastProperty) {
  if (!mapping || mapping.columnIndex == null) return { state: 'unmapped', display: '', comparable: '' };
  var cell = cellAt(row, mapping.columnIndex);
  var text = identifierFromCell(cell);
  var carried = false;
  if (!text && carry && lastProperty) {
    text = lastProperty;
    carried = true;
  }
  if (!normaliseIdentifier(text)) return { state: 'blank', display: '', comparable: '', raw: cell ? cell.value : null, carried: false };
  return { state: 'value', display: text, comparable: normaliseIdentifier(text), raw: cell ? cell.value : text, carried: carried };
}

function headingText(field) {
  if (!field || !field.mapping || field.mapping.columnIndex == null) return '';
  return normaliseHeader(field.mapping.rawHeader || '');
}

function cellText(row, field) {
  if (!field || !field.mapping || field.mapping.columnIndex == null) return '';
  return normaliseHeader(identifierFromCell(cellAt(row, field.mapping.columnIndex)));
}

function matchesHeading(row, field) {
  var expected = headingText(field);
  if (!expected) return false;
  return cellText(row, field) === expected;
}

function isHeaderCandidate(row, propertyField, unitField, mapped) {
  if (!matchesHeading(row, propertyField) || !matchesHeading(row, unitField)) return false;
  if (!mapped.length) return true;
  return mapped.some(function (field) { return matchesHeading(row, field); });
}

export function extractClientRecords(matrix, config, fields) {
  var rows = matrix && matrix.rows ? matrix.rows : [];
  var propertyField = null;
  var unitField = null;
  var mapped = [];
  (fields || []).forEach(function (field) {
    if (field.id === 'property_id') propertyField = field;
    else if (field.id === 'unit_id') unitField = field;
    else if (field.mapping && field.mapping.columnIndex != null) mapped.push(field);
  });
  var headerRows = {};
  var headerCount = 0;
  var otherComplete = 0;
  rows.forEach(function (row, index) {
    if (rowIsEmpty(row)) return;
    if (isHeaderCandidate(row, propertyField, unitField, mapped)) {
      headerRows[index] = true;
      headerCount += 1;
      return;
    }
    var property = readIdentifier(row, propertyField && propertyField.mapping, false, '');
    var unit = readIdentifier(row, unitField && unitField.mapping, false, '');
    if (property.state === 'value' && unit.state === 'value') otherComplete += 1;
  });
  // A heading that appears once is a real header when other tenancy rows exist.
  // The sole identifier row is kept: its own values may have been detected as the headings.
  var excludeHeaders = headerCount >= 2 || (headerCount === 1 && otherComplete > 0);
  var records = [];
  var incomplete = [];
  var carried = 0;
  var excludedHeaders = 0;
  var excludedHeaderRows = [];
  var lastProperty = '';
  var blocked = false;
  for (var r = 0; r < rows.length; r += 1) {
    var row = rows[r];
    if (rowIsEmpty(row)) {
      blocked = true;
      continue;
    }
    if (excludeHeaders && headerRows[r]) {
      excludedHeaders += 1;
      excludedHeaderRows.push(r + 1);
      blocked = true;
      continue;
    }
    var canCarry = !!config.carryProperty && !blocked && !!lastProperty;
    var property = readIdentifier(row, propertyField && propertyField.mapping, canCarry, lastProperty);
    var unit = readIdentifier(row, unitField && unitField.mapping, false, '');
    if (property.state === 'value' && unit.state === 'value') {
      if (property.carried) carried += 1;
      lastProperty = property.display;
      blocked = false;
      var values = {};
      mapped.forEach(function (field) {
        var cell = cellAt(row, field.mapping.columnIndex);
        values[field.id] = interpretValue(cell ? cell.value : null, field.type, cell ? cell.text : '');
      });
      records.push({
        sourceRow: r + 1,
        sheetName: config.sheetName || '',
        propertyId: property.display,
        unitId: unit.display,
        key: compositeKey(property.display, unit.display),
        missing: false,
        values: values,
      });
      continue;
    }
    if (property.state === 'value' || unit.state === 'value') {
      incomplete.push({
        sourceRow: r + 1,
        sheetName: config.sheetName || '',
        propertyId: property.display || '',
        unitId: unit.display || '',
        missing: true,
        missingReason: property.state !== 'value' ? 'Property ID is blank' : 'Unit ID is blank',
      });
    }
  }
  return {
    records: records,
    missing: incomplete,
    incomplete: incomplete.length,
    excludedHeaders: excludedHeaders,
    excludedHeaderRows: excludedHeaderRows,
    carriedPropertyIds: carried,
  };
}

export function datasetSummary(extracted) {
  var records = extracted && extracted.records ? extracted.records : [];
  var properties = {};
  var groups = {};
  var duplicateKeys = 0;
  records.forEach(function (record) {
    if (!record.key) return;
    if (record.propertyId) properties[normaliseIdentifier(record.propertyId)] = true;
    groups[record.key] = (groups[record.key] || 0) + 1;
  });
  Object.keys(groups).forEach(function (key) {
    if (groups[key] > 1) duplicateKeys += 1;
  });
  return {
    records: records.length,
    properties: Object.keys(properties).length,
    missing: extracted && extracted.incomplete != null ? extracted.incomplete : (extracted && extracted.missing ? extracted.missing.length : 0),
    incomplete: extracted && extracted.incomplete != null ? extracted.incomplete : (extracted && extracted.missing ? extracted.missing.length : 0),
    excludedHeaders: extracted ? extracted.excludedHeaders || 0 : 0,
    duplicateKeys: duplicateKeys,
    carriedPropertyIds: extracted ? extracted.carriedPropertyIds || 0 : 0,
  };
}
