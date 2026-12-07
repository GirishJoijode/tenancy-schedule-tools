import { buildPortfolio } from '../model/portfolio.js';
import { findSourceColumn, readSourceValue } from '../schema/sourceLookup.js';
import { PROPERTY_SOURCE_FIELDS, UNIT_SOURCE_FIELDS } from '../schema/sourceFields.js';
import { compositeKey, interpretValue } from './values.js';

export var AE_STANDARD_SOURCES = {
  property_id: { file: 'property', section: PROPERTY_SOURCE_FIELDS.externalId.section, field: PROPERTY_SOURCE_FIELDS.externalId.field, scope: 'property' },
  unit_id: { file: 'unit', section: UNIT_SOURCE_FIELDS.suite.section, field: UNIT_SOURCE_FIELDS.suite.field, scope: 'unit' },
  unit_name: { file: 'unit', section: UNIT_SOURCE_FIELDS.suite.section, field: UNIT_SOURCE_FIELDS.suite.field, scope: 'unit' },
  tenant_name: { file: 'unit', section: UNIT_SOURCE_FIELDS.tenantName.section, field: UNIT_SOURCE_FIELDS.tenantName.field, scope: 'unit' },
  lease_start: { file: 'unit', section: UNIT_SOURCE_FIELDS.leaseStart.section, field: UNIT_SOURCE_FIELDS.leaseStart.field, scope: 'unit' },
  lease_end: { file: 'unit', section: UNIT_SOURCE_FIELDS.leaseExpiry.section, field: UNIT_SOURCE_FIELDS.leaseExpiry.field, scope: 'unit' },
  break_date: { file: 'unit', section: UNIT_SOURCE_FIELDS.effectiveBreak.section, field: UNIT_SOURCE_FIELDS.effectiveBreak.field, scope: 'unit' },
  review_date: { file: 'unit', section: UNIT_SOURCE_FIELDS.nextReview.section, field: UNIT_SOURCE_FIELDS.nextReview.field, scope: 'unit' },
  contracted_rent: { file: 'unit', section: UNIT_SOURCE_FIELDS.contractedRent.section, field: UNIT_SOURCE_FIELDS.contractedRent.field, scope: 'unit' },
};

var LABEL_SUGGESTIONS = [
  { name: 'market rent', file: 'unit', section: UNIT_SOURCE_FIELDS.rentalValue.section, field: UNIT_SOURCE_FIELDS.rentalValue.field, scope: 'unit' },
  { name: 'rent free', file: 'unit', section: UNIT_SOURCE_FIELDS.freeRentMonths.section, field: UNIT_SOURCE_FIELDS.freeRentMonths.field, scope: 'unit' },
  { name: 'current rent', file: 'unit', section: UNIT_SOURCE_FIELDS.currentRent.section, field: UNIT_SOURCE_FIELDS.currentRent.field, scope: 'unit' },
  { name: 'fair value', file: 'property', section: PROPERTY_SOURCE_FIELDS.sayValue.section, field: PROPERTY_SOURCE_FIELDS.sayValue.field, scope: 'property' },
  { name: 'say value', file: 'property', section: PROPERTY_SOURCE_FIELDS.sayValue.section, field: PROPERTY_SOURCE_FIELDS.sayValue.field, scope: 'property' },
];

function sourceForField(field) {
  if (AE_STANDARD_SOURCES[field.id]) return AE_STANDARD_SOURCES[field.id];
  var name = String(field.label || '').replace(/\s+/g, ' ').trim().toLowerCase();
  for (var i = 0; i < LABEL_SUGGESTIONS.length; i += 1) {
    if (LABEL_SUGGESTIONS[i].name === name) return LABEL_SUGGESTIONS[i];
  }
  return null;
}

export function aeMappingFromSource(source, parsed) {
  if (!source || !parsed) return null;
  var column = findSourceColumn(parsed.columns, source.file, {
    section: source.section,
    field: source.field,
    occurrence: source.occurrence || 1,
  });
  if (!column) return null;
  return {
    file: source.file,
    section: column.section || source.section,
    field: column.field,
    occurrence: column.occurrence || 1,
    columnKey: column.key,
    label: (column.section || source.section || 'General') + ' \u203a ' + column.field,
    origin: 'automatic',
    scope: source.scope || source.file,
  };
}

export function applyAeDefaults(fields, propertyParsed, unitParsed) {
  (fields || []).forEach(function (field) {
    var current = field.aeMapping;
    if (current && current.origin === 'manual' && current.field) return;
    var source = sourceForField(field);
    var parsed = source && source.file === 'property' ? propertyParsed : unitParsed;
    var mapping = aeMappingFromSource(source, parsed);
    field.aeMapping = mapping || {
      file: '',
      section: '',
      field: '',
      occurrence: 1,
      columnKey: '',
      label: '',
      origin: '',
      scope: '',
    };
  });
}

function readMapped(mapping, property, unit, propertyParsed, unitParsed, type) {
  if (!mapping || !mapping.field) return interpretValue(null, type, '');
  var fromProperty = mapping.file === 'property';
  var parsed = fromProperty ? propertyParsed : unitParsed;
  var row = fromProperty ? property && property.sourceRow : unit && unit.sourceRow;
  if (!parsed || !row) {
    var missing = interpretValue(null, type, '');
    missing.state = 'blank';
    return missing;
  }
  var raw = readSourceValue(row, parsed.columns, fromProperty ? 'property' : 'unit', {
    type: 'field',
    section: mapping.section,
    field: mapping.field,
    occurrence: mapping.occurrence || 1,
  });
  var interpreted = interpretValue(raw, type === 'identifier' ? 'identifier' : type, raw instanceof Date ? '' : raw);
  interpreted.scope = mapping.scope || mapping.file;
  return interpreted;
}

export function buildAeRecords(propertyParsed, unitParsed, fields) {
  var portfolio = buildPortfolio(propertyParsed, unitParsed);
  var list = fields || [];
  var propertyField = list.filter(function (field) { return field.id === 'property_id'; })[0];
  var unitField = list.filter(function (field) { return field.id === 'unit_id'; })[0];
  var compare = list.filter(function (field) {
    return field.role !== 'identifier' && field.aeMapping && field.aeMapping.field;
  });
  var records = [];
  var missing = [];
  function pushUnit(property, unit) {
    var propertyValue = readMapped(propertyField && propertyField.aeMapping, property, unit, propertyParsed, unitParsed, 'identifier');
    var unitValue = readMapped(unitField && unitField.aeMapping, property, unit, propertyParsed, unitParsed, 'identifier');
    var values = {};
    compare.forEach(function (field) {
      values[field.id] = readMapped(field.aeMapping, property, unit, propertyParsed, unitParsed, field.type);
    });
    var record = {
      sourceRow: unit && unit.sourceRow ? unit.sourceRow.rowIndex + 1 : null,
      sheetName: unitParsed.sheetName || '',
      propertyId: propertyValue.state === 'value' ? propertyValue.display : '',
      unitId: unitValue.state === 'value' ? unitValue.display : '',
      key: '',
      missing: propertyValue.state !== 'value' || unitValue.state !== 'value',
      missingReason: propertyValue.state !== 'value' ? 'AE property identifier is blank' : 'AE unit identifier is blank',
      values: values,
    };
    if (!record.missing) record.key = compositeKey(record.propertyId, record.unitId);
    else missing.push(record);
    records.push(record);
  }
  (portfolio.properties || []).forEach(function (property) {
    (property.units || []).forEach(function (unit) { pushUnit(property, unit); });
  });
  (portfolio.orphanUnits || []).forEach(function (unitRow) {
    pushUnit(null, { sourceRow: unitRow });
  });
  return { records: records, missing: missing, carriedPropertyIds: 0 };
}

export function aeSections(parsed) {
  var order = [];
  var groups = {};
  (parsed && parsed.columns ? parsed.columns : []).forEach(function (column) {
    var name = column.section || '(No section)';
    if (!groups[name]) {
      groups[name] = [];
      order.push(name);
    }
    groups[name].push(column);
  });
  return order.map(function (name) { return { name: name, fields: groups[name] }; });
}
