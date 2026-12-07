var CUSTOM_TYPES = ['text', 'number', 'currency', 'date', 'percentage', 'boolean'];

export var FIELD_TYPES = CUSTOM_TYPES;

export function emptyClientMapping() {
  return {
    columnIndex: null,
    columnLetter: '',
    sheetName: '',
    headerRow: null,
    rawHeader: '',
    secondaryHeader: '',
    normalizedHeader: '',
    origin: '',
    confirm: false,
  };
}

export function emptyAeMapping() {
  return {
    file: '',
    section: '',
    field: '',
    occurrence: 1,
    columnKey: '',
    label: '',
    origin: '',
    scope: '',
  };
}

function shell(partial) {
  return {
    id: partial.id,
    label: partial.label,
    type: partial.type,
    role: partial.role || 'compare',
    locked: !!partial.locked,
    custom: !!partial.custom,
    currentMapping: emptyClientMapping(),
    previousMapping: emptyClientMapping(),
    aeMapping: emptyAeMapping(),
  };
}

export function defaultComparisonFields() {
  return [
    shell({ id: 'property_id', label: 'Property ID', type: 'identifier', role: 'identifier', locked: true }),
    shell({ id: 'unit_id', label: 'Unit ID', type: 'identifier', role: 'identifier', locked: true }),
    shell({ id: 'unit_name', label: 'Unit Name', type: 'text' }),
    shell({ id: 'tenant_name', label: 'Tenant Name', type: 'text' }),
    shell({ id: 'lease_start', label: 'Lease Start', type: 'date' }),
    shell({ id: 'lease_end', label: 'Lease End', type: 'date' }),
    shell({ id: 'break_date', label: 'Break Date', type: 'date' }),
    shell({ id: 'review_date', label: 'Review Date', type: 'date' }),
    shell({ id: 'contracted_rent', label: 'Contracted Rent', type: 'currency' }),
  ];
}

export function fieldById(fields, id) {
  for (var i = 0; i < fields.length; i += 1) {
    if (fields[i].id === id) return fields[i];
  }
  return null;
}

export function comparisonFields(fields) {
  return (fields || []).filter(function (field) { return field.role !== 'identifier'; });
}

export function normaliseFieldName(value) {
  return String(value || '').replace(/\s+/g, ' ').trim().toLowerCase();
}

export function validateCustomElement(fields, name, type, ignoreId) {
  var label = String(name || '').replace(/\s+/g, ' ').trim();
  if (!label) return 'Enter an element name.';
  if (CUSTOM_TYPES.indexOf(type) === -1) return 'Choose a data type.';
  var key = normaliseFieldName(label);
  if (key === 'property id' || key === 'unit id') return 'Property ID and Unit ID are already the matching identifiers.';
  var duplicate = (fields || []).some(function (field) {
    return field.id !== ignoreId && normaliseFieldName(field.label) === key;
  });
  if (duplicate) return 'An element with that name already exists.';
  return '';
}

export function createCustomField(fields, name, type) {
  var error = validateCustomElement(fields, name, type, '');
  if (error) return { error: error };
  var stamp = Date.now().toString(36);
  var count = (fields || []).filter(function (field) { return field.custom; }).length + 1;
  return {
    field: shell({
      id: 'custom_' + count + '_' + stamp,
      label: String(name).replace(/\s+/g, ' ').trim(),
      type: type,
      custom: true,
    }),
  };
}

export function mappingFromColumn(column, origin, sheetName, headerRow) {
  return {
    columnIndex: column.columnIndex,
    columnLetter: column.columnLetter,
    sheetName: sheetName || '',
    headerRow: headerRow == null ? null : headerRow,
    rawHeader: column.rawHeader || '',
    secondaryHeader: column.secondaryHeader || '',
    normalizedHeader: column.normalizedHeader || '',
    origin: origin || 'manual',
    confirm: false,
  };
}

export function worksheetReady(source) {
  return !!(source && source.sheetReady === true && source.sheetName && source.model && source.model.sheetNames && source.model.sheetNames.indexOf(source.sheetName) !== -1);
}

export function clientMappingActive(mapping, source) {
  if (!worksheetReady(source)) return false;
  if (!mapping || mapping.columnIndex == null) return false;
  if (mapping.sheetName !== source.sheetName) return false;
  if (mapping.workbookId !== source.workbookId) return false;
  return true;
}

export function columnButtonLabel(mapping) {
  if (!mapping || mapping.columnIndex == null) {
    return mapping && mapping.confirm ? 'Confirm mapping' : 'Select column';
  }
  var heading = mapping.rawHeader || 'Blank heading';
  if (mapping.secondaryHeader) heading += ' / ' + mapping.secondaryHeader;
  return mapping.columnLetter + ' \u00b7 ' + heading;
}

export function aeButtonLabel(mapping) {
  if (!mapping || !mapping.field) return 'Select AE field';
  var section = mapping.section || 'General';
  return section + ' \u203a ' + mapping.field;
}
