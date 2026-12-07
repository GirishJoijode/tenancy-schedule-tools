import { parseSourceFile } from '../excel/parser.js';
import { refreshUploadGuides } from '../standardiser/uploadGuide.js';
import { escapeHtml } from '../ui/common.js';
import { aeSections, applyAeDefaults, buildAeRecords } from './aeAdapter.js';
import { comparisonTableHtml, summaryCardsHtml } from '../compare/resultsView.js';
import { comparableFields, compareRecords, readiness } from './engine.js';
import { datasetSummary, extractClientRecords } from './extract.js';
import { downloadComparison } from './exportWorkbook.js';
import {
  aeButtonLabel,
  columnButtonLabel,
  comparisonFields,
  createCustomField,
  defaultComparisonFields,
  emptyAeMapping,
  clientMappingActive,
  emptyClientMapping,
  fieldById,
  mappingFromColumn,
  validateCustomElement,
  worksheetReady,
} from './fields.js';
import { applyMirror } from './mirror.js';
import { columnCatalogue, getSheetMatrix, readClientWorkbook, retargetMapping, suggestHeader, suggestSheetName } from './workbook.js';

var state = null;

function emptySource() {
  return {
    model: null,
    fileName: '',
    sheetName: '',
    sheetReady: false,
    sheetSuggested: false,
    workbookId: 0,
    headerRow: 1,
    secondaryRow: '',
    firstDataRow: 2,
    lastDataRow: '',
    carryProperty: false,
    error: '',
  };
}

function freshState() {
  return {
    basis: 'previous',
    fields: defaultComparisonFields(),
    current: emptySource(),
    previous: emptySource(),
    aeProperty: null,
    aeUnit: null,
    result: null,
    query: '',
    statusFilter: 'changed',
    chartOpen: false,
    fieldFilter: '',
    propertyFilter: '',
    expanded: '',
    adding: false,
    draftName: '',
    draftType: 'text',
    draftError: '',
    renaming: '',
    exceptionsOpen: false,
    picker: null,
    aePicker: null,
  };
}

function root() {
  return document.getElementById('cc-root');
}

function invalidate() {
  state.result = null;
  state.expanded = '';
}

function mapKey(side) {
  if (side === 'previous') return 'previousMapping';
  if (side === 'ae') return 'aeMapping';
  return 'currentMapping';
}

function catalogueFor(source) {
  if (!source.model || !source.sheetName) return [];
  var matrix = getSheetMatrix(source.model, source.sheetName);
  var secondary = source.secondaryRow === '' ? null : Number(source.secondaryRow) - 1;
  return columnCatalogue(matrix, Math.max(0, Number(source.headerRow) - 1), secondary);
}

function stampMappings(side) {
  var source = state[side];
  if (!worksheetReady(source)) return;
  var key = mapKey(side);
  state.fields.forEach(function (field) {
    var mapping = field[key];
    if (mapping && mapping.columnIndex != null && mapping.sheetName === source.sheetName) mapping.workbookId = source.workbookId;
  });
}

function refreshSide(side) {
  var source = state[side];
  if (!worksheetReady(source)) return;
  var columns = catalogueFor(source);
  var key = mapKey(side);
  state.fields.forEach(function (field) {
    field[key] = retargetMapping(field[key], columns, source.sheetName, Number(source.headerRow) - 1);
  });
  stampMappings(side);
  if (worksheetReady(state.current) && worksheetReady(state.previous)) mirrorPrevious(false);
}

function mirrorPrevious(force) {
  if (!worksheetReady(state.previous) || !worksheetReady(state.current)) return;
  applyMirror(state.fields, catalogueFor(state.previous), state.previous.sheetName, Number(state.previous.headerRow) - 1, { force: !!force });
  stampMappings('previous');
}

function sideView(side) {
  var key = mapKey(side);
  var source = state[side];
  return state.fields.map(function (field) {
    var mapping = clientMappingActive(field[key], source) ? field[key] : emptyClientMapping();
    return { id: field.id, label: field.label, type: field.type === 'identifier' ? 'identifier' : field.type, role: field.role, mapping: mapping };
  });
}

function sourceConfig(source) {
  return {
    sheetName: source.sheetName,
    carryProperty: !!source.carryProperty,
  };
}

function liveClient(side) {
  var source = state[side];
  if (!worksheetReady(source)) return null;
  var property = fieldById(state.fields, 'property_id')[mapKey(side)];
  var unit = fieldById(state.fields, 'unit_id')[mapKey(side)];
  if (!clientMappingActive(property, source) || !clientMappingActive(unit, source)) return null;
  return extractClientRecords(getSheetMatrix(source.model, source.sheetName), sourceConfig(source), sideView(side));
}

function parsedOk(parsed) {
  return !!(parsed && parsed.columns && !parsed.error);
}

function liveAe() {
  if (!parsedOk(state.aeProperty) || !parsedOk(state.aeUnit)) return null;
  var property = fieldById(state.fields, 'property_id').aeMapping;
  var unit = fieldById(state.fields, 'unit_id').aeMapping;
  if (!property || !property.field || !unit || !unit.field) return null;
  return buildAeRecords(state.aeProperty, state.aeUnit, state.fields);
}

function mappedBoth(field) {
  var rightKey = state.basis === 'ae' ? 'aeMapping' : 'previousMapping';
  var left = clientMappingActive(field.currentMapping, state.current);
  var right = rightKey === 'aeMapping' ? !!(field.aeMapping && field.aeMapping.field) : clientMappingActive(field.previousMapping, state.previous);
  return { left: left, right: right };
}

function collectReadiness() {
  var partial = [];
  var paired = 0;
  comparisonFields(state.fields).forEach(function (field) {
    var sides = mappedBoth(field);
    if (sides.left && sides.right) paired += 1;
    else if (sides.left || sides.right) partial.push(field.label);
  });
  var property = mappedBoth(fieldById(state.fields, 'property_id'));
  var unit = mappedBoth(fieldById(state.fields, 'unit_id'));
  return readiness({
    mode: state.basis,
    currentReady: !!state.current.model,
    rightReady: state.basis === 'ae' ? parsedOk(state.aeProperty) && parsedOk(state.aeUnit) : !!state.previous.model,
    currentSheet: worksheetReady(state.current) ? state.current.sheetName : '',
    previousSheet: worksheetReady(state.previous) ? state.previous.sheetName : '',
    headerInvalid: false,
    propertyMapped: property,
    unitMapped: unit,
    partialFields: partial,
    pairedCount: paired,
    compareCount: comparisonFields(state.fields).length,
  });
}

function loadClient(file, side) {
  file.arrayBuffer().then(function (buffer) {
    var model = readClientWorkbook(buffer, file.name);
    var source = state[side];
    source.model = model;
    source.fileName = file.name;
    source.error = '';
    source.workbookId = (source.workbookId || 0) + 1;
    source.sheetName = '';
    source.sheetReady = false;
    source.sheetSuggested = false;
    var suggested = suggestSheetName(model.sheetNames);
    if (suggested) {
      source.sheetSuggested = model.sheetNames.length > 1;
      applySheet(side, suggested);
    } else {
      invalidate();
      render();
    }
  }).catch(function (error) {
    state[side].error = error && error.message ? error.message : 'The workbook could not be read.';
    state[side].model = null;
    render();
  });
}

function applySheet(side, sheetName) {
  var source = state[side];
  var known = !!(source.model && source.model.sheetNames && sheetName && source.model.sheetNames.indexOf(sheetName) !== -1);
  if (!known) {
    source.sheetName = '';
    source.sheetReady = false;
    source.sheetSuggested = false;
    invalidate();
    render();
    return;
  }
  var matrix = getSheetMatrix(source.model, sheetName);
  var suggestion = suggestHeader(matrix);
  source.sheetName = sheetName;
  source.headerRow = suggestion.headerRow + 1;
  source.firstDataRow = Math.min(matrix.rowCount, suggestion.firstDataRow + 1);
  source.secondaryRow = '';
  source.lastDataRow = '';
  source.sheetReady = true;
  refreshSide(side);
  invalidate();
  render();
}

function loadAe(file, kind) {
  parseSourceFile(file, kind).then(function (parsed) {
    if (kind === 'property') state.aeProperty = parsed;
    else state.aeUnit = parsed;
    if (parsedOk(state.aeProperty) && parsedOk(state.aeUnit)) applyAeDefaults(state.fields, state.aeProperty, state.aeUnit);
    invalidate();
    render();
  }).catch(function (error) {
    var message = error && error.message ? error.message : 'The AE workbook could not be read.';
    if (kind === 'property') state.aeProperty = { error: message };
    else state.aeUnit = { error: message };
    render();
  });
}

function runComparison() {
  var check = collectReadiness();
  if (!check.ready) return;
  var left = liveClient('current');
  var right = state.basis === 'ae' ? liveAe() : liveClient('previous');
  var fields = comparableFields(state.fields, 'currentMapping', state.basis === 'ae' ? 'aeMapping' : 'previousMapping');
  state.result = compareRecords(left.records, right.records, fields, state.basis);
  state.statusFilter = 'changed';
  state.fieldFilter = '';
  state.propertyFilter = '';
  state.expanded = '';
  render();
}

function optionList(items, selected, placeholder) {
  var html = placeholder ? '<option value="">' + escapeHtml(placeholder) + '</option>' : '';
  items.forEach(function (item) {
    var value = typeof item === 'string' ? item : item.value;
    var label = typeof item === 'string' ? item : item.label;
    html += '<option value="' + escapeHtml(value) + '"' + (String(value) === String(selected) ? ' selected' : '') + '>' + escapeHtml(label) + '</option>';
  });
  return html;
}

function emptyDropzone(id, label, prompt, attr, guide) {
  var error = '';
  if (attr === 'data-cc-file' && state[id] && state[id].error && !state[id].model) error = state[id].error;
  if (attr === 'data-cc-ae') {
    var parsed = id === 'property' ? state.aeProperty : state.aeUnit;
    if (parsed && parsed.error) error = parsed.error;
  }
  return '<div class="dropzone' + (error ? ' has-error' : '') + '" data-cc-zone="' + escapeHtml(id) + '" tabindex="0">' +
    '<div class="dropzone-label"><span>' + escapeHtml(label) + '</span>' + (guide || '') + '</div>' +
    (error
      ? '<div class="dropzone-error">' + escapeHtml(error) + '</div>'
      : '<div class="dropzone-idle"><p class="dropzone-prompt">' + escapeHtml(prompt) + '</p><p class="dropzone-or">or</p><button type="button" class="browse-btn" data-cc-browse="' + escapeHtml(id) + '">Browse File</button></div>') +
    '<input class="cc-file-input" type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" ' + attr + '="' + escapeHtml(id) + '">' +
    '</div>';
}

function fileCard(side, extra) {
  var source = state[side];
  var title = side === 'current' ? 'Current Client TS' : 'Previous Client TS';
  var prompt = side === 'current'
    ? 'Drag and drop current tenancy schedule .xlsx file here'
    : 'Drag and drop previous tenancy schedule .xlsx file here';
  if (!source.model) return emptyDropzone(side, title, prompt, 'data-cc-file');
  var names = source.model.sheetNames;
  var pending = !worksheetReady(source);
  var sheetControl = names.length === 1
    ? '<div class="cc-sheet-field"><span>Worksheet</span><p class="cc-sheet-fixed"><strong>' + escapeHtml(names[0]) + '</strong></p></div>'
    : '<label class="cc-sheet-field"><span>Worksheet</span><select class="cc-sheet-select' + (pending ? ' is-pending' : '') + '" data-cc-sheet="' + side + '" aria-describedby="cc-sheet-status-' + side + '">' + optionList(names, source.sheetName, 'Select worksheet') + '</select></label>';
  var status = pending
    ? '<p class="cc-sheet-status is-warn" id="cc-sheet-status-' + side + '" role="status">' + warnIcon() + '<span>Select a worksheet to enable column mapping.</span></p>'
    : '<p class="cc-sheet-status is-ready" id="cc-sheet-status-' + side + '">' + readyIcon() + '<span>Ready for column mapping</span></p>';
  var advanced = '<details class="cc-advanced"><summary>Advanced</summary><label class="cc-check"><input type="checkbox" data-cc-carry="' + side + '"' + (source.carryProperty ? ' checked' : '') + '>Carry a blank Property ID down within the same table</label><p class="cc-note">Off by default. A blank row or repeated header stops the carry. Merged cells are handled separately.</p></details>';
  return '<section class="cc-loaded"><header class="cc-loaded-head"><div><div class="dropzone-label"><span>' + title + '</span></div><p class="cc-filename" title="' + escapeHtml(source.fileName) + '">' + escapeHtml(source.fileName) + '</p><p class="cc-file-meta">' + names.length + ' worksheet' + (names.length === 1 ? '' : 's') + '</p></div>' +
    '<div class="cc-file-actions"><label class="previous-action cc-replace">Replace<input type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" data-cc-file="' + side + '"></label>' +
    '<button type="button" class="previous-action" data-cc-remove="' + side + '">Remove</button></div></header><div class="cc-sheet-slot">' + sheetControl + status + '</div>' + (extra || '') + advanced + '</section>';
}

function warnIcon() {
  return '<svg class="cc-sheet-icon" viewBox="0 0 16 16" width="14" height="14" aria-hidden="true" focusable="false"><path d="M8 1.8 14.4 13.4H1.6L8 1.8z" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linejoin="round"></path><path d="M8 6.1v3.3" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round"></path><circle cx="8" cy="11.2" r="0.7" fill="currentColor"></circle></svg>';
}

function readyIcon() {
  return '<svg class="cc-sheet-icon" viewBox="0 0 16 16" width="14" height="14" aria-hidden="true" focusable="false"><circle cx="8" cy="8" r="6.15" fill="none" stroke="currentColor" stroke-width="1.3"></circle><path d="M4.9 8.15 7 10.25 11.15 5.9" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round"></path></svg>';
}

function visibleClientMapping(mapping, source) {
  if (!worksheetReady(source) || !mapping) return null;
  if (mapping.columnIndex != null) return clientMappingActive(mapping, source) ? mapping : null;
  if (mapping.sheetName && mapping.sheetName !== source.sheetName) return null;
  return mapping;
}

function mappingRows(side) {
  var key = mapKey(side);
  var html = '<div class="cc-map-head">Matching identifiers</div>';
  state.fields.forEach(function (field) {
    if (field.role === 'identifier') html += fieldRow(field, side, key, true);
  });
  html += '<div class="cc-map-head">Comparison fields</div>';
  comparisonFields(state.fields).forEach(function (field, index, list) {
    html += fieldRow(field, side, key, false, index, list.length);
  });
  if (side === 'previous') {
    var mirrorOff = !worksheetReady(state.previous) || !worksheetReady(state.current);
    var mirrorTitle = mirrorOff ? ' title="Select a worksheet first."' : '';
    var mirrorDisabled = mirrorOff ? ' disabled' : '';
    html += '<div class="cc-mirror"><button type="button" class="btn-compact" data-cc-mirror' + mirrorDisabled + mirrorTitle + '>Mirror current mappings</button><button type="button" class="btn-compact" data-cc-reset-mirror' + mirrorDisabled + mirrorTitle + '>Reset overrides</button></div>';
  }
  return html;
}

function columnIcon() {
  return '<svg class="cc-map-icon" viewBox="0 0 16 16" width="14" height="14" aria-hidden="true" focusable="false"><rect x="1.5" y="2" width="4" height="12" rx="0.6" fill="none" stroke="currentColor" stroke-width="1.3"></rect><rect x="10.5" y="2" width="4" height="12" rx="0.6" fill="none" stroke="currentColor" stroke-width="1.3"></rect></svg>';
}

function gripIcon() {
  return '<svg width="10" height="14" viewBox="0 0 10 14" aria-hidden="true" focusable="false"><circle cx="2" cy="2" r="1.1"></circle><circle cx="8" cy="2" r="1.1"></circle><circle cx="2" cy="7" r="1.1"></circle><circle cx="8" cy="7" r="1.1"></circle><circle cx="2" cy="12" r="1.1"></circle><circle cx="8" cy="12" r="1.1"></circle></svg>';
}

function fieldRow(field, side, key, identifier) {
  var locked = side !== 'ae' && !worksheetReady(state[side]);
  var mapping = side === 'ae' ? field[key] : (locked ? null : visibleClientMapping(field[key], state[side]));
  var label = side === 'ae' ? aeButtonLabel(mapping) : columnButtonLabel(mapping);
  var mapped = mapping && (mapping.columnIndex != null || mapping.field);
  var origin = mapping && mapping.origin ? mapping.origin : '';
  var tip = locked ? 'Select a worksheet first.' : label + (origin ? ' (' + origin + ')' : '');
  var grip = identifier
    ? '<span class="cc-grip-slot"></span>'
    : (side === 'current'
      ? '<button type="button" class="cc-grip" draggable="true" data-cc-drag="' + escapeHtml(field.id) + '" aria-label="Reorder ' + escapeHtml(field.label) + '" title="Drag to reorder. Use Alt and the arrow keys while this handle is focused.">' + gripIcon() + '</button>'
      : '<span class="cc-grip-slot"></span>');
  var name = escapeHtml(field.label);
  if (state.renaming === field.id && side === 'current' && field.custom) {
    name = '<input class="cc-rename" data-cc-rename-input="' + escapeHtml(field.id) + '" value="' + escapeHtml(field.label) + '" aria-label="Element name">';
  } else if (field.custom && side === 'current') {
    name += '<button type="button" class="btn-text" data-cc-rename="' + escapeHtml(field.id) + '">Rename</button>';
  }
  var clear = mapped
    ? '<button type="button" class="cc-map-clear" data-cc-unlink="' + escapeHtml(field.id) + '" data-cc-side="' + side + '" aria-label="Clear ' + escapeHtml(field.label) + ' mapping" title="Clear mapping">×</button>'
    : '';
  var remove = !identifier && side === 'current'
    ? '<button type="button" class="cc-remove" data-cc-delete="' + escapeHtml(field.id) + '" aria-label="Remove ' + escapeHtml(field.label) + '" title="Remove field">×</button>'
    : '<span class="cc-icon-slot"></span>';
  return '<div class="cc-field' + (identifier ? ' is-id' : '') + '"' + (identifier ? '' : ' data-cc-drop-field="' + escapeHtml(field.id) + '"') + '>' +
    grip + '<span class="cc-field-name">' + name + '</span><span class="cc-map-slot' + (locked ? ' is-locked' : '') + '"' + (locked ? ' title="Select a worksheet first."' : '') + '><button type="button" class="cc-map' + (mapped ? ' is-set' : '') + ' is-' + escapeHtml(origin || 'empty') + '" data-cc-pick="' + escapeHtml(field.id) + '" data-cc-side="' + side + '" title="' + escapeHtml(tip) + '"' + (locked ? ' disabled' : '') + '>' + columnIcon() + '<span>' + escapeHtml(label) + '</span></button>' + clear + '</span>' + remove + '</div>';
}

function addElementForm() {
  if (!state.adding) return '<button type="button" class="btn-compact cc-add" data-cc-add><span aria-hidden="true">+</span> Add element</button>';
  return '<form class="cc-add-form" data-cc-add-form><input data-cc-new-name placeholder="Element name" value="' + escapeHtml(state.draftName) + '" aria-label="Element name">' +
    '<select data-cc-new-type aria-label="Data type">' + optionList([
      { value: 'text', label: 'Text' }, { value: 'number', label: 'Number' }, { value: 'currency', label: 'Currency' },
      { value: 'date', label: 'Date' }, { value: 'percentage', label: 'Percentage' }, { value: 'boolean', label: 'Boolean' },
    ], state.draftType) + '</select><button type="submit" class="btn-compact">Add</button><button type="button" class="btn-compact" data-cc-add-cancel>Cancel</button>' +
    (state.draftError ? '<p class="cc-error">' + escapeHtml(state.draftError) + '</p>' : '') + '</form>';
}

function displayValue(value) {
  if (!value || value.state === 'blank' || value.state === 'unmapped') return '';
  var text = value.display == null ? '' : String(value.display);
  if (!text || text === 'undefined' || text === 'NaN' || text === 'Invalid Date' || text === '£NaN') return '';
  return text;
}

function viewStatus(status) {
  if (status === 'currentOnly') return 'new';
  if (status === 'comparisonOnly') return 'removed';
  return status;
}

function resultViewPairs(result) {
  var fields = result.fields || [];
  var ae = result.mode === 'ae';
  var pairs = (result.rows || []).map(function (row) {
    var status = viewStatus(row.status);
    var directions = {};
    var changedFields = [];
    (row.differences || []).forEach(function (diff) {
      changedFields.push(diff.fieldId);
      if ((diff.type === 'currency' || diff.type === 'number' || diff.type === 'percentage') && (diff.direction === 'up' || diff.direction === 'down')) {
        directions[diff.fieldId] = diff.direction;
      }
    });
    function sideValues(record) {
      if (!record) return null;
      var values = {};
      fields.forEach(function (field) {
        values[field.id] = displayValue(record.values && record.values[field.id]);
      });
      return { values: values };
    }
    var changes = status === 'changed'
      ? (row.differences || []).map(function (diff) { return diff.label; }).join(', ')
      : status === 'new' ? (ae ? 'Client only' : 'New unit')
        : status === 'removed' ? (ae ? 'AE only' : 'Removed unit')
          : status === 'ambiguous' ? 'Ambiguous match key' + (row.sourceRow ? ' · source row ' + row.sourceRow : '')
            : status === 'missing' ? (row.missingReason || 'Missing identifier') + (row.sourceRow ? ' · source row ' + row.sourceRow : '')
              : '';
    var search = [row.propertyId, row.unitId, row.tenantName, changes];
    ['left', 'right'].forEach(function (side) {
      var record = row[side];
      if (!record || !record.values) return;
      fields.forEach(function (field) {
        var value = record.values[field.id];
        if (value && value.display) search.push(value.display);
      });
    });
    return {
      status: status,
      propertyName: row.propertyId || '',
      unitName: row.unitId || '',
      propertyKey: row.propertyId || '(blank property)',
      changedFields: changedFields,
      directions: directions,
      changesText: changes,
      searchText: search.join(' '),
      current: sideValues(row.left),
      previous: sideValues(row.right),
      singleSide: status === 'ambiguous' || status === 'missing' ? (row.left ? 'current' : 'previous') : null,
    };
  });
  var rank = {};
  var order = 0;
  pairs.forEach(function (pair) {
    if (rank[pair.propertyKey] == null) rank[pair.propertyKey] = order++;
  });
  pairs.sort(function (a, b) {
    if (rank[a.propertyKey] !== rank[b.propertyKey]) return rank[a.propertyKey] - rank[b.propertyKey];
    return String(a.unitName).localeCompare(String(b.unitName), undefined, { numeric: true });
  });
  return pairs;
}

function resultsHtml() {
  if (!state.result) return '';
  var result = state.result;
  var ae = result.mode === 'ae';
  var summary = result.summary;
  var unchanged = summary.matched - summary.differences;
  var cards = summaryCardsHtml(ae ? [
    { label: 'Client TS', value: summary.current },
    { label: 'AE TS', value: summary.comparison },
    { label: 'Matched', value: summary.matched },
    { label: 'Changed', value: summary.differences, tone: 'stat-changed' },
    { label: 'Unchanged', value: unchanged },
    { label: 'Client Only', value: summary.currentOnly, tone: 'stat-new' },
    { label: 'AE Only', value: summary.comparisonOnly, tone: 'stat-removed' },
    { label: 'Ambiguous', value: summary.ambiguous, tone: 'stat-ambiguous' },
  ] : [
    { label: 'Current TS', value: summary.current },
    { label: 'Previous TS', value: summary.comparison },
    { label: 'Matched', value: summary.matched },
    { label: 'Changed', value: summary.differences, tone: 'stat-changed' },
    { label: 'Unchanged', value: unchanged },
    { label: 'New Units', value: summary.currentOnly, tone: 'stat-new' },
    { label: 'Removed Units', value: summary.comparisonOnly, tone: 'stat-removed' },
    { label: 'Ambiguous', value: summary.ambiguous, tone: 'stat-ambiguous' },
  ]);
  var filters = ae
    ? [['all', 'All'], ['changed', 'Changed'], ['unchanged', 'Unchanged'], ['new', 'Client Only'], ['removed', 'AE Only'], ['ambiguous', 'Ambiguous']]
    : [['all', 'All'], ['changed', 'Changed'], ['unchanged', 'Unchanged'], ['new', 'New'], ['removed', 'Removed'], ['ambiguous', 'Ambiguous']];
  var filterButtons = filters.map(function (item) {
    return '<button type="button" class="compare-filter-btn' + (state.statusFilter === item[0] ? ' active' : '') + '" data-cc-result-filter="' + item[0] + '">' + item[1] + '</button>';
  }).join('');
  var properties = [];
  result.rows.forEach(function (row) {
    if (row.propertyId && properties.indexOf(row.propertyId) === -1) properties.push(row.propertyId);
  });
  var fieldOptions = (result.fields || []).map(function (field) { return { value: field.id, label: field.label }; });
  var max = summary.fieldCounts.reduce(function (peak, field) { return Math.max(peak, field.count); }, 1);
  var bars = summary.fieldCounts.map(function (field) {
    return '<button type="button" class="cc-bar' + (state.fieldFilter === field.id ? ' is-on' : '') + '" data-cc-bar="' + escapeHtml(field.id) + '"><span>' + escapeHtml(field.label) + '</span><span class="cc-bar-track"><span style="width:' + Math.max(4, Math.round(field.count / max * 100)) + '%"></span></span><strong>' + field.count + '</strong></button>';
  }).join('') || '<p class="cc-note">No field differences in this comparison.</p>';
  var table = comparisonTableHtml({
    columns: (result.fields || []).map(function (field) { return { id: field.id, label: field.label }; }),
    pairs: resultViewPairs(result),
    identityLabels: { property: 'Property ID', unit: 'Unit ID' },
    versionLabels: ae ? { current: 'CLIENT', previous: 'AE' } : { current: 'CURRENT', previous: 'PREVIOUS' },
    statusLabels: ae
      ? { changed: 'DIFFERENCES FOUND', unchanged: 'MATCHED', new: 'CLIENT ONLY', removed: 'AE ONLY', ambiguous: 'AMBIGUOUS', missing: 'MISSING' }
      : { changed: 'CHANGED', unchanged: 'UNCHANGED', new: 'NEW', removed: 'REMOVED', ambiguous: 'AMBIGUOUS', missing: 'MISSING' },
    absentLabels: ae
      ? { current: 'Not present in client TS', previous: 'Not present in AE' }
      : { current: 'Not present in current TS', previous: 'Not present in previous TS' },
    filter: {
      status: state.statusFilter || 'changed',
      search: state.query,
      property: state.propertyFilter,
      field: state.fieldFilter,
    },
  });
  return '<section class="compare-results"><h2 class="compare-results-title">Comparison Summary</h2><div class="compare-summary">' + cards + '</div>' +
    '<details class="cc-field-chart" data-cc-chart' + (state.chartOpen ? ' open' : '') + '><summary>Differences by field</summary><div class="cc-bars">' + bars + '</div></details>' +
    '<div class="compare-toolbar"><div class="compare-filters" role="tablist" aria-label="Result filters">' + filterButtons + '</div>' +
    '<input class="compare-search" type="search" data-cc-query placeholder="Search property, unit or tenant..." value="' + escapeHtml(state.query) + '">' +
    '<select class="compare-select" data-cc-property aria-label="Property">' + optionList(properties, state.propertyFilter, 'All properties') + '</select>' +
    '<select class="compare-select" data-cc-fieldfilter aria-label="Changed field">' + optionList(fieldOptions, state.fieldFilter, 'All changed fields') + '</select></div>' +
    '<div class="compare-table-wrap"><table class="compare-table"><thead>' + table.head + '</thead><tbody>' + table.body + '</tbody></table></div></section>';
}

function aeFileBlock(kind, title, prompt) {
  var parsed = kind === 'property' ? state.aeProperty : state.aeUnit;
  var guide = '<button type="button" class="upload-guide-trigger" data-upload-guide="' + kind + '" aria-label="How to prepare the ' + escapeHtml(title) + '" aria-expanded="false" aria-controls="upload-guide" aria-haspopup="dialog"><svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true" focusable="false"><circle cx="8" cy="8" r="6.25" fill="none" stroke="currentColor" stroke-width="1.3"></circle><path d="M8 7.15V11.2" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round"></path><circle cx="8" cy="4.9" r="0.75" fill="currentColor"></circle></svg></button>';
  if (!parsedOk(parsed)) return emptyDropzone(kind, title, prompt, 'data-cc-ae', guide);
  return '<section class="cc-loaded cc-loaded-compact"><header class="cc-loaded-head"><div><div class="dropzone-label"><span>' + escapeHtml(title) + '</span>' + guide + '</div><p class="cc-filename">' + escapeHtml(parsed.fileName) + '</p><p class="cc-file-meta">' + escapeHtml(parsed.sheetName || '') + (parsed.dataRowCount != null ? ' · ' + parsed.dataRowCount + ' rows' : '') + '</p></div>' +
    '<div class="cc-file-actions"><label class="previous-action cc-replace">Replace<input type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" data-cc-ae="' + kind + '"></label>' +
    '<button type="button" class="previous-action" data-cc-ae-remove="' + kind + '">Remove</button></div></header></section>';
}

function aePanel() {
  var loaded = parsedOk(state.aeProperty) || parsedOk(state.aeUnit);
  return '<div class="cc-ae-stack">' +
    aeFileBlock('property', 'AE Property Level File', 'Drag and drop Property Level .xlsx file here') +
    aeFileBlock('unit', 'AE Unit / TS Level File', 'Drag and drop Unit / TS Level .xlsx file here') +
    (loaded ? '<section class="cc-loaded"><p class="cc-file-meta">Standard fields use the existing AE source definitions. Review Property ID and Unit ID before comparing. Matching is exact.</p>' + mappingRows('ae') + '</section>' : '') +
    '</div>';
}

function recordStatus(side, extracted) {
  var source = state[side];
  if (!source || !source.model) return source && source.error ? 'File could not be read' : 'No file loaded';
  var property = fieldById(state.fields, 'property_id')[mapKey(side)];
  var unit = fieldById(state.fields, 'unit_id')[mapKey(side)];
  if (!clientMappingActive(property, source) || !clientMappingActive(unit, source) || !extracted) {
    return 'File loaded — mapping required';
  }
  var count = datasetSummary(extracted).records;
  return count + ' record' + (count === 1 ? '' : 's') + ' identified';
}

function aeCardStatus() {
  var property = parsedOk(state.aeProperty);
  var unit = parsedOk(state.aeUnit);
  if (property && unit) return 'Property and Unit files loaded';
  if (property || unit) return '1 of 2 files loaded';
  if ((state.aeProperty && state.aeProperty.error) || (state.aeUnit && state.aeUnit.error)) return 'File could not be read';
  return 'No file loaded';
}

function nextMessage(check) {
  if (state.basis === 'ae') {
    var clientReady = !!state.current.model;
    var propertyReady = parsedOk(state.aeProperty);
    var unitReady = parsedOk(state.aeUnit);
    if (!clientReady && !propertyReady && !unitReady) return 'Upload the client tenancy schedule and both AE exports to begin.';
    if (!clientReady) return 'Upload the client tenancy schedule to begin.';
    if (!propertyReady && !unitReady) return 'Upload both AE Property and Unit exports to begin.';
    if (!propertyReady) return 'Upload the AE Property Level file to continue.';
    if (!unitReady) return 'Upload the AE Unit / TS Level file to continue.';
  } else if (!state.current.model || !state.previous.model) {
    if (!state.current.model && !state.previous.model) return 'Upload the current and previous tenancy schedules to begin.';
    if (!state.current.model) return 'Upload the current tenancy schedule to begin.';
    return 'Upload the previous tenancy schedule to begin.';
  }
  if ((state.current.model && !worksheetReady(state.current)) || (state.basis !== 'ae' && state.previous.model && !worksheetReady(state.previous))) {
    return 'Select the worksheet that contains the tenancy records.';
  }
  var property = mappedBoth(fieldById(state.fields, 'property_id'));
  var unit = mappedBoth(fieldById(state.fields, 'unit_id'));
  if (!property.left || !property.right || !unit.left || !unit.right) {
    return 'Map Property ID and Unit ID on both schedules to continue.';
  }
  if (!check.pairedCount) return 'Map at least one comparison field on both schedules to enable comparison.';
  if (check.partialCount) return 'Finish or remove comparison fields that are mapped on only one side.';
  if (check.ready) {
    return state.basis === 'ae'
      ? 'The client schedule and AE exports are ready for comparison.'
      : 'Both schedules are ready for comparison.';
  }
  return check.issues[0] || 'Review the comparison setup before continuing.';
}

function exceptionLines(leftExtract, rightExtract) {
  var lines = [];
  function add(label, extracted) {
    if (!extracted) return;
    var summary = datasetSummary(extracted);
    if (summary.incomplete) lines.push(label + ': ' + summary.incomplete + ' incomplete identifier row' + (summary.incomplete === 1 ? '' : 's') + '.');
    if (summary.duplicateKeys) lines.push(label + ': ' + summary.duplicateKeys + ' duplicate matching key' + (summary.duplicateKeys === 1 ? '' : 's') + '.');
    var headerRows = extracted.excludedHeaderRows || [];
    if (headerRows.length) lines.push(label + ': header row' + (headerRows.length === 1 ? '' : 's') + ' ' + headerRows.join(', ') + ' excluded.');
    else if (summary.excludedHeaders) lines.push(label + ': ' + summary.excludedHeaders + ' header row' + (summary.excludedHeaders === 1 ? '' : 's') + ' excluded.');
  }
  add('Current', leftExtract);
  add(state.basis === 'ae' ? 'AE' : 'Previous', rightExtract);
  var partial = [];
  comparisonFields(state.fields).forEach(function (field) {
    var sides = mappedBoth(field);
    if ((sides.left || sides.right) && !(sides.left && sides.right)) partial.push(field.label);
  });
  if (partial.length) lines.push('Mapped on one side only: ' + partial.join(', ') + '.');
  return lines;
}

function statusCard(label, value) {
  return '<div class="status-card"><h2>' + escapeHtml(label) + '</h2><div class="status-lines"><div>' + escapeHtml(value) + '</div></div></div>';
}

function actionPanel(check, leftExtract, rightExtract) {
  var lines = exceptionLines(leftExtract, rightExtract);
  var details = lines.length
    ? '<details class="cc-exceptions"><summary>Review data exceptions</summary><ul>' + lines.map(function (line) { return '<li>' + escapeHtml(line) + '</li>'; }).join('') + '</ul></details>'
    : '';
  return '<section class="status-panel" aria-label="Comparison status"><div class="status-grid">' +
    statusCard('Current Client TS', recordStatus('current', leftExtract)) +
    statusCard(state.basis === 'ae' ? 'AE Exports' : 'Previous Client TS', state.basis === 'ae' ? aeCardStatus() : recordStatus('previous', rightExtract)) +
    statusCard('Comparison Fields', check.pairedCount + ' of ' + comparisonFields(state.fields).length + ' mapped') +
    '</div><div class="generate-area"><div class="generate-actions">' +
    '<button type="button" class="generate-btn" data-cc-run' + (check.ready ? '' : ' disabled') + '>Compare Tenancy Schedules</button>' +
    '<button type="button" class="am-queries-btn" data-cc-download' + (state.result ? '' : ' disabled') + '>Download Comparison</button>' +
    '<button type="button" class="am-queries-btn" data-cc-clear-results' + (state.result ? '' : ' disabled') + '>Clear Comparison</button>' +
    '</div><button type="button" class="report-reset" data-cc-reset-maps>Reset Mappings</button>' +
    '<p class="generate-hint">' + escapeHtml(nextMessage(check)) + '</p>' + details + '</div></section>';
}

function render() {
  var node = root();
  if (!node || !state) return;
  var scroll = window.scrollY;
  var check = collectReadiness();
  var leftExtract = liveClient('current');
  var rightExtract = state.basis === 'ae' ? liveAe() : liveClient('previous');
  var rightPanel = state.basis === 'ae' ? aePanel() : fileCard('previous', state.previous.model ? mappingRows('previous') : '');
  node.innerHTML =
    '<section class="cc-page"><div class="cc-basis-wrap"><span>Comparison basis</span><div class="cc-basis segmented segmented-secondary" role="tablist"><button type="button" data-cc-basis="previous"' + (state.basis === 'previous' ? ' class="is-on" aria-selected="true"' : ' aria-selected="false"') + '>Client TS vs Previous TS</button><button type="button" data-cc-basis="ae"' + (state.basis === 'ae' ? ' class="is-on" aria-selected="true"' : ' aria-selected="false"') + '>Client TS vs AE</button></div></div>' +
    '<div class="cc-columns"><div>' + fileCard('current', state.current.model ? mappingRows('current') + addElementForm() : '') + '</div><div>' + rightPanel + '</div></div>' +
    actionPanel(check, leftExtract, rightExtract) + resultsHtml() + '</section>';
  refreshUploadGuides(node);
  window.scrollTo(0, scroll);
}

function openPicker(fieldId, side, trigger) {
  state.picker = { fieldId: fieldId, side: side, search: '', rows: 16, trigger: trigger };
  renderPicker();
}

function renderPicker() {
  var host = document.getElementById('cc-picker');
  var picker = state.picker;
  if (!host || !picker) return;
  var source = state[picker.side];
  var field = fieldById(state.fields, picker.fieldId);
  var matrix = getSheetMatrix(source.model, source.sheetName);
  var columns = catalogueFor(source);
  var query = picker.search.trim().toLowerCase();
  var start = 0;
  var end = Math.min(matrix.rowCount, start + picker.rows);
  var head = '<th class="cc-corner"></th>' + columns.map(function (column) {
    var haystack = (column.displayHeader || '') + ' ' + (column.sectionHeading || '');
    var hit = query && (column.columnLetter.toLowerCase() === query || haystack.toLowerCase().indexOf(query) !== -1);
    return '<th class="' + (hit ? 'is-hit' : '') + '" data-cc-choose="' + column.columnIndex + '">' + escapeHtml(column.columnLetter) + '</th>';
  }).join('');
  var headerIndex = Number(source.headerRow) - 1;
  function rowHtml(index, className) {
    var row = matrix.rows[index] || [];
    return '<tr class="' + className + '"><th>' + (index + 1) + '</th>' + columns.map(function (column) {
      var cell = row[column.columnIndex];
      var title = className === 'is-header' && column.sectionHeading ? ' title="' + escapeHtml(column.sectionHeading) + '"' : '';
      return '<td data-cc-choose="' + column.columnIndex + '"' + title + '>' + escapeHtml(cell && cell.text ? cell.text : '') + '</td>';
    }).join('') + '</tr>';
  }
  var contextRows = {};
  (matrix.horizontalMerges || []).forEach(function (merge) {
    if (merge.row < headerIndex) contextRows[merge.row] = true;
  });
  var body = '';
  for (var r = start; r < end; r += 1) {
    var className = r === headerIndex ? 'is-header' : (contextRows[r] ? 'is-context' : '');
    body += rowHtml(r, className);
  }
  host.classList.remove('hidden');
  host.setAttribute('aria-hidden', 'false');
  host.innerHTML = '<div class="cc-modal-backdrop" data-cc-picker-close></div><div class="cc-dialog" role="dialog" aria-modal="true" aria-labelledby="cc-picker-title"><header class="cc-dialog-head"><div><h2 id="cc-picker-title">Select source column — ' + escapeHtml(field.label) + '</h2><p>Select the column containing ' + escapeHtml(field.label) + '. ' + escapeHtml(source.fileName) + ' · ' + escapeHtml(source.sheetName) + '</p></div><button type="button" data-cc-picker-close aria-label="Close">×</button></header><div class="cc-picker-tools"><input type="search" data-cc-picker-search placeholder="Search column letter or heading" value="' + escapeHtml(picker.search) + '"><button type="button" class="btn-compact" data-cc-more-rows>More rows</button></div><div class="cc-sheet-scroll"><table class="cc-sheet"><thead><tr>' + head + '</tr></thead><tbody>' + body + '</tbody></table></div></div>';
  document.body.classList.add('cc-picker-open');
  var search = host.querySelector('[data-cc-picker-search]');
  if (search) search.focus({ preventScroll: true });
  if (query) {
    var hit = host.querySelector('.is-hit');
    var scroller = host.querySelector('.cc-sheet-scroll');
    if (hit && scroller) scroller.scrollLeft = Math.max(0, hit.offsetLeft - 48);
  }
}

function closePicker() {
  var trigger = state.picker && state.picker.trigger;
  state.picker = null;
  var host = document.getElementById('cc-picker');
  if (host) {
    host.classList.add('hidden');
    host.setAttribute('aria-hidden', 'true');
    host.innerHTML = '';
  }
  document.body.classList.remove('cc-picker-open');
  if (trigger && trigger.focus) trigger.focus({ preventScroll: true });
}

function renderAePicker() {
  var host = document.getElementById('cc-picker');
  var picker = state.aePicker;
  if (!host || !picker) return;
  var parsed = picker.file === 'property' ? state.aeProperty : state.aeUnit;
  var field = fieldById(state.fields, picker.fieldId);
  var sections = aeSections(parsed);
  var query = picker.search.trim().toLowerCase();
  var body = sections.map(function (section) {
    var fields = section.fields.filter(function (column) {
      if (!query) return true;
      return (column.field || '').toLowerCase().indexOf(query) !== -1 || (column.section || '').toLowerCase().indexOf(query) !== -1 || (column.columnLetter || '').toLowerCase() === query;
    });
    if (!fields.length) return '';
    return '<section><h3>' + escapeHtml(section.name) + '</h3>' + fields.map(function (column) {
      return '<button type="button" data-cc-ae-choose="' + escapeHtml(column.key) + '"><strong>' + escapeHtml(column.field) + '</strong><span>' + escapeHtml(column.columnLetter || '') + '</span></button>';
    }).join('') + '</section>';
  }).join('');
  host.classList.remove('hidden');
  host.setAttribute('aria-hidden', 'false');
  host.innerHTML = '<div class="cc-modal-backdrop" data-cc-ae-close></div><div class="cc-dialog" role="dialog" aria-modal="true"><header class="cc-dialog-head"><div><h2>Select AE field — ' + escapeHtml(field.label) + '</h2><p>Choose a source field. A property-level value is repeated for its units and is not summed.</p></div><button type="button" data-cc-ae-close aria-label="Close">×</button></header><div class="cc-picker-tools"><div class="cc-basis segmented segmented-compact"><button type="button" data-cc-ae-file="property"' + (picker.file === 'property' ? ' class="is-on"' : '') + '>Property level</button><button type="button" data-cc-ae-file="unit"' + (picker.file === 'unit' ? ' class="is-on"' : '') + '>Unit level</button></div><input type="search" data-cc-ae-search placeholder="Search section or field" value="' + escapeHtml(picker.search) + '"></div><div class="cc-ae-list">' + (body || '<p class="cc-note">No fields match.</p>') + '</div></div>';
  document.body.classList.add('cc-picker-open');
}

function closeAePicker() {
  var trigger = state.aePicker && state.aePicker.trigger;
  state.aePicker = null;
  var host = document.getElementById('cc-picker');
  if (host) {
    host.classList.add('hidden');
    host.innerHTML = '';
    host.setAttribute('aria-hidden', 'true');
  }
  document.body.classList.remove('cc-picker-open');
  if (trigger && trigger.focus) trigger.focus({ preventScroll: true });
}

function onClick(event) {
  var browse = event.target.closest && event.target.closest('[data-cc-browse]');
  if (browse) {
    var browseId = browse.getAttribute('data-cc-browse');
    var host = root();
    var fileInput = host && (host.querySelector('[data-cc-file="' + browseId + '"]') || host.querySelector('[data-cc-ae="' + browseId + '"]'));
    if (fileInput) fileInput.click();
    return;
  }
  var zone = event.target.closest && event.target.closest('[data-cc-zone]');
  if (zone && !(event.target.closest && event.target.closest('button, a, input, select, label, summary'))) {
    var zoneInput = zone.querySelector('input[type="file"]');
    if (zoneInput) zoneInput.click();
    return;
  }
  var basis = event.target.closest('[data-cc-basis]');
  if (basis) {
    state.basis = basis.getAttribute('data-cc-basis');
    invalidate();
    render();
    return;
  }
  var remove = event.target.closest('[data-cc-remove]');
  if (remove) {
    var removed = remove.getAttribute('data-cc-remove');
    state[removed] = emptySource();
    state.fields.forEach(function (field) { field[mapKey(removed)] = emptyClientMapping(); });
    invalidate();
    render();
    return;
  }
  var aeRemove = event.target.closest('[data-cc-ae-remove]');
  if (aeRemove) {
    if (aeRemove.getAttribute('data-cc-ae-remove') === 'property') state.aeProperty = null;
    else state.aeUnit = null;
    invalidate();
    render();
    return;
  }
  var pick = event.target.closest('[data-cc-pick]');
  if (pick) {
    var side = pick.getAttribute('data-cc-side');
    if (side === 'ae') {
      if (!state.aeProperty && !state.aeUnit) return;
      state.aePicker = { fieldId: pick.getAttribute('data-cc-pick'), file: state.aeUnit ? 'unit' : 'property', search: '', trigger: pick };
      renderAePicker();
      return;
    }
    var source = state[side];
    if (!worksheetReady(source)) return;
    openPicker(pick.getAttribute('data-cc-pick'), side, pick);
    return;
  }
  var unlink = event.target.closest('[data-cc-unlink]');
  if (unlink) {
    var field = fieldById(state.fields, unlink.getAttribute('data-cc-unlink'));
    field[mapKey(unlink.getAttribute('data-cc-side'))] = unlink.getAttribute('data-cc-side') === 'ae' ? emptyAeMapping() : emptyClientMapping();
    if (unlink.getAttribute('data-cc-side') === 'current') mirrorPrevious(false);
    invalidate();
    render();
    return;
  }
  var move = event.target.closest('[data-cc-move]');
  if (move) {
    var from = state.fields.findIndex(function (item) { return item.id === move.getAttribute('data-cc-move'); });
    var to = from + Number(move.getAttribute('data-cc-dir'));
    if (from >= 2 && to >= 2 && to < state.fields.length) {
      var moved = state.fields[from];
      state.fields.splice(from, 1);
      state.fields.splice(to, 0, moved);
      render();
    }
    return;
  }
  if (event.target.closest('[data-cc-delete]')) {
    state.fields = state.fields.filter(function (item) { return item.locked || item.id !== event.target.closest('[data-cc-delete]').getAttribute('data-cc-delete'); });
    invalidate();
    render();
    return;
  }
  var rename = event.target.closest('[data-cc-rename]');
  if (rename) {
    state.renaming = rename.getAttribute('data-cc-rename');
    render();
    return;
  }
  if (event.target.closest('[data-cc-add]')) {
    state.adding = true;
    state.draftError = '';
    render();
    return;
  }
  if (event.target.closest('[data-cc-add-cancel]')) {
    state.adding = false;
    render();
    return;
  }
  if (event.target.closest('[data-cc-mirror]')) {
    mirrorPrevious(false);
    invalidate();
    render();
    return;
  }
  if (event.target.closest('[data-cc-reset-mirror]')) {
    mirrorPrevious(true);
    invalidate();
    render();
    return;
  }
  if (event.target.closest('[data-cc-run]')) {
    runComparison();
    return;
  }
  if (event.target.closest('[data-cc-download]')) {
    if (!state.result) return;
    downloadComparison(state.result, { fields: state.fields, currentSheet: state.current.sheetName, previousSheet: state.previous.sheetName });
    return;
  }
  if (event.target.closest('[data-cc-clear-results]')) {
    state.result = null;
    render();
    return;
  }
  if (event.target.closest('[data-cc-reset-maps]')) {
    if (!window.confirm('Clear every column mapping? Uploaded files and comparison elements stay.')) return;
    state.fields.forEach(function (field) {
      field.currentMapping = emptyClientMapping();
      field.previousMapping = emptyClientMapping();
      field.aeMapping = emptyAeMapping();
    });
    if (parsedOk(state.aeProperty) && parsedOk(state.aeUnit)) applyAeDefaults(state.fields, state.aeProperty, state.aeUnit);
    invalidate();
    render();
    return;
  }
  var resultFilter = event.target.closest('[data-cc-result-filter]');
  if (resultFilter) {
    state.statusFilter = resultFilter.getAttribute('data-cc-result-filter');
    render();
    return;
  }
  var bar = event.target.closest('[data-cc-bar]');
  if (bar) {
    var id = bar.getAttribute('data-cc-bar');
    state.fieldFilter = state.fieldFilter === id ? '' : id;
    render();
    return;
  }
  var expand = event.target.closest('[data-cc-expand]');
  if (expand) {
    var token = expand.getAttribute('data-cc-expand');
    state.expanded = state.expanded === token ? '' : token;
    render();
  }
}

function onChange(event) {
  var file = event.target.closest('[data-cc-file]');
  if (file && file.files && file.files[0]) {
    loadClient(file.files[0], file.getAttribute('data-cc-file'));
    file.value = '';
    return;
  }
  var ae = event.target.closest('[data-cc-ae]');
  if (ae && ae.files && ae.files[0]) {
    loadAe(ae.files[0], ae.getAttribute('data-cc-ae'));
    ae.value = '';
    return;
  }
  var sheet = event.target.closest('[data-cc-sheet]');
  if (sheet) {
    applySheet(sheet.getAttribute('data-cc-sheet'), sheet.value);
    return;
  }
  var range = event.target.closest('[data-cc-range]');
  if (range) {
    var source = state[range.getAttribute('data-cc-range')];
    source[range.getAttribute('data-cc-key')] = range.value;
    refreshSide(range.getAttribute('data-cc-range'));
    invalidate();
    render();
    return;
  }
  var carry = event.target.closest('[data-cc-carry]');
  if (carry) {
    state[carry.getAttribute('data-cc-carry')].carryProperty = carry.checked;
    invalidate();
    render();
    return;
  }
  if (event.target.matches('[data-cc-status]')) { state.statusFilter = event.target.value; render(); return; }
  if (event.target.matches('[data-cc-property]')) { state.propertyFilter = event.target.value; render(); return; }
  if (event.target.matches('[data-cc-fieldfilter]')) { state.fieldFilter = event.target.value; render(); }
}

function onInput(event) {
  if (event.target.matches('[data-cc-query]')) {
    state.query = event.target.value;
    var position = event.target.selectionStart;
    render();
    var next = root().querySelector('[data-cc-query]');
    if (next) {
      next.focus({ preventScroll: true });
      if (position != null) next.setSelectionRange(position, position);
    }
  }
}

function onSubmit(event) {
  var form = event.target.closest('[data-cc-add-form]');
  if (!form) return;
  event.preventDefault();
  var created = createCustomField(state.fields, state.draftName, state.draftType);
  if (created.error) {
    state.draftError = created.error;
    render();
    return;
  }
  state.fields.push(created.field);
  if (parsedOk(state.aeProperty) && parsedOk(state.aeUnit)) applyAeDefaults(state.fields, state.aeProperty, state.aeUnit);
  if (state.previous.sheetName) mirrorPrevious(false);
  state.adding = false;
  state.draftName = '';
  state.draftType = 'text';
  invalidate();
  render();
}

function onPickerClick(event) {
  if (event.target.closest('[data-cc-picker-close]')) {
    closePicker();
    return;
  }
  if (event.target.closest('[data-cc-more-rows]')) {
    state.picker.rows += 16;
    renderPicker();
    return;
  }
  var chosen = event.target.closest('[data-cc-choose]');
  if (chosen && state.picker) {
    var field = fieldById(state.fields, state.picker.fieldId);
    var source = state[state.picker.side];
    var column = catalogueFor(source).filter(function (item) { return String(item.columnIndex) === chosen.getAttribute('data-cc-choose'); })[0];
    var chosenMapping = mappingFromColumn(column, 'manual', source.sheetName, Number(source.headerRow) - 1);
    chosenMapping.workbookId = source.workbookId;
    field[mapKey(state.picker.side)] = chosenMapping;
    if (state.picker.side === 'current') mirrorPrevious(false);
    closePicker();
    invalidate();
    render();
    return;
  }
  if (event.target.closest('[data-cc-ae-close]')) {
    closeAePicker();
    return;
  }
  var filePick = event.target.closest('[data-cc-ae-file]');
  if (filePick && state.aePicker) {
    state.aePicker.file = filePick.getAttribute('data-cc-ae-file');
    renderAePicker();
    return;
  }
  var aeChoice = event.target.closest('[data-cc-ae-choose]');
  if (aeChoice && state.aePicker) {
    var parsed = state.aePicker.file === 'property' ? state.aeProperty : state.aeUnit;
    var column = (parsed.columns || []).filter(function (item) { return item.key === aeChoice.getAttribute('data-cc-ae-choose'); })[0];
    var field = fieldById(state.fields, state.aePicker.fieldId);
    field.aeMapping = {
      file: state.aePicker.file,
      section: column.section,
      field: column.field,
      occurrence: column.occurrence || 1,
      columnKey: column.key,
      label: (column.section || 'General') + ' \u203a ' + column.field,
      origin: 'manual',
      scope: state.aePicker.file,
    };
    closeAePicker();
    invalidate();
    render();
  }
}

function onPickerInput(event) {
  if (event.target.matches('[data-cc-picker-search]') && state.picker) {
    state.picker.search = event.target.value;
    var pickerPosition = event.target.selectionStart;
    renderPicker();
    var pickerSearch = document.querySelector('[data-cc-picker-search]');
    if (pickerSearch) {
      pickerSearch.focus({ preventScroll: true });
      if (pickerPosition != null) pickerSearch.setSelectionRange(pickerPosition, pickerPosition);
    }
    return;
  }
  if (event.target.matches('[data-cc-ae-search]') && state.aePicker) {
    state.aePicker.search = event.target.value;
    var aePosition = event.target.selectionStart;
    renderAePicker();
    var aeSearch = document.querySelector('[data-cc-ae-search]');
    if (aeSearch) {
      aeSearch.focus({ preventScroll: true });
      if (aePosition != null) aeSearch.setSelectionRange(aePosition, aePosition);
    }
  }
}

function moveField(fromId, toIndex) {
  var from = state.fields.findIndex(function (item) { return item.id === fromId; });
  if (from < 2 || toIndex < 2 || toIndex >= state.fields.length || from === toIndex) return;
  var moved = state.fields.splice(from, 1)[0];
  state.fields.splice(toIndex, 0, moved);
  render();
  var handle = root().querySelector('[data-cc-drag="' + fromId + '"]');
  if (handle) handle.focus({ preventScroll: true });
}

function onKeyDown(event) {
  if (event.key === 'Escape' && (state.picker || state.aePicker)) {
    event.preventDefault();
    if (state.picker) closePicker();
    else closeAePicker();
    return;
  }
  var handle = event.target.closest && event.target.closest('[data-cc-drag]');
  if (handle && event.altKey && (event.key === 'ArrowUp' || event.key === 'ArrowDown')) {
    event.preventDefault();
    var from = state.fields.findIndex(function (item) { return item.id === handle.getAttribute('data-cc-drag'); });
    moveField(handle.getAttribute('data-cc-drag'), from + (event.key === 'ArrowUp' ? -1 : 1));
    return;
  }
  var rename = event.target.closest('[data-cc-rename-input]');
  if (rename && event.key === 'Enter') {
    var field = fieldById(state.fields, rename.getAttribute('data-cc-rename-input'));
    var error = validateCustomElement(state.fields, rename.value, field.type, field.id);
    if (error) return;
    field.label = rename.value.replace(/\s+/g, ' ').trim();
    state.renaming = '';
    render();
  }
}

function onDraftInput(event) {
  if (event.target.matches('[data-cc-new-name]')) state.draftName = event.target.value;
  if (event.target.matches('[data-cc-new-type]')) state.draftType = event.target.value;
}

export function setupClientCompare() {
  state = freshState();
  var node = root();
  var picker = document.getElementById('cc-picker');
  if (!node || !picker) return;
  node.addEventListener('dragstart', function (event) {
    var handle = event.target.closest && event.target.closest('[data-cc-drag]');
    if (!handle || !event.dataTransfer) return;
    event.dataTransfer.setData('text/plain', handle.getAttribute('data-cc-drag'));
    event.dataTransfer.effectAllowed = 'move';
  });
  node.addEventListener('dragover', function (event) {
    var zone = event.target.closest && event.target.closest('[data-cc-zone]');
    var fieldRow = event.target.closest && event.target.closest('[data-cc-drop-field]');
    if (zone || fieldRow) event.preventDefault();
    if (zone) zone.classList.add('drag-over');
  });
  node.addEventListener('dragleave', function (event) {
    var zone = event.target.closest && event.target.closest('[data-cc-zone]');
    if (zone && !zone.contains(event.relatedTarget)) zone.classList.remove('drag-over');
  });
  node.addEventListener('drop', function (event) {
    var fieldRow = event.target.closest && event.target.closest('[data-cc-drop-field]');
    if (fieldRow && event.dataTransfer) {
      event.preventDefault();
      var fromId = event.dataTransfer.getData('text/plain');
      var to = state.fields.findIndex(function (item) { return item.id === fieldRow.getAttribute('data-cc-drop-field'); });
      if (fromId) moveField(fromId, to);
      return;
    }
    var zone = event.target.closest && event.target.closest('[data-cc-zone]');
    if (!zone) return;
    event.preventDefault();
    zone.classList.remove('drag-over');
    var input = zone.querySelector('input[type="file"]');
    var dropped = event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files[0];
    if (!input || !dropped) return;
    if (input.hasAttribute('data-cc-file')) loadClient(dropped, input.getAttribute('data-cc-file'));
    if (input.hasAttribute('data-cc-ae')) loadAe(dropped, input.getAttribute('data-cc-ae'));
  });
  node.addEventListener('keydown', function (event) {
    if (event.key !== 'Enter' && event.key !== ' ') return;
    if (!event.target.matches || !event.target.matches('[data-cc-zone]')) return;
    event.preventDefault();
    var input = event.target.querySelector('input[type="file"]');
    if (input) input.click();
  });
  node.addEventListener('toggle', function (event) {
    if (event.target.matches && event.target.matches('[data-cc-chart]')) state.chartOpen = event.target.open;
  }, true);
  node.addEventListener('click', onClick);
  node.addEventListener('change', onChange);
  node.addEventListener('input', onInput);
  node.addEventListener('submit', onSubmit);
  node.addEventListener('input', onDraftInput);
  picker.addEventListener('click', onPickerClick);
  picker.addEventListener('input', onPickerInput);
  document.addEventListener('keydown', onKeyDown);
  render();
}
