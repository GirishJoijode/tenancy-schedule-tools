import { emptyClientMapping, mappingFromColumn } from './fields.js';
import { normaliseHeader } from '../schema/text.js';

function headerMatches(column, mapping) {
  if (!mapping || !column) return false;
  if (mapping.normalizedHeader && column.normalizedHeader === mapping.normalizedHeader) return 'full';
  var primary = normaliseHeader(mapping.rawHeader);
  if (primary && column.normalizedPrimary === primary) return 'primary';
  return '';
}

export function mirrorColumn(mapping, columns) {
  if (!mapping || mapping.columnIndex == null || !mapping.normalizedHeader && !mapping.rawHeader) {
    return { status: 'unmapped' };
  }
  var full = [];
  var primary = [];
  (columns || []).forEach(function (column) {
    var kind = headerMatches(column, mapping);
    if (kind === 'full') full.push(column);
    else if (kind === 'primary') primary.push(column);
  });
  if (full.length === 1) return { status: 'mapped', column: full[0] };
  if (full.length > 1) return { status: 'confirm' };
  if (primary.length === 1) return { status: 'mapped', column: primary[0] };
  if (primary.length > 1) return { status: 'confirm' };
  return { status: 'unmapped' };
}

export function applyMirror(fields, columns, sheetName, headerRow, options) {
  var force = !!(options && options.force);
  (fields || []).forEach(function (field) {
    var current = field.previousMapping;
    if (!force && current && current.origin === 'manual' && current.columnIndex != null) return;
    var result = mirrorColumn(field.currentMapping, columns);
    if (result.status === 'mapped') {
      field.previousMapping = mappingFromColumn(result.column, 'mirrored', sheetName, headerRow);
      return;
    }
    if (result.status === 'confirm') {
      field.previousMapping = Object.assign(emptyClientMapping(), {
        confirm: true,
        rawHeader: field.currentMapping.rawHeader,
        normalizedHeader: field.currentMapping.normalizedHeader,
        sheetName: sheetName,
        headerRow: headerRow,
      });
      return;
    }
    field.previousMapping = emptyClientMapping();
  });
}
