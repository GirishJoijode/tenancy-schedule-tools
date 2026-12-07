import * as XLSXNamespace from 'xlsx-js-style';
import { columnIndexToLetter, readWorkbook } from '../excel/parser.js';
import { normaliseHeader } from '../schema/text.js';

var XLSX = XLSXNamespace.utils ? XLSXNamespace : XLSXNamespace.default;

export function readClientWorkbook(arrayBuffer, fileName) {
  var workbook = readWorkbook(arrayBuffer);
  if (!workbook.SheetNames || !workbook.SheetNames.length) {
    throw new Error('The workbook does not contain any worksheets.');
  }
  return {
    fileName: fileName || 'Workbook',
    sheetNames: workbook.SheetNames.slice(),
    workbook: workbook,
    matrices: {},
  };
}

export function suggestSheetName(sheetNames) {
  var names = sheetNames || [];
  if (names.length === 1) return names[0];
  var pattern = /tenan|schedule|lease|unit/i;
  var hits = names.filter(function (name) { return pattern.test(name); });
  return hits.length === 1 ? hits[0] : '';
}

function cellRecord(cell) {
  if (!cell) return null;
  var text = cell.w != null ? String(cell.w) : (cell.v == null ? '' : String(cell.v));
  return { value: cell.v, text: text, type: cell.t || '' };
}

function copyCell(cell) {
  if (!cell) return null;
  return { value: cell.value, text: cell.text, type: cell.type };
}

function sheetBounds(sheet) {
  var range = XLSX.utils.decode_range(sheet['!ref']);
  var merges = sheet['!merges'] || [];
  merges.forEach(function (merge) {
    if (!merge || !merge.e) return;
    if (merge.e.r > range.e.r) range.e.r = merge.e.r;
    if (merge.e.c > range.e.c) range.e.c = merge.e.c;
  });
  return range;
}

export function normaliseMergedCells(sheet, rows, rowCount, colCount) {
  var horizontalMerges = [];
  var merges = sheet && sheet['!merges'] ? sheet['!merges'] : [];
  merges.forEach(function (merge) {
    if (!merge || !merge.s || !merge.e) return;
    var startRow = merge.s.r;
    var startCol = merge.s.c;
    var endRow = Math.min(merge.e.r, rowCount - 1);
    var endCol = Math.min(merge.e.c, colCount - 1);
    if (startRow < 0 || startCol < 0 || startRow >= rowCount || startCol >= colCount) return;
    var anchor = rows[startRow][startCol];
    if (endRow > startRow && anchor) {
      for (var r = startRow + 1; r <= endRow; r += 1) {
        rows[r][startCol] = copyCell(anchor);
      }
    }
    if (endCol > startCol && anchor && String(anchor.text || '').trim()) {
      horizontalMerges.push({
        row: startRow,
        startCol: startCol,
        endCol: endCol,
        text: String(anchor.text).replace(/\s+/g, ' ').trim(),
      });
    }
  });
  return horizontalMerges;
}

export function buildSheetMatrix(workbook, sheetName) {
  var sheet = workbook && workbook.Sheets ? workbook.Sheets[sheetName] : null;
  if (!sheet || !sheet['!ref']) return { sheetName: sheetName, rows: [], rowCount: 0, colCount: 0, horizontalMerges: [] };
  var range = sheetBounds(sheet);
  var rowCount = range.e.r + 1;
  var colCount = Math.min(range.e.c + 1, 300);
  var rows = [];
  for (var r = 0; r < rowCount; r += 1) {
    var row = [];
    for (var c = 0; c < colCount; c += 1) {
      row.push(cellRecord(sheet[XLSX.utils.encode_cell({ r: r, c: c })]));
    }
    rows.push(row);
  }
  var horizontalMerges = normaliseMergedCells(sheet, rows, rowCount, colCount);
  return {
    sheetName: sheetName,
    rows: rows,
    rowCount: rowCount,
    colCount: colCount,
    truncated: range.e.c + 1 > colCount,
    horizontalMerges: horizontalMerges,
  };
}

export function getSheetMatrix(model, sheetName) {
  if (!model || !sheetName) return null;
  if (!model.matrices[sheetName]) model.matrices[sheetName] = buildSheetMatrix(model.workbook, sheetName);
  return model.matrices[sheetName];
}

function filledCount(row) {
  if (!row) return 0;
  var count = 0;
  for (var i = 0; i < row.length; i += 1) {
    var cell = row[i];
    if (cell && String(cell.text || '').trim()) count += 1;
  }
  return count;
}

function textCount(row) {
  if (!row) return 0;
  var count = 0;
  for (var i = 0; i < row.length; i += 1) {
    var cell = row[i];
    if (!cell || !String(cell.text || '').trim()) continue;
    if (cell.type === 's' || (typeof cell.value === 'string' && Number.isNaN(Number(cell.value)))) count += 1;
  }
  return count;
}

export function suggestHeader(matrix) {
  var rows = matrix && matrix.rows ? matrix.rows : [];
  var limit = Math.min(rows.length, 40);
  var best = { headerRow: 0, score: -1 };
  for (var r = 0; r < limit; r += 1) {
    var texts = textCount(rows[r]);
    var following = filledCount(rows[r + 1]);
    if (texts >= 3 && following >= 1 && texts * 10 + following > best.score) {
      best = { headerRow: r, score: texts * 10 + following };
    }
  }
  return {
    headerRow: best.score < 0 ? 0 : best.headerRow,
    firstDataRow: (best.score < 0 ? 0 : best.headerRow) + 1,
    suggested: best.score >= 0,
  };
}

function sectionHeadingFor(matrix, headerRow, columnIndex) {
  var merges = matrix && matrix.horizontalMerges ? matrix.horizontalMerges : [];
  var heading = '';
  merges.forEach(function (merge) {
    if (merge.row >= headerRow) return;
    if (columnIndex < merge.startCol || columnIndex > merge.endCol) return;
    if (!heading) heading = merge.text;
  });
  return heading;
}

export function columnCatalogue(matrix, headerRow, secondaryRow) {
  var width = matrix ? matrix.colCount : 0;
  var primary = matrix && matrix.rows[headerRow] ? matrix.rows[headerRow] : [];
  var secondary = secondaryRow != null && matrix && matrix.rows[secondaryRow] ? matrix.rows[secondaryRow] : [];
  var columns = [];
  for (var c = 0; c < width; c += 1) {
    var raw = primary[c] && primary[c].text ? String(primary[c].text).replace(/\s+/g, ' ').trim() : '';
    var extra = secondary[c] && secondary[c].text ? String(secondary[c].text).replace(/\s+/g, ' ').trim() : '';
    var display = raw && extra ? raw + ' / ' + extra : (raw || extra);
    var sectionHeading = sectionHeadingFor(matrix, headerRow, c);
    columns.push({
      columnIndex: c,
      columnLetter: columnIndexToLetter(c),
      rawHeader: raw,
      secondaryHeader: extra,
      sectionHeading: sectionHeading,
      displayHeader: display,
      normalizedHeader: normaliseHeader(display),
      normalizedPrimary: normaliseHeader(raw),
    });
  }
  return columns;
}

export function retargetMapping(mapping, columns, sheetName, headerRow) {
  if (!mapping || (!mapping.normalizedHeader && mapping.columnIndex == null)) return emptyTarget();
  var wanted = mapping.normalizedHeader;
  var matches = columns.filter(function (column) {
    return wanted && column.normalizedHeader === wanted;
  });
  if (matches.length === 1) {
    return {
      columnIndex: matches[0].columnIndex,
      columnLetter: matches[0].columnLetter,
      sheetName: sheetName,
      headerRow: headerRow,
      rawHeader: matches[0].rawHeader,
      secondaryHeader: matches[0].secondaryHeader,
      normalizedHeader: matches[0].normalizedHeader,
      origin: mapping.origin || 'manual',
      confirm: false,
    };
  }
  return {
    columnIndex: null,
    columnLetter: '',
    sheetName: sheetName,
    headerRow: headerRow,
    rawHeader: mapping.rawHeader || '',
    secondaryHeader: '',
    normalizedHeader: wanted || '',
    origin: '',
    confirm: !!wanted,
  };
}

function emptyTarget() {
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
