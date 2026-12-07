var CURRENCY_PLACES = 2;
var NUMBER_TOLERANCE = 1e-6;

export function isBlankValue(value) {
  if (value === null || value === undefined) return true;
  if (typeof value === 'string' && value.replace(/\u00a0/g, ' ').trim() === '') return true;
  return false;
}

export function normaliseIdentifier(value) {
  if (isBlankValue(value)) return '';
  return String(value).replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim().toLowerCase();
}

export function compositeKey(propertyId, unitId) {
  var propertyKey = normaliseIdentifier(propertyId);
  var unitKey = normaliseIdentifier(unitId);
  if (!propertyKey || !unitKey) return '';
  return JSON.stringify([propertyKey, unitKey]);
}

export function normaliseText(value) {
  return String(value == null ? '' : value).replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim().toLowerCase();
}

export function identifierFromCell(cell) {
  if (!cell || isBlankValue(cell.value) && isBlankValue(cell.text)) return '';
  var formatted = cell.text == null ? '' : String(cell.text).replace(/\u00a0/g, ' ').trim();
  if (cell.type === 's') return formatted || String(cell.value);
  if (formatted && /^0\d+$/.test(formatted) && typeof cell.value === 'number') return formatted;
  if (isBlankValue(cell.value)) return formatted;
  if (typeof cell.value === 'string') return cell.value.replace(/\u00a0/g, ' ').trim();
  return formatted || String(cell.value);
}

function utcDate(year, monthIndex, day) {
  var date = new Date(Date.UTC(year, monthIndex, day));
  if (date.getUTCFullYear() !== year || date.getUTCMonth() !== monthIndex || date.getUTCDate() !== day) return null;
  return date;
}

function excelSerialToDate(serial) {
  var utc = new Date(Math.round((Number(serial) - 25569) * 86400 * 1000));
  return utcDate(utc.getUTCFullYear(), utc.getUTCMonth(), utc.getUTCDate());
}

function parseDateText(text) {
  var source = String(text || '').trim();
  if (!source) return null;
  var iso = source.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return utcDate(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
  var uk = source.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  if (uk) return utcDate(Number(uk[3]), Number(uk[2]) - 1, Number(uk[1]));
  return null;
}

export function parseDateValue(value, display) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return utcDate(value.getFullYear(), value.getMonth(), value.getDate());
  }
  if (typeof value === 'number' && Number.isFinite(value) && value > 20000 && value < 80000) {
    return excelSerialToDate(value);
  }
  return parseDateText(display != null && String(display).trim() ? display : value);
}

export function excelDateSerial(date) {
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return null;
  return Math.round(Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate()) / 86400000) + 25569;
}

export function formatDateValue(date) {
  if (!(date instanceof Date)) return '';
  return String(date.getUTCDate()).padStart(2, '0') + '/' + String(date.getUTCMonth() + 1).padStart(2, '0') + '/' + date.getUTCFullYear();
}

function parseLooseNumber(value, display) {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  var text = String(display != null ? display : value == null ? '' : value).replace(/\u00a0/g, ' ').trim();
  if (!text || text === '—' || text === '-') return null;
  var negative = /^\(.*\)$/.test(text);
  var cleaned = text.replace(/[£$€,%\s]/g, '').replace(/^\((.*)\)$/, '$1').replace(/,/g, '');
  if (!cleaned) return null;
  var number = Number(cleaned);
  if (!Number.isFinite(number)) return null;
  return negative ? -Math.abs(number) : number;
}

function parsePercent(value, display) {
  var text = String(display != null ? display : value == null ? '' : value);
  var number = parseLooseNumber(value, display);
  if (number == null) return null;
  if (typeof value === 'number' && text.indexOf('%') === -1) return number;
  if (text.indexOf('%') !== -1) return number / 100;
  return number;
}

function parseBoolean(value, display) {
  if (typeof value === 'boolean') return value;
  var text = normaliseText(display != null ? display : value);
  if (!text) return null;
  if (text === 'true' || text === 'yes' || text === 'y') return true;
  if (text === 'false' || text === 'no' || text === 'n') return false;
  if (typeof value === 'number') {
    if (value === 1) return true;
    if (value === 0) return false;
  }
  return null;
}

export function formatNumber(value, places) {
  if (typeof value !== 'number' || !Number.isFinite(value)) return '';
  var digits = places == null ? (Math.abs(value - Math.round(value)) < 1e-9 ? 0 : 2) : places;
  return value.toLocaleString('en-GB', { minimumFractionDigits: digits, maximumFractionDigits: digits });
}

export function formatCurrency(value) {
  if (typeof value !== 'number' || !Number.isFinite(value)) return '';
  return '£' + formatNumber(value, 2);
}

export function blankInterpreted() {
  return { state: 'blank', raw: null, display: '—', comparable: null };
}

export function unmappedInterpreted() {
  return { state: 'unmapped', raw: null, display: '', comparable: null };
}

export function interpretValue(raw, type, display) {
  var shown = display == null ? '' : String(display);
  if (isBlankValue(raw) && isBlankValue(shown)) return blankInterpreted();
  if (type === 'identifier' || type === 'text') {
    var text = type === 'identifier'
      ? identifierFromCell({ value: raw, text: shown, type: typeof raw === 'string' ? 's' : '' })
      : (isBlankValue(shown) ? String(raw) : shown).replace(/\u00a0/g, ' ').trim();
    if (!text) return blankInterpreted();
    return {
      state: 'value',
      raw: raw,
      display: text,
      comparable: type === 'identifier' ? normaliseIdentifier(text) : normaliseText(text),
    };
  }
  if (type === 'date') {
    var date = parseDateValue(raw, shown);
    if (!date) return { state: 'invalid', raw: raw, display: shown || String(raw), comparable: null };
    return { state: 'value', raw: raw, display: formatDateValue(date), comparable: date.getTime() };
  }
  if (type === 'currency' || type === 'number') {
    var number = parseLooseNumber(raw, shown);
    if (number == null) return { state: 'invalid', raw: raw, display: shown || String(raw), comparable: null };
    var places = type === 'currency' ? CURRENCY_PLACES : null;
    return {
      state: 'value',
      raw: raw,
      display: type === 'currency' ? formatCurrency(number) : formatNumber(number, places),
      comparable: type === 'currency' ? Math.round(number * 100) / 100 : number,
    };
  }
  if (type === 'percentage') {
    var percent = parsePercent(raw, shown);
    if (percent == null) return { state: 'invalid', raw: raw, display: shown || String(raw), comparable: null };
    var percentText = shown.indexOf('%') !== -1 ? shown.trim() : formatNumber(percent * 100, 2) + '%';
    return { state: 'value', raw: raw, display: percentText, comparable: percent };
  }
  if (type === 'boolean') {
    var bool = parseBoolean(raw, shown);
    if (bool == null) return { state: 'invalid', raw: raw, display: shown || String(raw), comparable: null };
    return { state: 'value', raw: raw, display: bool ? 'Yes' : 'No', comparable: bool };
  }
  return interpretValue(raw, 'text', shown);
}

export function differenceBetween(left, right, type) {
  if (!left || !right || left.state === 'unmapped' || right.state === 'unmapped') return { kind: 'unmapped' };
  if (left.state === 'blank' && right.state === 'blank') return null;
  if (left.state === 'invalid' || right.state === 'invalid') {
    if (left.state === 'invalid' && right.state === 'invalid' && normaliseText(left.display) && normaliseText(left.display) === normaliseText(right.display)) return null;
    return { kind: 'invalid' };
  }
  if (left.state === 'blank' || right.state === 'blank') return { kind: 'value' };
  if (type === 'currency') {
    var leftCents = Math.round(Number(left.comparable) * 100);
    var rightCents = Math.round(Number(right.comparable) * 100);
    if (leftCents === rightCents) return null;
    return { kind: 'value', direction: leftCents > rightCents ? 'up' : 'down', delta: (leftCents - rightCents) / 100 };
  }
  if (type === 'number' || type === 'percentage') {
    var scale = Math.max(1, Math.abs(left.comparable), Math.abs(right.comparable));
    if (Math.abs(left.comparable - right.comparable) <= NUMBER_TOLERANCE * scale) return null;
    return { kind: 'value', direction: left.comparable > right.comparable ? 'up' : 'down', delta: left.comparable - right.comparable };
  }
  if (left.comparable === right.comparable) return null;
  return { kind: 'value' };
}

export var CURRENCY_DECIMAL_PLACES = CURRENCY_PLACES;
