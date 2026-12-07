import { escapeHtml } from '../ui/common.js';
import { formatCount } from '../ui/common.js';

export function summaryCardsHtml(cards) {
  return (cards || []).map(function (card) {
    return '<div class="compare-stat ' + (card.tone || '') + '"><span class="label">' + escapeHtml(card.label) + '</span><span class="value">' + formatCount(card.value) + '</span></div>';
  }).join('');
}

function pairVisible(pair, filter) {
  if (filter.property && String(pair.propertyName || '') !== String(filter.property)) return false;
  if (filter.field && (pair.changedFields || []).indexOf(filter.field) === -1) return false;
  if (filter.status && filter.status !== 'all' && pair.status !== filter.status) return false;
  if (filter.search) {
    var query = String(filter.search).replace(/\s+/g, ' ').trim().toLowerCase();
    if (query && String(pair.searchText || '').toLowerCase().indexOf(query) === -1) return false;
  }
  return true;
}

export function comparisonTableHtml(model) {
  var columns = model.columns || [];
  var labels = model.identityLabels || { property: 'Property', unit: 'Unit' };
  var versions = model.versionLabels || { current: 'CURRENT', previous: 'PREVIOUS' };
  var statuses = model.statusLabels || {
    changed: 'CHANGED', unchanged: 'UNCHANGED', new: 'NEW', removed: 'REMOVED', ambiguous: 'AMBIGUOUS', missing: 'MISSING',
  };
  var absent = model.absentLabels || { current: 'Not present in current TS', previous: 'Not present in previous TS' };
  var filter = model.filter || {};
  var head = '<tr>' +
    '<th class="sticky-col sticky-0">Status</th>' +
    '<th class="sticky-col sticky-1">' + escapeHtml(labels.property) + '</th>' +
    '<th class="sticky-col sticky-2">' + escapeHtml(labels.unit) + '</th>' +
    '<th class="sticky-col sticky-3">Version</th>' +
    '<th>Changes</th>' +
    columns.map(function (column) { return '<th>' + escapeHtml(column.label) + '</th>'; }).join('') +
    '</tr>';

  var body = '';
  var lastProperty = null;
  var shown = 0;
  (model.pairs || []).forEach(function (pair) {
    if (!pairVisible(pair, filter)) return;
    shown += 1;
    var propertyKey = pair.propertyKey || '';
    if (propertyKey !== lastProperty) {
      lastProperty = propertyKey;
      var name = pair.propertyName == null || pair.propertyName === '' ? '(Blank Property)' : String(pair.propertyName);
      body += '<tr class="compare-property-band"><td colspan="' + (5 + columns.length) + '">' + escapeHtml(name) + '</td></tr>';
    }
    var sides = pair.singleSide ? [pair.singleSide] : ['current', 'previous'];
    sides.forEach(function (version, index) {
      body += rowHtml(pair, version, index === sides.length - 1, columns, versions, statuses, absent);
    });
  });
  if (!shown) {
    body = '<tr><td colspan="' + (5 + columns.length) + '" class="compare-empty">No units match the current filter/search.</td></tr>';
  }
  return { head: head, body: body };
}

function rowHtml(pair, version, isLast, columns, versions, statuses, absent) {
  var record = pair[version];
  var single = !!pair.singleSide;
  var trClass = 'version-' + version +
    (pair.status === 'new' || pair.status === 'removed' || pair.status === 'ambiguous' || pair.status === 'missing' ? ' status-' + pair.status : '') +
    (isLast ? ' pair-sep' : '');
  var badge = (!single && version !== 'current') ? '' : '<span class="badge badge-' + escapeHtml(pair.status) + '">' + escapeHtml(statuses[pair.status] || pair.status) + '</span>';
  var versionBadge = '<span class="badge badge-' + (version === 'current' ? 'current' : 'previous') + '">' + escapeHtml(versions[version] || version) + '</span>';
  var changes = (!single && version !== 'current') ? '' : (pair.changesText || '');
  var cells = '<td class="sticky-col sticky-0">' + badge + '</td>' +
    '<td class="sticky-col sticky-1">' + escapeHtml(pair.propertyName == null ? '' : String(pair.propertyName)) + '</td>' +
    '<td class="sticky-col sticky-2">' + escapeHtml(pair.unitName == null ? '' : String(pair.unitName)) + '</td>' +
    '<td class="sticky-col sticky-3">' + versionBadge + '</td>' +
    '<td title="' + escapeHtml(changes) + '">' + escapeHtml(changes) + '</td>';
  columns.forEach(function (column) {
    var changed = pair.status === 'changed' && (pair.changedFields || []).indexOf(column.id) !== -1;
    var direction = changed && version === 'current' && pair.directions ? pair.directions[column.id] : '';
    var display;
    if (!record) {
      display = '<span class="compare-empty">' + escapeHtml(version === 'current' ? absent.current : absent.previous) + '</span>';
    } else {
      var raw = record.values ? record.values[column.id] : '';
      display = escapeHtml(raw == null ? '' : String(raw));
    }
    cells += '<td class="' + (changed ? 'cell-changed' : '') + (direction === 'up' ? ' cell-up' : '') + (direction === 'down' ? ' cell-down' : '') + '">' + display + '</td>';
  });
  return '<tr class="' + trClass + '">' + cells + '</tr>';
}
