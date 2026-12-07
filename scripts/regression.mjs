import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createServer } from 'vite';

const require = createRequire(import.meta.url);
const XLSX = require('xlsx-js-style');
const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const failures = [];

function fail(message) {
  failures.push(message);
  console.error('FAIL:', message);
}

function assert(condition, message) {
  if (!condition) fail(message);
}

const vite = await createServer({
  root: root,
  server: { middlewareMode: true },
  appType: 'custom',
  logLevel: 'error',
});

const { getRequiredPropertyFields } = await vite.ssrLoadModule('/src/schema/propertySourceSchema.js');
const { getRequiredUnitFields } = await vite.ssrLoadModule('/src/schema/unitSourceSchema.js');
const { PROPERTY_SOURCE_FIELDS, UNIT_SOURCE_FIELDS } = await vite.ssrLoadModule('/src/schema/sourceFields.js');
const { readSourceValue } = await vite.ssrLoadModule('/src/schema/sourceLookup.js');
const { parseSourceFile } = await vite.ssrLoadModule('/src/excel/parser.js');
const { transformToSchedule } = await vite.ssrLoadModule('/src/standardiser/transform.js');
const { transformToPropertySummary } = await vite.ssrLoadModule('/src/propertySummary/propertySummary.js');
const { runTenancyCompare } = await vite.ssrLoadModule('/src/compare/engine.js');
const { buildWorkbookFromModel, workbookToArrayBuffer, buildCompareWorkbook } = await vite.ssrLoadModule('/src/excel/writer.js');
const { buildPropertySummaryWorkbook } = await vite.ssrLoadModule('/src/propertySummary/propertySummaryExport.js');

function asFile(bytes, name) {
  const view = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  const copy = view.buffer.slice(view.byteOffset, view.byteOffset + view.byteLength);
  return {
    name: name,
    arrayBuffer: function () {
      return Promise.resolve(copy);
    },
  };
}

function makeWorkbook(refs, dataRows) {
  const aoa = [refs.map(function (ref) { return ref.section; }), refs.map(function (ref) { return ref.field; })];
  dataRows.forEach(function (row) { aoa.push(row); });
  const sheet = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true });
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, 'Data');
  return XLSX.write(book, { bookType: 'xlsx', type: 'array', cellDates: true });
}

function valuesRow(refs, map) {
  return refs.map(function (ref) {
    const key = ref.section + '|' + ref.field;
    return Object.prototype.hasOwnProperty.call(map, key) ? map[key] : null;
  });
}

function fieldKey(ref) {
  return ref.section + '|' + ref.field;
}

async function parseBuffer(bytes, name, fileType) {
  return parseSourceFile(asFile(bytes, name), fileType);
}

function walk(dir, hit) {
  readdirSync(dir).forEach(function (name) {
    if (name === 'node_modules' || name === 'dist' || name === '_migration') return;
    const full = resolve(dir, name);
    if (statSync(full).isDirectory()) {
      walk(full, hit);
      return;
    }
    if (!/\.(js|mjs|css|html)$/.test(name)) return;
    hit(full, readFileSync(full, 'utf8'));
  });
}

try {
  const propertyRefs = getRequiredPropertyFields().concat([
    { section: 'Occupied Area', field: 'Aug-2027' },
  ]);
  const unitRefs = [UNIT_SOURCE_FIELDS.leaseId].concat(getRequiredUnitFields(), [
    { section: 'Occupied Area (SF)', field: 'Aug-2027' },
    { section: 'Capital Cost', field: 'Aug-2027' },
  ]);
  const valuationDate = new Date(2026, 8, 30);

  function propertyMap(name, sector, extra) {
    const map = Object.assign({
      'General|Property Name': name,
      'General|Sector': sector,
      'General|External ID': name ? name.replace(/\s+/g, '-').toUpperCase() : '',
      'General|Traditional Valuation Date': name ? valuationDate : null,
      'General|City': name === 'Asset 6' ? null : 'Leeds',
    }, extra || {});
    return valuesRow(propertyRefs, map);
  }

  const propertyBytes = makeWorkbook(propertyRefs, [
    propertyMap('Asset 1', 'Healthcare'),
    propertyMap('Asset 2', 'Healthcare'),
    propertyMap('Asset 3', 'Offices'),
    propertyMap('Asset 4', 'Healthcare'),
    propertyMap('', 'Total', { 'General|External ID': 'TOTAL' }),
    propertyMap('Asset 5', '   '),
    propertyMap('Asset 6', 'Retail Warehouse'),
  ]);

  function unitMap(name, suite, tenant, extra) {
    const map = Object.assign({
      'General|Property Name': name,
      'General|Suite': suite,
      'General|Tenant Name': tenant,
      'General|Lease Start': new Date(2024, 0, 1),
      'General|Lease Expiry': new Date(2029, 0, 1),
    }, extra || {});
    return valuesRow(unitRefs, map);
  }

  const unitBytes = makeWorkbook(unitRefs, [
    unitMap('Asset 1', '1', 'Tenant A'),
    unitMap('Asset 1', '2', 'Tenant B'),
    unitMap('Asset 1', '3', 'Tenant C'),
    unitMap('Asset 3', 'G', 'Tenant D'),
    unitMap('Orphan House', '9', 'Nobody'),
    unitMap('', 'Total', ''),
  ]);

  const propertyParsed = await parseBuffer(propertyBytes, 'Property.xlsx', 'property');
  const unitParsed = await parseBuffer(unitBytes, 'TS.xlsx', 'unit');
  const names = propertyParsed.rows.map(function (row) {
    const col = propertyParsed.columns.find(function (column) {
      return column.field === 'Property Name';
    });
    return row.values[col.key];
  });
  assert(names.join('|') === 'Asset 1|Asset 2|Asset 3|Asset 4|Asset 5|Asset 6', 'property total row was not excluded: ' + names.join('|'));
  assert(names.indexOf('Asset 6') !== -1, 'property with a blank city was removed');
  assert(unitParsed.dataRowCount === 5, 'unit total row was not excluded');

  const model = transformToSchedule(propertyParsed, unitParsed);
  assert(model.ok, 'default transform failed');
  const outline = model.scheduleRows.map(function (row) {
    if (row.kind === 'group') return 'group:' + row.group;
    if (row.kind === 'groupTotal') return 'groupTotal:' + row.values.property_reference;
    if (row.kind === 'separator') return 'separator';
    if (row.kind === 'grandTotal') return 'grandTotal:' + row.values.property_reference;
    return row.kind + ':' + (row.values.property_reference || row.values.unit || '');
  });
  const expectedOutline = [
    'group:Healthcare', 'property:ASSET-1', 'unit:1', 'unit:2', 'unit:3',
    'property:ASSET-2', 'property:ASSET-4', 'groupTotal:Healthcare TOTAL', 'separator',
    'group:Offices', 'property:ASSET-3', 'unit:G', 'groupTotal:Offices TOTAL', 'separator',
    'group:Retail Warehouse', 'property:ASSET-6', 'groupTotal:Retail Warehouse TOTAL', 'separator',
    'group:Unclassified', 'property:ASSET-5', 'groupTotal:Unclassified TOTAL', 'separator',
    'grandTotal:GRAND TOTAL',
  ];
  assert(JSON.stringify(outline) === JSON.stringify(expectedOutline), 'sector outline\n' + outline.join(' | '));
  const sectorTotals = model.scheduleRows.filter(function (row) { return row.kind === 'groupTotal'; });
  const sectors = model.scheduleRows.filter(function (row) { return row.kind === 'group'; });
  assert(sectorTotals.length === sectors.length, 'each sector needs one total');
  assert(model.scheduleRows.filter(function (row) { return row.kind === 'separator'; }).length === sectors.length, 'separator after each sector');
  assert(model.scheduleRows[model.scheduleRows.length - 2].kind === 'separator', 'separator before grand total');
  assert(model.scheduleRows.filter(function (row) { return row.kind === 'grandTotal'; }).length === 1, 'one grand total');
  const healthcareTotal = sectorTotals[0];
  assert(healthcareTotal.values.niy == null && healthcareTotal.values.mwault_year == null, 'yield and empty WAULT stay blank');
  assert(model.unmatchedRows.length === 1, 'orphan unit was not reported');
  assert(model.scheduleRows.every(function (row) { return row.kind === 'group' || row.values.address !== 'Orphan House'; }), 'orphan entered the schedule');

  const book = buildWorkbookFromModel(model);
  const sheet = book.Sheets['Tenancy Schedule'];
  assert(sheet.A1.v === 'Asset Unit Reference' && sheet.B1.v === 'Tenant Reference', 'hidden system headers');
  assert(sheet['!cols'][0].hidden === true && sheet['!cols'][1].hidden === true, 'system columns are hidden');
  assert(sheet.C1.v === 'Property Reference' && sheet.D1.v === 'Valuation' && sheet.E1.v === 'Town' && sheet.F1.v === 'Address', 'required visible order');
  assert(sheet.G1.v === 'Tenure (UXT)', 'tenure heading');
  assert(sheet.O1.v === 'WAULT (Years)', 'WAULT heading');
  assert(model.columns.some(function (column) { return column.id === 'fair_value' && column.label === 'Fair Value September 2026'; }), 'dynamic fair value heading');
  assert(!model.columns.some(function (column) { return column.id === 'fair_value_march_2026' || column.id === 'pct_change_26_april_24' || column.id === 'pct_change_x_ytd'; }), 'comparison columns hidden');
  assert(sheet.A2.v === '', 'blank separator missing');
  assert(sheet.C3.v === 'Healthcare' && sheet['!merges'] && sheet['!merges'].length === 4 && sheet['!merges'][0].s.c === 2, 'sector headers start at the first visible column');
  assert(sheet.D4.t === 'd' && sheet.D4.z === 'mmm-yy', 'valuation is not a real mmm-yy date');
  assert(sheet.C4.s.fill.fgColor.rgb === 'F2F0ED' && sheet.C4.s.font.bold === true, 'property row style');
  assert(!sheet.C5.s.font.bold, 'unit row style');
  assert(sheet.A1.s.fill.fgColor.rgb === '002060' && sheet.A1.s.font.color.rgb === 'FFFFFF', 'header style');
  assert(sheet.A1.s.font.name === 'Arial' && sheet.A1.s.font.sz === 8, 'header font');
  assert(sheet.C3.s.font.name === 'Arial' && sheet.C3.s.font.sz === 8 && sheet.C3.s.font.bold === true, 'sector font');
  assert(sheet.C4.s.font.name === 'Arial' && sheet.C4.s.font.sz === 8, 'property font');
  assert(sheet.C5.s.font.name === 'Arial' && sheet.C5.s.font.sz === 8, 'unit font');
  assert(sheet['!rows'][0].hpt === 40 && sheet['!rows'][1].hpt === 8, 'header or separator height');
  assert(sheet['!rows'][2].hpt === 24 && sheet['!rows'][3].hpt === 24 && sheet['!rows'][4].hpt === 24, 'sector property unit heights');
  assert(sheet.C1.s.border.bottom.style === 'medium' && sheet.C4.s.border.top.style === 'medium', 'header and property borders');
  assert(sheet.C5.s.border.top.style === 'thin' && sheet.C5.s.alignment.horizontal === 'left', 'unit border or alignment');
  assert(sheet.C4.s.alignment.horizontal === 'left' && sheet.F4.s.alignment.horizontal === 'left', 'property reference and address left');
  assert(sheet.J5.s.alignment.horizontal === 'left', 'tenant name left');
  assert(sheet.D4.s.alignment.horizontal === 'center' && sheet.H4.s.alignment.horizontal === 'center', 'valuation and area centred');
  assert(sheet.E4.s.alignment.horizontal === 'center' && sheet.G5.s.alignment.horizontal === 'center', 'town and tenure centred');
  assert(sheet.C10.v === 'Healthcare TOTAL' && sheet.C10.s.fill.fgColor.rgb === '002060' && sheet.C10.s.font.color.rgb === 'FFFFFF', 'sector total style');
  assert(sheet.C3.s.fill.fgColor.rgb === sheet.C10.s.fill.fgColor.rgb, 'sector total fill matches sector start');
  assert(sheet.C3.s.font.name === 'Arial' && sheet.C10.s.font.name === sheet.C3.s.font.name && sheet.C10.s.font.sz === 8 && sheet.C10.s.font.bold === true, 'sector total font matches sector start');
  assert(sheet.C10.s.alignment.horizontal === 'left' && sheet.H10.s.alignment.horizontal === 'center', 'sector total label left and values centred');
  assert(sheet.C10.s.border.left && sheet.C10.s.border.left.style === 'medium' && !sheet.C10.s.border.right, 'sector total outer left only');
  assert(!sheet.D10.s.border.left && !sheet.D10.s.border.right, 'sector total has no internal vertical borders');
  assert(sheet.C3.s.border.top.style === 'medium' && sheet.C10.s.border.top.style === 'medium' && sheet.C10.s.border.bottom.style === 'medium', 'sector band keeps the outer horizontal edge');
  assert(sheet['!autofilter'].ref.indexOf('C1:') === 0, 'autofilter starts at Property Reference');
  assert(!sheet['!merges'].some(function (merge) { return merge.s.r === 9; }), 'sector total must stay unmerged');
  assert(sheet['!rows'][9].hpt === 24 && sheet['!rows'][10].hpt === 8, 'total and separator heights');
  model.scheduleRows.forEach(function (row, index) {
    const height = sheet['!rows'][index + 2].hpt;
    if (row.kind === 'separator') {
      assert(height === 8, 'separator row height ' + height);
      return;
    }
    assert(height === 24, row.kind + ' row height ' + height);
  });
  assert(sheet['!freeze'].ySplit === 2 && sheet['!autofilter'], 'freeze or filter missing');
  assert(book.SheetNames.indexOf('Unmatched Records') !== -1, 'unmatched sheet missing');

  const writtenPath = resolve(tmpdir(), 'tenancy-regression.xlsx');
  const writtenBytes = Buffer.from(workbookToArrayBuffer(book, { freezeHeaderRows: 2 }));
  const { writeFileSync } = await import('node:fs');
  writeFileSync(writtenPath, writtenBytes);
  const reread = XLSX.read(writtenBytes, { type: 'buffer', cellDates: true, cellNF: true });
  const writtenSheet = reread.Sheets['Tenancy Schedule'];
  assert(writtenSheet.D4.v instanceof Date && writtenSheet.D4.z === 'mmm-yy', 'written valuation format');
  assert(String(writtenBytes).indexOf('ySplit="2"') !== -1, 'frozen header was not written into the workbook');
  assert(String(writtenBytes).indexOf('ht="40"') !== -1 && String(writtenBytes).indexOf('customHeight="1"') !== -1, 'custom row heights were not written');
  assert(String(writtenBytes).indexOf('showGridLines="0"') !== -1, 'worksheet gridlines were not hidden');

  const { waultToExpiry, waultToBreak, resolveBreakEnd } = await vite.ssrLoadModule('/src/logic/wault.js');
  const { asDate } = await vite.ssrLoadModule('/src/logic/yearfrac.js');
  const { updateDraftRule, resetDraft } = await vite.ssrLoadModule('/src/logic/draftState.js');
  const { DEFAULT_SCHEDULE_COLUMNS } = await vite.ssrLoadModule('/src/templates/defaultSchedule.js');
  function closeNumber(value, expected) {
    return typeof value === 'number' && Math.abs(value - expected) < 1e-9;
  }
  const valuation = new Date(2026, 8, 30);
  const simple = waultToExpiry([
    { valuation: valuation, expiry: new Date(2036, 8, 30), rent: 100 },
    { valuation: valuation, expiry: new Date(2031, 8, 30), rent: 100 },
  ]);
  assert(closeNumber(simple, 7.5), 'simple WAULT expiry ' + simple);
  const weighted = waultToExpiry([
    { valuation: valuation, expiry: new Date(2036, 8, 30), rent: 300 },
    { valuation: valuation, expiry: new Date(2031, 8, 30), rent: 100 },
  ]);
  assert(closeNumber(weighted, 8.75), 'weighted WAULT expiry ' + weighted);
  const breakWault = waultToBreak([
    { valuation: valuation, expiry: new Date(2036, 8, 30), breakDate: new Date(2031, 8, 30), rent: 100 },
    { valuation: valuation, expiry: new Date(2036, 8, 30), breakDate: null, rent: 100 },
  ]);
  const expiryAlongside = waultToExpiry([
    { valuation: valuation, expiry: new Date(2036, 8, 30), rent: 100 },
    { valuation: valuation, expiry: new Date(2036, 8, 30), rent: 100 },
  ]);
  assert(closeNumber(breakWault, 7.5), 'WAULT to break ' + breakWault);
  assert(closeNumber(expiryAlongside, 10), 'WAULT to expiry alongside break ' + expiryAlongside);
  const passedBreak = resolveBreakEnd(valuation, new Date(2025, 8, 30), new Date(2031, 8, 30));
  assert(asDate(passedBreak).getFullYear() === 2031, 'passed break falls back to expiry');
  assert(waultToExpiry([{ valuation: valuation, expiry: new Date(2036, 8, 30), rent: 0 }]) == null, 'zero rent excluded');
  assert(waultToBreak([{ valuation: valuation, expiry: null, breakDate: null, rent: 100 }]) == null, 'no qualifying end date');

  const logicBefore = JSON.stringify(DEFAULT_SCHEDULE_COLUMNS.map(function (column) { return column.logic; }));
  updateDraftRule('tenancy_schedule', 'area_sqft', 'sectorTotal', { method: 'blank' });
  const logicAfter = JSON.stringify(DEFAULT_SCHEDULE_COLUMNS.map(function (column) { return column.logic; }));
  assert(logicBefore === logicAfter, 'draft edit changed production logic');
  resetDraft('tenancy_schedule');
  const { buildDraftSpecification } = await vite.ssrLoadModule('/src/logic/exportDraft.js');
  const { getDraftTemplate } = await vite.ssrLoadModule('/src/logic/draftState.js');
  const spec = buildDraftSpecification('tenancy_schedule', getDraftTemplate('tenancy_schedule'));
  const specText = JSON.stringify(spec.document, null, 2);
  assert(specText.indexOf('\n  "schemaVersion"') === 0 || specText.indexOf('  "schemaVersion"') !== -1, 'draft json is pretty printed');
  assert(spec.document.logicIndex.waultToExpiry.length === 1, 'export includes WAULT expiry');
  assert(spec.document.logicIndex.waultToBreak.length === 1, 'export includes WAULT break');
  assert(spec.document.logicIndex.area[0].logic.unit.ref.section === 'Occupied Area (SF)', 'export describes unit occupied area');
  assert(spec.document.logicIndex.area[0].logic.property.scope === 'matchedUnits', 'export describes property area as unit sum');
  assert(spec.document.logicIndex.capitalValue[0].logic.property.calculation === 'divide', 'export describes CV divide');
  assert(spec.document.logicIndex.currentFairValue[0].columnId === 'fair_value', 'export describes current fair value');
  assert(spec.document.logicIndex.disabledComparison.length === 3, 'export lists disabled comparison fields');
  assert(spec.document.logicIndex.summaryAggregation.some(function (rule) { return rule.context === 'sectorTotal' && rule.rule.summary === 'sum'; }), 'export includes sector sum rules');
  assert(spec.document.draftDefinition.columns.some(function (column) { return column.logic && column.logic.sectorTotal && column.logic.grandTotal; }), 'column logic keeps total contexts');
  assert(specText.indexOf('Asset 1') === -1 && specText.indexOf('"sectorTotal"') !== -1, 'export has total logic and no workbook rows');

  const secondProperty = makeWorkbook(propertyRefs, [
    propertyMap('Asset 1', 'Healthcare', { 'Occupied Area|Aug-2027': 100, 'General|Contracted Rent': 1000, 'General|Net Rent': 1300903, 'General|Rental Value (ERV)': 4460000, 'General|Say Value': 5000 }),
    propertyMap('Asset 2', 'Healthcare', { 'Occupied Area|Aug-2027': 300, 'General|Contracted Rent': 3000, 'General|Say Value': 7000 }),
  ]);
  const totalUnits = makeWorkbook(unitRefs, [
    unitMap('Asset 1', 'A', 'Tenant A', { 'General|Lease Expiry': new Date(2036, 8, 30), 'General|Contracted Rent': 100, 'General|Effective Break': new Date(2031, 8, 30), 'Occupied Area (SF)|Aug-2027': 9999 }),
    unitMap('Asset 1', 'B', 'Tenant B', { 'General|Lease Expiry': new Date(2036, 8, 30), 'General|Contracted Rent': 100, 'Occupied Area (SF)|Aug-2027': 9999 }),
    unitMap('Asset 2', 'C', 'Tenant C', { 'General|Lease Expiry': new Date(2031, 8, 30), 'General|Contracted Rent': 100, 'Occupied Area (SF)|Aug-2027': 9999 }),
  ]);
  const totalModel = transformToSchedule(
    await parseBuffer(secondProperty, 'totals-property.xlsx', 'property'),
    await parseBuffer(totalUnits, 'totals-units.xlsx', 'unit')
  );
  assert(totalModel.ok, 'total model failed');
  const asset1 = totalModel.scheduleRows.find(function (row) { return row.kind === 'property' && row.values.property_reference === 'ASSET-1'; });
  const asset1Break = totalModel.scheduleRows.find(function (row) { return row.kind === 'unit' && row.values.unit === 'A'; });
  const grand = totalModel.scheduleRows.find(function (row) { return row.kind === 'grandTotal'; });
  assert(!totalModel.scheduleRows.some(function (row) { return row.kind === 'group' || row.kind === 'groupTotal'; }), 'single sector portfolio omits group sections');
  assert(closeNumber(asset1.values.mwault_year, 10), 'property expiry WAULT ' + asset1.values.mwault_year);
  assert(closeNumber(asset1.values.break_date, 7.5), 'property break WAULT ' + asset1.values.break_date);
  assert(asset1Break.values.break_date instanceof Date, 'unit break stays a date');
  assert(closeNumber(asset1.values.area_sqft, 19998), 'property area sums matched unit areas ' + asset1.values.area_sqft);
  assert(closeNumber(grand.values.area_sqft, 29997), 'grand area sums portfolio unit areas ' + grand.values.area_sqft);
  assert(closeNumber(grand.values.contracted_rent_pa, 4000), 'grand rent sums properties ' + grand.values.contracted_rent_pa);
  assert(closeNumber(grand.values.contracted_rent_psf, 4000 / 29997), 'grand psf recalculates ' + grand.values.contracted_rent_psf);
  assert(closeNumber(asset1.values.cv_psf, 5000 / 19998), 'property CV is fair value / area ' + asset1.values.cv_psf);
  assert(closeNumber(grand.values.cv_psf, 12000 / 29997), 'grand CV is fair value / area ' + grand.values.cv_psf);
  assert(grand.values.niy == null, 'grand yield stays blank');
  assert(closeNumber(grand.values.mwault_year, (10 * 100 + 10 * 100 + 5 * 100) / 300), 'grand expiry WAULT');
  assert(typeof grand.values.break_date === 'number', 'grand break WAULT uses units');
  const totalBook = buildWorkbookFromModel(totalModel);
  const totalSheet = totalBook.Sheets['Tenancy Schedule'];
  assert(totalSheet.N3.t === 'n' && totalSheet.N3.z === '0.00', 'property break cell is a WAULT number');
  assert(totalSheet.N4.t === 'd' && totalSheet.N4.z === 'dd/mm/yyyy', 'unit break cell stays a date');
  const annualFormat = '\u00a3#,##0';
  const headerRow = {};
  Object.keys(totalSheet).forEach(function (addr) {
    if (addr[0] === '!') return;
    const cell = XLSX.utils.decode_cell(addr);
    if (cell.r === 0) headerRow[totalSheet[addr].v] = cell.c;
  });
  function formatAt(header, rowIndex) {
    const addr = XLSX.utils.encode_cell({ r: rowIndex, c: headerRow[header] });
    return totalSheet[addr];
  }
  const contracted = formatAt('Contracted Rent (pa)', 2);
  const deemed = formatAt('Deemed Rent (psf)', 2);
  const market = formatAt('Market Rent (pa)', 2);
  const fair = formatAt('Fair Value September 2026', 2);
  const capital = formatAt('CV (psf)', 2);
  assert(contracted.t === 'n' && contracted.z === annualFormat && contracted.v === 1000, 'contracted rent format ' + contracted.z);
  assert(deemed.t === 'n' && deemed.z === annualFormat && deemed.v === 1300903, 'deemed rent format ' + deemed.z + ' ' + deemed.v);
  assert(market.t === 'n' && market.z === annualFormat && market.v === 4460000, 'market rent format ' + market.z);
  assert(fair.t === 'n' && fair.z === annualFormat && fair.v === 5000, 'fair value format ' + fair.z);
  assert(capital.t === 'n' && capital.z === '\u00a3#,##0.00', 'capital value format ' + capital.z);
  assert(totalSheet.C9.v === 'GRAND TOTAL' && typeof totalSheet.H9.v === 'number', 'grand total values stay in their own cells');
  function noInternalVertical(rowIndex) {
    const range = XLSX.utils.decode_range(totalSheet['!ref']);
    const firstVisible = 2;
    for (let c = firstVisible + 1; c < range.e.c; c += 1) {
      const cell = totalSheet[XLSX.utils.encode_cell({ r: rowIndex, c: c })];
      if (!cell || (cell.s.border && (cell.s.border.left || cell.s.border.right))) return false;
    }
    const first = totalSheet[XLSX.utils.encode_cell({ r: rowIndex, c: firstVisible })];
    const last = totalSheet[XLSX.utils.encode_cell({ r: rowIndex, c: range.e.c })];
    return first.s.border.left && !first.s.border.right && last.s.border.right && !last.s.border.left;
  }
  assert(String(totalSheet.C9.s.fill.fgColor.rgb).slice(-6) === '002060' && totalSheet.C9.s.font.color.rgb === 'FFFFFF' && totalSheet.C9.s.font.bold === true, 'grand total band');
  assert(noInternalVertical(8), 'grand total has no internal vertical borders');
  assert(totalSheet.C9.s.alignment.horizontal === 'left', 'summary labels stay left');
  assert(totalSheet.H9.s.alignment.horizontal === 'center', 'summary values stay centred');
  assert(!(totalSheet['!merges'] || []).some(function (merge) { return merge.s.r === 8; }), 'summary rows stay unmerged');
  const waultProperty = formatAt('WAULT (Years)', 2);
  const waultGrand = formatAt('WAULT (Years)', 8);
  const breakGrand = formatAt('Break Date', 8);
  assert(waultProperty.t === 'n' && waultProperty.z === '0.00', 'property WAULT format');
  assert(waultGrand.t === 'n' && waultGrand.z === '0.00' && waultGrand.v !== Math.round(waultGrand.v), 'grand WAULT keeps precision and displays 0.00');
  assert(breakGrand.t === 'n' && breakGrand.z === '0.00', 'grand break WAULT format');
  assert(formatAt('Deemed Rent (psf)', 8).z === annualFormat, 'summary deemed rent format');
  assert(formatAt('Fair Value September 2026', 8).z === annualFormat, 'summary fair value format');
  assert(formatAt('CV (psf)', 8).z === '\u00a3#,##0.00', 'summary capital value format');
  assert(formatAt('Area (sq ft)', 8).z === '#,##0' && formatAt('Contracted Rent (pa)', 8).z === annualFormat, 'summary area and rent formats');
  assert(formatAt('CV (psf)', 2).t === 'n' && formatAt('CV (psf)', 2).z === '£#,##0.00', 'capital value format');
  assert(formatAt('Fair Value September 2026', 2).t === 'n' && formatAt('Fair Value September 2026', 2).z === '£#,##0', 'fair value format');
  assert(formatAt('Fair Value September 2026', 0).v === 'Fair Value September 2026', 'written fair value heading');

  const propertyOnly = transformToPropertySummary(propertyParsed);
  assert(propertyOnly.ok && propertyOnly.rows.length === 6, 'property only dropped a valid property');
  assert(propertyOnly.rows.every(function (row) { return row.values.property; }), 'blank property name entered Property Only');
  const propertyBook = buildPropertySummaryWorkbook(propertyOnly);
  assert(propertyBook.SheetNames[0] === 'Property Summary', 'property only sheet');
  const propertyBuffer = XLSX.write(propertyBook, { bookType: 'xlsx', type: 'array' });
  assert(propertyBuffer.byteLength > 100, 'property only workbook was not created');

  const currentBytes = makeWorkbook(unitRefs, [
    unitMap('Asset 1', '1', 'Tenant A', { 'General|Contracted Rent': 100 }),
    unitMap('Asset 1', '2', 'Tenant B', { 'General|Contracted Rent': 200 }),
    unitMap('Asset 1', '2', 'Tenant B duplicate', { 'General|Contracted Rent': 200 }),
    unitMap('Asset 9', '1', 'New Tenant'),
    unitMap('', 'Total', ''),
  ]);
  const previousBytes = makeWorkbook(unitRefs, [
    unitMap('Asset 1', '1', 'Tenant A', { 'General|Contracted Rent': 150 }),
    unitMap('Asset 1', '3', 'Gone Tenant'),
    unitMap('Asset 8', '1', 'Same Tenant', { 'General|Contracted Rent': 80 }),
  ]);
  const unchangedBytes = makeWorkbook(unitRefs, [
    unitMap('Asset 8', '1', 'Same Tenant', { 'General|Contracted Rent': 80 }),
  ]);
  const currentParsed = await parseBuffer(currentBytes, 'current.xlsx', 'unit');
  const previousParsed = await parseBuffer(previousBytes, 'previous.xlsx', 'unit');
  const unchangedParsed = await parseBuffer(unchangedBytes, 'previous-same.xlsx', 'unit');
  assert(currentParsed.dataRowCount === 4, 'compare total row was kept');
  const compared = runTenancyCompare(currentParsed, previousParsed);
  const same = runTenancyCompare(unchangedParsed, unchangedParsed);
  assert(compared.ok && same.ok, 'compare failed without configuration');
  const statuses = {};
  compared.pairs.forEach(function (pair) { statuses[pair.status] = (statuses[pair.status] || 0) + 1; });
  assert(statuses.changed === 1, 'changed status ' + JSON.stringify(statuses));
  assert(statuses.new === 1, 'new status ' + JSON.stringify(statuses));
  assert(statuses.removed === 2, 'removed status ' + JSON.stringify(statuses));
  assert(statuses.ambiguous === 1, 'ambiguous status ' + JSON.stringify(statuses));
  assert(same.summary.unchanged === 1 && same.summary.changed === 0, 'unchanged compare');

  let unrelatedError = '';
  try {
    await parseBuffer(makeWorkbook([{ section: 'Info', field: 'Title' }], [['Hello']]), 'other.xlsx', 'property');
  } catch (err) {
    unrelatedError = err.message;
  }
  assert(unrelatedError.indexOf('Could not find header marker') === 0, 'unrelated workbook error: ' + unrelatedError);
  assert(unrelatedError.toLowerCase().indexOf('undefined') === -1, 'cryptic unrelated error');

  const propertyMissingName = propertyRefs.filter(function (ref) { return fieldKey(ref) !== 'General|Property Name'; });
  let missingNameError = '';
  try {
    await parseBuffer(makeWorkbook(propertyMissingName, [propertyMissingName.map(function () { return 'x'; })]), 'bad-property.xlsx', 'property');
  } catch (err) {
    missingNameError = err.message;
  }
  assert(missingNameError.indexOf('Source format not recognised') === 0, 'missing property name: ' + missingNameError);
  assert(missingNameError.indexOf('General > Property Name') !== -1, 'missing property name detail');

  const unitMissingSuite = unitRefs.filter(function (ref) { return fieldKey(ref) !== 'General|Suite'; });
  let missingSuiteError = '';
  try {
    await parseBuffer(makeWorkbook(unitMissingSuite, [unitMissingSuite.map(function () { return 'x'; })]), 'bad-unit.xlsx', 'unit');
  } catch (err) {
    missingSuiteError = err.message;
  }
  assert(missingSuiteError.indexOf('Source format not recognised') === 0, 'missing suite: ' + missingSuiteError);
  assert(missingSuiteError.indexOf('General > Suite') !== -1, 'missing suite detail');

  let swappedUnit = '';
  try {
    await parseBuffer(unitBytes, 'TS.xlsx', 'property');
  } catch (err) {
    swappedUnit = err.message;
  }
  let swappedProperty = '';
  try {
    await parseBuffer(propertyBytes, 'Property.xlsx', 'unit');
  } catch (err) {
    swappedProperty = err.message;
  }
  assert(swappedUnit.indexOf('Could not find header marker') === 0 || swappedUnit.indexOf('Source format not recognised') === 0, 'TS in property slot: ' + swappedUnit);
  assert(swappedProperty.indexOf('Could not find header marker') === 0 || swappedProperty.indexOf('Source format not recognised') === 0, 'Property in unit slot: ' + swappedProperty);
  assert(swappedUnit !== swappedProperty, 'the two source schemas were not distinguished');

  let runtimeConfig = '';
  walk(resolve(root, 'src'), function (file, text) {
    if (
      text.indexOf('localStorage') !== -1 ||
      text.indexOf('mappingConfig') !== -1 ||
      text.indexOf('defaultConfig') !== -1 ||
      text.indexOf('Property_sample') !== -1 ||
      text.indexOf('ts_sample') !== -1 ||
      text.indexOf('Feb-2024') !== -1
    ) {
      runtimeConfig += file + '\n';
    }
  });
  const indexHtml = readFileSync(resolve(root, 'index.html'), 'utf8');
  if (indexHtml.indexOf('localStorage') !== -1 || indexHtml.indexOf('Property_sample') !== -1) {
    runtimeConfig += 'index.html\n';
  }
  assert(!runtimeConfig, 'runtime still references configuration or samples:\n' + runtimeConfig);

  async function expectParse(bytes, name, fileType) {
    try {
      return await parseBuffer(bytes, name, fileType);
    } catch (err) {
      return err.message;
    }
  }

  function staticPropertyRow(refs) {
    return refs.map(function (ref) {
      if (ref.section === 'Occupied Area') return null;
      if (ref.field === 'External ID') return 'X1';
      if (ref.field === 'Property Name') return 'Asset';
      if (ref.field === 'Sector') return 'Healthcare';
      return 'x';
    });
  }

  function propertySheet(periodLabels, periodValues, options) {
    const dropName = options && options.dropName;
    const nonPeriods = options && options.nonPeriods;
    const labels = nonPeriods || periodLabels;
    const section = 'Occupied Area';
    const base = getRequiredPropertyFields().filter(function (ref) {
      return !dropName || ref.field !== 'Property Name';
    });
    const refs = base.concat(labels.map(function (label) { return { section: section, field: label }; }));
    const row = staticPropertyRow(base).concat(periodValues || labels.map(function () { return 1; }));
    return makeWorkbook(refs, [row]);
  }

  const feb = await expectParse(propertySheet(['Feb-2024', 'Feb-2025', 'Feb-2026', 'Feb-2027', 'Feb-2028']), 'feb.xlsx', 'property');
  const aug = await expectParse(propertySheet(['Aug-2027', 'Aug-2028', 'Aug-2029', 'Aug-2030', 'Aug-2031']), 'aug.xlsx', 'property');
  const mar = await expectParse(propertySheet(['Mar-2030', 'Mar-2031', 'Mar-2032']), 'mar.xlsx', 'property');
  function unitPeriodSheet(periodLabels, periodValues, options) {
    const nonPeriods = options && options.nonPeriods;
    const dropGroup = options && options.dropGroup;
    const base = [UNIT_SOURCE_FIELDS.leaseId].concat(getRequiredUnitFields());
    const labels = dropGroup ? [] : (nonPeriods || periodLabels);
    const section = 'Occupied Area (SF)';
    const refs = base.concat(labels.map(function (label) { return { section: section, field: label }; }));
    const row = base.map(function (ref) {
      if (ref.field === 'Property Name') return 'Asset 1';
      if (ref.field === 'Suite') return '1';
      if (ref.field === 'Tenant Name') return 'Tenant A';
      if (ref.field === 'Lease ID') return 'L1';
      if (ref.field === 'Lease Start' || ref.field === 'Lease Expiry') return new Date(2024, 0, 1);
      return 'x';
    }).concat((periodValues || labels.map(function () { return 1; })));
    return makeWorkbook(refs, [row]);
  }
  const noPeriods = await expectParse(unitPeriodSheet(null, null, { nonPeriods: ['Total', 'Notes'] }), 'notes.xlsx', 'unit');
  const missingGroup = await expectParse(unitPeriodSheet(null, null, { dropGroup: true }), 'nogroup.xlsx', 'unit');
  const missingName = await expectParse(propertySheet(['Aug-2027'], [10], { dropName: true }), 'noname.xlsx', 'property');
  assert(feb && feb.rows, 'Feb periods should be valid: ' + feb);
  assert(aug && aug.rows, 'Aug periods should be valid: ' + aug);
  assert(mar && mar.rows, 'Mar periods should be valid: ' + mar);
  assert(typeof noPeriods === 'string' && noPeriods.indexOf('No period columns found under:') !== -1 && noPeriods.indexOf('Occupied Area (SF)') !== -1, 'blank period group: ' + noPeriods);
  assert(typeof missingGroup === 'string' && missingGroup.indexOf('Occupied Area (SF)') !== -1, 'missing unit area group: ' + missingGroup);
  assert(typeof missingName === 'string' && missingName.indexOf('General > Property Name') !== -1, 'static field still required: ' + missingName);

  async function unitArea(labels) {
    const base = [UNIT_SOURCE_FIELDS.leaseId].concat(getRequiredUnitFields());
    const values = [15321, 15321, 0, 12000, 15321];
    const refs = base.concat(labels.map(function (label) {
      return { section: 'Occupied Area (SF)', field: label };
    })).concat([{ section: 'Capital Cost', field: 'Aug-2027' }]);
    const row = base.map(function (ref) {
      if (ref.field === 'Property Name') return 'Asset 1';
      if (ref.field === 'Suite') return '1';
      if (ref.field === 'Tenant Name') return 'Tenant A';
      if (ref.field === 'Lease ID') return 'L1';
      if (ref.field === 'Lease Start' || ref.field === 'Lease Expiry') return new Date(2024, 0, 1);
      return 'x';
    }).concat(values).concat([0]);
    const parsed = await parseBuffer(makeWorkbook(refs, [row]), 'area.xlsx', 'unit');
    const propertyBase = getRequiredPropertyFields().concat([{ section: 'Occupied Area', field: 'Aug-2027' }]);
    const propertyRow = propertyBase.map(function (ref) {
      if (ref.field === 'Property Name') return 'Asset 1';
      if (ref.field === 'External ID') return 'A1';
      if (ref.field === 'Sector') return 'Healthcare';
      if (ref.section === 'Occupied Area') return 100;
      return 'x';
    });
    const propertyParsedForArea = await parseBuffer(makeWorkbook(propertyBase, [propertyRow]), 'area-property.xlsx', 'property');
    const scheduled = transformToSchedule(propertyParsedForArea, parsed);
    const unitRow = scheduled.scheduleRows.find(function (entry) { return entry.kind === 'unit'; });
    return unitRow ? unitRow.values.area_sqft : null;
  }

  const earliestProperty = await expectParse(
    propertySheet(['Aug-2027', 'Aug-2028', 'Aug-2031'], [10, 50, 30]),
    'earliest.xlsx',
    'property'
  );
  const earliestArea = readSourceValue(
    earliestProperty.rows[0],
    earliestProperty.columns,
    'property',
    PROPERTY_SOURCE_FIELDS.occupiedArea
  );
  assert(earliestArea === 10, 'property area should use the earliest period, got ' + earliestArea);

  const augArea = await unitArea(['Aug-2027', 'Aug-2028', 'Aug-2029', 'Aug-2030', 'Aug-2031']);
  const febArea = await unitArea(['Feb-2032', 'Feb-2033', 'Feb-2034', 'Feb-2035', 'Feb-2036']);
  assert(augArea === 15321, 'Aug unit area ' + augArea);
  assert(febArea === 15321, 'rolled unit area ' + febArea);

  const scopedAreaRefs = unitRefs.concat([
    { section: 'Occupied Area (SF)', field: 'Aug-2028' },
    { section: 'Occupied Area (SF)', field: 'Aug-2029' },
  ]);
  const scopedUnits = makeWorkbook(scopedAreaRefs, [
    valuesRow(scopedAreaRefs, { 'General|Property Name': 'Asset 1', 'General|Suite': '1', 'General|Tenant Name': 'One', 'Occupied Area (SF)|Aug-2027': 10000, 'Occupied Area (SF)|Aug-2028': 10000, 'Occupied Area (SF)|Aug-2029': 8000 }),
    valuesRow(scopedAreaRefs, { 'General|Property Name': 'Asset 1', 'General|Suite': '2', 'General|Tenant Name': 'Two', 'Occupied Area (SF)|Aug-2027': 5000, 'Occupied Area (SF)|Aug-2028': 5500, 'Occupied Area (SF)|Aug-2029': 5500 }),
    valuesRow(scopedAreaRefs, { 'General|Property Name': 'Asset 1', 'General|Suite': '3', 'General|Tenant Name': 'Three', 'Occupied Area (SF)|Aug-2028': 2000, 'Occupied Area (SF)|Aug-2029': 2000 }),
  ]);
  const scopedProperty = makeWorkbook(propertyRefs, [propertyMap('Asset 1', 'Healthcare', { 'General|Say Value': 175000 })]);
  const scopedModel = transformToSchedule(
    await parseBuffer(scopedProperty, 'scoped-property.xlsx', 'property'),
    await parseBuffer(scopedUnits, 'scoped-units.xlsx', 'unit')
  );
  const scopedUnitsOut = scopedModel.scheduleRows.filter(function (row) { return row.kind === 'unit'; });
  const scopedPropertyOut = scopedModel.scheduleRows.find(function (row) { return row.kind === 'property'; });
  const scopedGrand = scopedModel.scheduleRows.find(function (row) { return row.kind === 'grandTotal'; });
  assert(!scopedModel.scheduleRows.some(function (row) { return row.kind === 'group' || row.kind === 'groupTotal'; }), 'one property omits group sections');
  assert(scopedUnitsOut.map(function (row) { return row.values.area_sqft; }).join(',') === '10000,5500,2000', 'unit areas stay row-scoped');
  assert(closeNumber(scopedPropertyOut.values.area_sqft, 17500), 'property area 17500');
  assert(closeNumber(scopedGrand.values.area_sqft, 17500), 'grand area 17500');
  assert(closeNumber(scopedPropertyOut.values.cv_psf, 10), 'property CV 10');
  assert(scopedPropertyOut.values.cv_psf !== scopedPropertyOut.values.fair_value, 'CV is not fair value');

  const mixedDates = makeWorkbook(propertyRefs, [
    propertyMap('Asset 1', 'Healthcare', { 'General|Traditional Valuation Date': new Date(2026, 8, 30) }),
    propertyMap('Asset 2', 'Healthcare', { 'General|Traditional Valuation Date': new Date(2025, 2, 15) }),
  ]);
  const mixedModel = transformToSchedule(
    await parseBuffer(mixedDates, 'mixed-dates.xlsx', 'property'),
    await parseBuffer(scopedUnits, 'scoped-units.xlsx', 'unit')
  );
  assert(mixedModel.columns.some(function (column) { return column.id === 'fair_value' && column.label === 'Fair Value'; }), 'mixed dates use generic Fair Value');
  assert(mixedModel.warnings.some(function (warning) { return warning.indexOf('Multiple valuation dates detected') !== -1; }), 'mixed date warning');

  const propertySample = resolve(root, 'samples/Property_sample.xlsx');
  const unitSample = resolve(root, 'samples/ts_sample.xlsx');
  if (existsSync(propertySample) && existsSync(unitSample)) {
    const sampleProperty = await parseBuffer(readFileSync(propertySample), 'Property_sample.xlsx', 'property');
    const sampleUnit = await parseBuffer(readFileSync(unitSample), 'ts_sample.xlsx', 'unit');
    const sampleModel = transformToSchedule(sampleProperty, sampleUnit);
    const samplePropertyOnly = transformToPropertySummary(sampleProperty);
    const sampleCompare = runTenancyCompare(sampleUnit, sampleUnit);
    assert(sampleModel.ok && samplePropertyOnly.ok && sampleCompare.ok, 'sample fixtures failed');
    assert(sampleModel.scheduleRows.some(function (row) { return row.kind === 'group'; }), 'sample sector grouping');
    const sampleBook = buildWorkbookFromModel(sampleModel);
    assert(sampleBook.Sheets['Tenancy Schedule'].C1.v === 'Property Reference', 'sample schedule header');
    function close(value, expected) {
      return typeof value === 'number' && Math.abs(value - expected) < 0.02;
    }
    const propertyAreas = sampleModel.scheduleRows.filter(function (row) { return row.kind === 'property'; }).map(function (row) { return row.values.area_sqft; });
    const unitAreas = sampleModel.scheduleRows.filter(function (row) { return row.kind === 'unit'; }).map(function (row) { return row.values.area_sqft; });
    assert(propertyAreas.length === 2, 'sample property count');
    assert(unitAreas.some(function (value) { return close(value, 741); }) && unitAreas.some(function (value) { return close(value, 856); }), 'sample unit areas stay distinct');
    const namedUnit = sampleModel.scheduleRows.find(function (row) { return row.kind === 'unit'; });
    const namedProperty = sampleModel.scheduleRows.find(function (row) { return row.kind === 'property' && row.matchKey === namedUnit.matchKey; });
    assert(close(namedProperty.values.area_sqft, 741 + 856), 'sample property area sums its units');
    assert(sampleProperty.rows.length === 2 && sampleUnit.rows.length === 11, 'sample footer rows were not excluded');
    console.log('sample fixtures parsed', sampleModel.summary.propertiesProcessed, 'properties');
  } else {
    console.log('sample files not present; synthetic fixtures were used');
  }

  const { setReportLayout, resetReportLayout, defaultOptionalIds } = await vite.ssrLoadModule('/src/logic/reportLayout.js');
  const { assetUnitReference } = await vite.ssrLoadModule('/src/standardiser/transform.js');
  assert(assetUnitReference('Copper House', 'Unit 01') === 'Copper House_Unit 01', 'joined asset unit reference');
  assert(assetUnitReference('Copper House', ' ') === 'Copper House', 'address-only reference');
  assert(assetUnitReference('', 'Unit 01') === 'Unit 01', 'unit-only reference');
  const referenceUnit = totalModel.scheduleRows.find(function (row) { return row.kind === 'unit' && row.values.unit === 'A'; });
  assert(referenceUnit.values.asset_unit_reference === 'Asset 1_A', 'unit reference uses that row ' + referenceUnit.values.asset_unit_reference);
  assert(totalModel.scheduleRows.find(function (row) { return row.kind === 'property'; }).values.asset_unit_reference == null, 'property reference column stays blank');
  assert(totalModel.scheduleRows.find(function (row) { return row.kind === 'grandTotal'; }).values.tenant_reference == null, 'grand tenant reference stays blank');

  setReportLayout(defaultOptionalIds().filter(function (id) { return id !== 'deemed_rent_psf' && id !== 'area_sqft'; }));
  const dependencyModel = transformToSchedule(
    await parseBuffer(secondProperty, 'layout-property.xlsx', 'property'),
    await parseBuffer(totalUnits, 'layout-units.xlsx', 'unit')
  );
  assert(!dependencyModel.columns.some(function (column) { return column.id === 'area_sqft' || column.id === 'deemed_rent_psf'; }), 'removed fields are absent');
  assert(dependencyModel.columns[0].id === 'asset_unit_reference' && dependencyModel.columns[2].id === 'property_reference' && dependencyModel.columns[5].id === 'address', 'fixed columns stay first');
  const dependencyAsset = dependencyModel.scheduleRows.find(function (row) { return row.kind === 'property' && row.values.property_reference === 'ASSET-1'; });
  assert(closeNumber(dependencyAsset.values.cv_psf, 5000 / 19998), 'capital value still uses internal area');
  const ids = defaultOptionalIds().filter(function (id) { return id !== 'mwault_year'; });
  ids.splice(ids.indexOf('area_sqft'), 0, 'mwault_year');
  setReportLayout(ids);
  const reordered = transformToSchedule(
    await parseBuffer(secondProperty, 'order-property.xlsx', 'property'),
    await parseBuffer(totalUnits, 'order-units.xlsx', 'unit')
  );
  const waultAt = reordered.columns.findIndex(function (column) { return column.id === 'mwault_year'; });
  const areaAt = reordered.columns.findIndex(function (column) { return column.id === 'area_sqft'; });
  assert(waultAt !== -1 && waultAt < areaAt, 'WAULT can be placed before Area');
  const reorderedSheet = buildWorkbookFromModel(reordered).Sheets['Tenancy Schedule'];
  const reorderedHeaders = {};
  Object.keys(reorderedSheet).forEach(function (addr) {
    if (addr[0] === '!') return;
    const decoded = XLSX.utils.decode_cell(addr);
    if (decoded.r === 0) reorderedHeaders[reorderedSheet[addr].v] = decoded.c;
  });
  assert(reorderedSheet[XLSX.utils.encode_cell({ r: 2, c: reorderedHeaders['WAULT (Years)'] })].z === '0.00', 'moved WAULT keeps 0.00');
  assert(reorderedSheet[XLSX.utils.encode_cell({ r: 2, c: reorderedHeaders['Area (sq ft)'] })].z === '#,##0', 'moved Area keeps its format');
  const reorderedGrand = reordered.scheduleRows.find(function (row) { return row.kind === 'grandTotal'; });
  assert(closeNumber(reorderedGrand.values.mwault_year, (10 * 100 + 10 * 100 + 5 * 100) / 300), 'grand WAULT follows the field after reorder');
  resetReportLayout();

  const currentJune = new Date(2026, 8, 30);
  const previousJune = new Date(2026, 5, 30);
  function comparisonProperty(name, ref, sector, say, erv, date) {
    return propertyMap(name, sector, {
      'General|External ID': ref,
      'General|Say Value': say,
      'General|Rental Value (ERV)': erv,
      'General|Traditional Valuation Date': date,
    });
  }
  function comparisonUnit(name, suite, erv) {
    return unitMap(name, suite, suite, { 'Variable|Rental Value (ERV)': erv });
  }
  const currentPropertyBytes = makeWorkbook(propertyRefs, [
    comparisonProperty('Alpha', 'A', 'Healthcare', 44100000, 5000, currentJune),
    comparisonProperty('Beta', 'B', 'Healthcare', 17820000, 2000, currentJune),
    comparisonProperty('Gamma', 'C', 'Offices', 1000000, 100, currentJune),
    comparisonProperty('Echo', 'E', 'Healthcare', 10000000, 50, currentJune),
  ]);
  const previousPropertyBytes = makeWorkbook(propertyRefs, [
    comparisonProperty('Alpha', 'A', 'Healthcare', 46800000, 4000, previousJune),
    comparisonProperty('Beta', 'B', 'Healthcare', 17720000, 1500, previousJune),
    comparisonProperty('Delta', 'D', 'Healthcare', 999, 10, previousJune),
    comparisonProperty('Echo', 'E', 'Healthcare', 10000000, 80, previousJune),
  ]);
  const currentUnitBytes = makeWorkbook(unitRefs, [
    comparisonUnit('Alpha', 'Unit 01', 10),
    comparisonUnit('Alpha', 'Unit 02', 20),
    comparisonUnit('Alpha', 'Unit 03', 30),
    comparisonUnit('Beta', 'Unit 01', 50),
    comparisonUnit('Echo', 'Unit 01', 1),
    comparisonUnit('Echo', 'Unit 02', 1),
  ]);
  const previousUnitBytes = makeWorkbook(unitRefs, [
    comparisonUnit('Alpha', 'Unit 01', 15),
    comparisonUnit('Alpha', 'Unit 03', 25),
    comparisonUnit('Alpha', 'Unit 04', 99),
    comparisonUnit('Beta', 'Unit 01', 80),
    comparisonUnit('Echo', 'Unit 01', 5000000),
    comparisonUnit('Echo', 'Unit 02', 3000000),
    comparisonUnit('Echo', 'Unit 99', 2000000),
  ]);
  setReportLayout(defaultOptionalIds(), { market_rent_pa: true });
  const valuationCompare = transformToSchedule(
    await parseBuffer(currentPropertyBytes, 'current-property.xlsx', 'property'),
    await parseBuffer(currentUnitBytes, 'current-units.xlsx', 'unit'),
    {
      previousProperty: await parseBuffer(previousPropertyBytes, 'previous-property.xlsx', 'property'),
      previousUnit: await parseBuffer(previousUnitBytes, 'previous-units.xlsx', 'unit'),
    }
  );
  assert(valuationCompare.ok, 'comparison schedule generates');
  assert(!valuationCompare.scheduleRows.some(function (row) { return row.values && row.values.property_reference === 'D'; }), 'previous-only property is ignored');
  assert(!valuationCompare.scheduleRows.some(function (row) { return row.kind === 'unit' && row.values.unit === 'Unit 04'; }), 'previous-only unit is ignored');
  const fairAt = valuationCompare.columns.findIndex(function (column) { return column.id === 'fair_value'; });
  assert(valuationCompare.columns[fairAt + 1].id === 'fair_value__previous' && valuationCompare.columns[fairAt + 2].id === 'fair_value__change', 'fair value comparison columns stay beside the field');
  const rentAt = valuationCompare.columns.findIndex(function (column) { return column.id === 'market_rent_pa'; });
  assert(valuationCompare.columns[rentAt + 1].id === 'market_rent_pa__previous', 'market rent previous column is adjacent');
  assert(!valuationCompare.columns.some(function (column) { return column.id === 'market_rent_pa__change'; }), 'market rent has no change column');
  const alpha = valuationCompare.scheduleRows.find(function (row) { return row.kind === 'property' && row.values.property_reference === 'A'; });
  const beta = valuationCompare.scheduleRows.find(function (row) { return row.kind === 'property' && row.values.property_reference === 'B'; });
  const gamma = valuationCompare.scheduleRows.find(function (row) { return row.kind === 'property' && row.values.property_reference === 'C'; });
  const echo = valuationCompare.scheduleRows.find(function (row) { return row.kind === 'property' && row.values.property_reference === 'E'; });
  assert(alpha.values.fair_value__previous === 46800000 && gamma.values.fair_value__previous == null, 'property match uses External ID and unmatched stays blank');
  assert(closeNumber(alpha.values.fair_value__change, (44100000 / 46800000) - 1), 'fair value change uses current divided by previous');
  const echoUnits = valuationCompare.scheduleRows.filter(function (row) { return row.kind === 'unit' && row.matchKey === echo.matchKey; });
  const echoUnitRent = echoUnits.reduce(function (sum, row) { return sum + (row.values.market_rent_pa__previous || 0); }, 0);
  assert(echo.values.fair_value__previous === 10000000 && echoUnitRent === 8000000, 'previous fair value stays the direct property value when matched units would only reconstruct 8000000');
  const alphaUnits = valuationCompare.scheduleRows.filter(function (row) { return row.kind === 'unit' && row.matchKey === alpha.matchKey; });
  const unit01 = alphaUnits.find(function (row) { return row.values.unit === 'Unit 01'; });
  const unit02 = alphaUnits.find(function (row) { return row.values.unit === 'Unit 02'; });
  const unit03 = alphaUnits.find(function (row) { return row.values.unit === 'Unit 03'; });
  assert(unit01.values.market_rent_pa__previous === 15 && unit03.values.market_rent_pa__previous === 25, 'matched units keep their own previous rent');
  assert(unit02.values.market_rent_pa__previous == null, 'unmatched unit comparison stays blank');
  assert(unit01.values.fair_value__previous == null && unit01.values.fair_value__change == null, 'unit fair value comparison stays blank');
  const betaUnit = valuationCompare.scheduleRows.find(function (row) { return row.kind === 'unit' && row.values.unit === 'Unit 01' && row.values.market_rent_pa === 50; });
  assert(betaUnit.values.market_rent_pa__previous === 80, 'same unit name in another property does not cross-match');
  const valuationHealthcare = valuationCompare.scheduleRows.find(function (row) { return row.kind === 'groupTotal' && row.sector === 'Healthcare'; });
  assert(valuationHealthcare.values.fair_value__previous === 46800000 + 17720000 + 10000000, 'sector previous fair value sums matched property values');
  const valuationGrand = valuationCompare.scheduleRows.find(function (row) { return row.kind === 'grandTotal'; });
  assert(valuationGrand.values.fair_value__previous === 46800000 + 17720000 + 10000000, 'grand previous fair value ignores previous-only properties');
  const valuationBook = buildWorkbookFromModel(valuationCompare).Sheets['Tenancy Schedule'];
  function cellFor(row, columnId) {
    const column = valuationCompare.columns.findIndex(function (item) { return item.id === columnId; });
    const rowIndex = valuationCompare.scheduleRows.indexOf(row) + 2;
    return valuationBook[XLSX.utils.encode_cell({ r: rowIndex, c: column })];
  }
  assert(cellFor(alpha, 'fair_value').s.font.color.rgb === 'FF0000' && cellFor(alpha, 'fair_value').s.font.bold === true, 'lower current fair value is exact red and stays bold');
  assert(cellFor(alpha, 'fair_value').s.fill.fgColor.rgb !== 'FFFFCC', 'property fair value does not use the unit change fill');
  assert(cellFor(alpha, 'fair_value__previous').s.font.color.rgb === '000000', 'previous fair value stays neutral');
  assert(cellFor(alpha, 'fair_value__change').s.font.color.rgb === 'FF0000' && cellFor(alpha, 'fair_value__change').z === '0.00%', 'negative fair value change is exact red percent');
  assert(cellFor(beta, 'fair_value').s.font.color.rgb === '00B050', 'higher current fair value is exact green');
  assert(cellFor(beta, 'fair_value__change').s.font.color.rgb === '00B050', 'positive fair value change is exact green');
  assert(cellFor(gamma, 'fair_value').s.font.color.rgb === '000000' && cellFor(gamma, 'fair_value').s.fill.fgColor.rgb !== 'FFFFCC', 'missing previous value is not coloured');
  const lowerUnit = cellFor(unit01, 'market_rent_pa');
  const higherUnit = cellFor(unit03, 'market_rent_pa');
  const unmatchedUnit = cellFor(unit02, 'market_rent_pa');
  const previousUnitRent = cellFor(unit01, 'market_rent_pa__previous');
  assert(lowerUnit.s.fill.fgColor.rgb === 'FFFFCC' && lowerUnit.s.font.color.rgb === 'FF0000' && lowerUnit.s.font.bold !== true, 'decreased unit current value is yellow and exact red, not bold');
  assert(higherUnit.s.fill.fgColor.rgb === 'FFFFCC' && higherUnit.s.font.color.rgb === '00B050' && higherUnit.s.font.bold !== true, 'increased unit current value is yellow and exact green, not bold');
  assert(unmatchedUnit.s.fill.fgColor.rgb !== 'FFFFCC' && unmatchedUnit.s.font.color.rgb === '000000', 'unit with no previous value stays unhighlighted');
  assert(previousUnitRent.s.fill.fgColor.rgb !== 'FFFFCC' && previousUnitRent.s.font.color.rgb === '000000', 'previous unit value stays neutral');
  assert(cellFor(valuationHealthcare, 'fair_value').s.font.bold === true && cellFor(valuationGrand, 'fair_value__change').s.font.color.rgb === 'FF0000', 'summary comparison keeps bold text and uses exact red');
  const valuationHeaders = Object.keys(valuationBook).filter(function (addr) { return addr[0] !== '!' && XLSX.utils.decode_cell(addr).r === 0; }).map(function (addr) { return valuationBook[addr].v; });
  assert(valuationHeaders.indexOf('Fair Value\nSeptember 2026') !== -1 && valuationHeaders.indexOf('Fair Value\nJune 2026') !== -1, 'fair value headers use each valuation date');
  assert(valuationHeaders.indexOf('Market Rent (pa)\nSeptember 2026') !== -1 && valuationHeaders.indexOf('Market Rent (pa)\nJune 2026') !== -1, 'compared field headers use both valuation dates');
  const propertyOnlyPrevious = transformToSchedule(
    await parseBuffer(currentPropertyBytes, 'current-property.xlsx', 'property'),
    await parseBuffer(currentUnitBytes, 'current-units.xlsx', 'unit'),
    { previousProperty: await parseBuffer(previousPropertyBytes, 'previous-property.xlsx', 'property') }
  );
  assert(propertyOnlyPrevious.columns.some(function (column) { return column.id === 'fair_value__previous'; }), 'previous property alone still enables fair value comparison');
  assert(propertyOnlyPrevious.scheduleRows.find(function (row) { return row.kind === 'unit' && row.values.unit === 'Unit 01' && row.values.market_rent_pa === 10; }).values.market_rent_pa__previous == null, 'unit comparison stays blank without a previous unit file');
  const plain = transformToSchedule(
    await parseBuffer(currentPropertyBytes, 'current-property.xlsx', 'property'),
    await parseBuffer(currentUnitBytes, 'current-units.xlsx', 'unit')
  );
  assert(!plain.columns.some(function (column) { return column.id === 'fair_value__previous' || column.id === 'fair_value__change'; }), 'fair value comparison stays hidden until a previous property file is loaded');

  const { describeRule, methodLabel } = await vite.ssrLoadModule('/src/logic/describe.js');
  const { getNumberFormat } = await vite.ssrLoadModule('/src/excel/writer.js');
  const capColumn = DEFAULT_SCHEDULE_COLUMNS.find(function (column) { return column.id === 'cap_ex'; });
  assert(capColumn.format === '£#,##0;-£#,##0', 'cap ex uses a normal negative currency format');
  assert(capColumn.format.indexOf('[Red]') === -1, 'cap ex format has no red negative colour');
  assert(getNumberFormat('cap_ex', -15000) === '£#,##0;-£#,##0'.replace(/£/g, '\u00a3'), 'excel cap ex format has no decimals or red');
  assert(methodLabel(capColumn.logic.property) === 'Source Field', 'property cap ex value method');
  assert(methodLabel(capColumn.logic.unit) === 'Aggregated Source / Derived Aggregation', 'unit cap ex value method');
  assert(methodLabel(capColumn.logic.sectorTotal) === 'Summary Aggregation', 'sector cap ex value method');
  assert(describeRule(capColumn.logic.property, 'property', DEFAULT_SCHEDULE_COLUMNS, 'cap_ex') === 'Property › General › Capital Costs\nUses Capital Costs directly from the Property Level source.', 'property cap ex logic text');
  assert(describeRule(capColumn.logic.unit, 'unit', DEFAULT_SCHEDULE_COLUMNS, 'cap_ex') === 'Unit / TS › Capital Cost › All Period Columns\nAggregation: Sum\nSign Convention: Cost / Outflow\nOutput: Negative absolute value\nSums all Capital Cost period values for the current Unit and reports the result as a negative cost.', 'unit cap ex logic text');
  assert(capColumn.logic.unit.sign === 'cost' && !capColumn.logic.property.sign, 'only unit cap ex uses the cost sign');
  assert(describeRule(capColumn.logic.sectorTotal, 'sectorTotal', DEFAULT_SCHEDULE_COLUMNS, 'cap_ex') === 'SUM Property › General › Capital Costs in Sector', 'sector cap ex logic text');
  assert(describeRule(capColumn.logic.grandTotal, 'grandTotal', DEFAULT_SCHEDULE_COLUMNS, 'cap_ex') === 'SUM Property › General › Capital Costs in Portfolio', 'grand cap ex logic text');
  assert(capColumn.logic.unit.ref.section === 'Capital Cost' && capColumn.logic.unit.ref.selection === 'allPeriods' && capColumn.logic.unit.ref.aggregation === 'sum' && capColumn.logic.unit.ref.scope === 'currentUnitRow', 'unit cap ex sums every period on the current row');
  assert(capColumn.logic.property.ref.section === 'General' && capColumn.logic.property.ref.field === 'Capital Costs', 'property cap ex is the static capital costs field');
  assert(defaultOptionalIds().indexOf('cap_ex') !== -1, 'cap ex stays an optional report field');
  const capDraft = spec.document.productionDefinition.columns.find(function (column) { return column.id === 'cap_ex'; });
  assert(capDraft && capDraft.logic.property.ref.field === 'Capital Costs' && capDraft.logic.unit.ref.section === 'Capital Cost' && capDraft.logic.sectorTotal.summary === 'sum' && capDraft.logic.sectorTotal.scope === 'properties', 'draft export carries the shared cap ex definition');

  const capPropertyRefs = propertyRefs.concat([
    { section: 'Capital Expenditure', field: 'Aug-2027' },
    { section: 'Capital Expenditure', field: 'Aug-2028' },
  ]);
  const capUnitRefs = unitRefs.concat([
    { section: 'Capital Cost', field: 'Aug-2028' },
    { section: 'Capital Cost', field: 'Aug-2029' },
  ]);
  const capPropertyBytes = makeWorkbook(capPropertyRefs, [
    valuesRow(capPropertyRefs, { 'General|Property Name': 'Asset A', 'General|Sector': 'Healthcare', 'General|External ID': 'ASSET-A', 'General|Traditional Valuation Date': valuationDate, 'General|City': 'Leeds', 'General|Capital Costs': -130000, 'Capital Expenditure|Aug-2027': 999999, 'Capital Expenditure|Aug-2028': 1 }),
    valuesRow(capPropertyRefs, { 'General|Property Name': 'Asset B', 'General|Sector': 'Healthcare', 'General|External ID': 'ASSET-B', 'General|Traditional Valuation Date': valuationDate, 'General|City': 'Leeds', 'General|Capital Costs': 70000, 'Capital Expenditure|Aug-2027': 500000 }),
    valuesRow(capPropertyRefs, { 'General|Property Name': 'Asset C', 'General|Sector': 'Offices', 'General|External ID': 'ASSET-C', 'General|Traditional Valuation Date': valuationDate, 'General|City': 'Leeds', 'General|Capital Costs': 50000, 'Capital Expenditure|Aug-2027': 800000 }),
    valuesRow(capPropertyRefs, { 'General|Property Name': 'Asset Blank', 'General|Sector': 'Healthcare', 'General|External ID': 'ASSET-BLANK', 'General|Traditional Valuation Date': valuationDate, 'General|City': 'Leeds', 'General|Capital Costs': null }),
  ]);
  const capUnitBytes = makeWorkbook(capUnitRefs, [
    valuesRow(capUnitRefs, { 'General|Property Name': 'Asset A', 'General|Suite': 'A', 'General|Tenant Name': 'Tenant A', 'Capital Cost|Aug-2027': 10000, 'Capital Cost|Aug-2028': 5000, 'Capital Cost|Aug-2029': 0 }),
    valuesRow(capUnitRefs, { 'General|Property Name': 'Asset A', 'General|Suite': 'B', 'General|Tenant Name': 'Tenant B', 'Capital Cost|Aug-2027': 2000, 'Capital Cost|Aug-2028': 3000 }),
    valuesRow(capUnitRefs, { 'General|Property Name': 'Asset B', 'General|Suite': 'C', 'General|Tenant Name': 'Tenant C', 'Capital Cost|Aug-2027': 999999 }),
  ]);
  const capModel = transformToSchedule(
    await parseBuffer(capPropertyBytes, 'cap-property.xlsx', 'property'),
    await parseBuffer(capUnitBytes, 'cap-units.xlsx', 'unit')
  );
  const capPropertyA = capModel.scheduleRows.find(function (row) { return row.kind === 'property' && row.values.address === 'Asset A'; });
  const capPropertyB = capModel.scheduleRows.find(function (row) { return row.kind === 'property' && row.values.address === 'Asset B'; });
  const capPropertyC = capModel.scheduleRows.find(function (row) { return row.kind === 'property' && row.values.address === 'Asset C'; });
  const capPropertyBlank = capModel.scheduleRows.find(function (row) { return row.kind === 'property' && row.values.address === 'Asset Blank'; });
  const capUnitA = capModel.scheduleRows.find(function (row) { return row.kind === 'unit' && row.values.unit === 'A'; });
  const capUnitB = capModel.scheduleRows.find(function (row) { return row.kind === 'unit' && row.values.unit === 'B'; });
  const capHealthcare = capModel.scheduleRows.find(function (row) { return row.kind === 'groupTotal' && row.sector === 'Healthcare'; });
  const capGrand = capModel.scheduleRows.find(function (row) { return row.kind === 'grandTotal'; });
  assert(capPropertyA && capPropertyA.values.cap_ex === -130000, 'property cap ex keeps the source sign, got ' + (capPropertyA && capPropertyA.values.cap_ex));
  assert(capPropertyB && capPropertyB.values.cap_ex === 70000, 'positive property cap ex is not flipped by the unit rule');
  assert(capPropertyC && capPropertyC.values.cap_ex === 50000, 'property C cap ex');
  assert(capPropertyBlank && capPropertyBlank.values.cap_ex == null, 'blank capital costs stays blank');
  assert(capUnitA && capUnitA.values.cap_ex === -15000, 'unit A cap ex is a negative cost, got ' + (capUnitA && capUnitA.values.cap_ex));
  assert(capUnitB && capUnitB.values.cap_ex === -5000, 'unit B cap ex stays on its own row, got ' + (capUnitB && capUnitB.values.cap_ex));
  const capUnitC = capModel.scheduleRows.find(function (row) { return row.kind === 'unit' && row.values.unit === 'C'; });
  assert(capUnitC && capUnitC.values.cap_ex === -999999, 'unit C cap ex is row-scoped');
  assert(capHealthcare && capHealthcare.values.cap_ex === -60000, 'sector cap ex sums property capital costs once, got ' + (capHealthcare && capHealthcare.values.cap_ex));
  assert(capGrand && capGrand.values.cap_ex === -10000, 'grand cap ex sums property capital costs only, got ' + (capGrand && capGrand.values.cap_ex));
  const capBook = buildWorkbookFromModel(capModel);
  const capSheet = capBook.Sheets['Tenancy Schedule'];
  const capCol = capModel.columns.findIndex(function (column) { return column.id === 'cap_ex'; });
  const capExcelRow = capModel.scheduleRows.findIndex(function (row) { return row.kind === 'property' && row.values.address === 'Asset A'; });
  const capCell = capSheet[XLSX.utils.encode_cell({ r: capExcelRow + 2, c: capCol })];
  const capFormat = '£#,##0;-£#,##0'.replace(/£/g, '\u00a3');
  assert(capCell && capCell.v === -130000 && capCell.z === capFormat && capCell.z.indexOf('[Red]') === -1 && capCell.s.font.color.rgb === '000000', 'negative property cap ex stays black');
  const capUnitExcel = capModel.scheduleRows.findIndex(function (row) { return row.kind === 'unit' && row.values.unit === 'A'; });
  const capUnitCell = capSheet[XLSX.utils.encode_cell({ r: capUnitExcel + 2, c: capCol })];
  assert(capUnitCell && capUnitCell.v === -15000 && capUnitCell.z === capFormat && capUnitCell.s.font.color.rgb === '000000', 'negative unit cap ex stays black');
  const capTotalExcel = capModel.scheduleRows.findIndex(function (row) { return row.kind === 'groupTotal' && row.sector === 'Healthcare'; });
  const capTotalCell = capSheet[XLSX.utils.encode_cell({ r: capTotalExcel + 2, c: capCol })];
  assert(capTotalCell && capTotalCell.v === -60000 && capTotalCell.s.font.color.rgb === 'FFFFFF', 'sector cap ex keeps the summary font');
  const capGrandExcel = capModel.scheduleRows.findIndex(function (row) { return row.kind === 'grandTotal'; });
  const capGrandCell = capSheet[XLSX.utils.encode_cell({ r: capGrandExcel + 2, c: capCol })];
  assert(capGrandCell && capGrandCell.v === -10000 && capGrandCell.s.font.color.rgb === 'FFFFFF', 'grand cap ex keeps the summary font');
  ['group', 'property', 'unit', 'groupTotal', 'grandTotal'].forEach(function (kind) {
    const rowIndex = capModel.scheduleRows.findIndex(function (row) { return row.kind === kind; });
    assert(rowIndex !== -1 && capSheet['!rows'][rowIndex + 2].hpt === 24, kind + ' cap workbook row height');
  });

  const missingCapitalCosts = propertyRefs.filter(function (ref) { return fieldKey(ref) !== 'General|Capital Costs'; });
  const missingCapitalCostGroup = unitRefs.filter(function (ref) { return ref.section !== 'Capital Cost'; });
  const nonPeriodCapitalCost = unitRefs.map(function (ref) {
    return ref.section === 'Capital Cost' ? { section: 'Capital Cost', field: 'Total' } : ref;
  });
  const missingCosts = await expectParse(makeWorkbook(missingCapitalCosts, [missingCapitalCosts.map(function () { return 'x'; })]), 'no-costs.xlsx', 'property');
  const missingGroupCap = await expectParse(makeWorkbook(missingCapitalCostGroup, [missingCapitalCostGroup.map(function () { return 'x'; })]), 'no-cap-group.xlsx', 'unit');
  const nonPeriodCap = await expectParse(makeWorkbook(nonPeriodCapitalCost, [nonPeriodCapitalCost.map(function (ref) {
    if (ref.field === 'Property Name') return 'Asset 1';
    if (ref.field === 'Suite') return '1';
    if (ref.field === 'Lease ID') return 'L1';
    return 'x';
  })]), 'cap-total.xlsx', 'unit');
  assert(typeof missingCosts === 'string' && missingCosts.indexOf('General > Capital Costs') !== -1, 'property validation requires Capital Costs: ' + missingCosts);
  assert(typeof missingGroupCap === 'string' && missingGroupCap.indexOf('Capital Cost') !== -1, 'unit validation requires Capital Cost group: ' + missingGroupCap);
  assert(typeof nonPeriodCap === 'string' && nonPeriodCap.indexOf('No period columns found under:') !== -1 && nonPeriodCap.indexOf('Capital Cost') !== -1, 'unit capital cost accepts any period date: ' + nonPeriodCap);

  const { roundedChangePercentagePoints, fairValueChangeTone } = await vite.ssrLoadModule('/src/logic/comparison.js');
  assert(roundedChangePercentagePoints(0.00004) === 0 && fairValueChangeTone(0.00004) === '', 'fair value change of +0.004% rounds to no change');
  assert(roundedChangePercentagePoints(-0.00004) === 0 && fairValueChangeTone(-0.00004) === '' && Object.is(roundedChangePercentagePoints(-0.00004), 0), 'fair value change of -0.004% rounds to positive zero');
  assert(roundedChangePercentagePoints(0.00006) === 0.01 && fairValueChangeTone(0.00006) === 'up', 'fair value change of +0.006% rounds to an increase');
  assert(roundedChangePercentagePoints(-0.00006) === -0.01 && fairValueChangeTone(-0.00006) === 'down', 'fair value change of -0.006% rounds to a decrease');
  const toleranceRows = [
    { name: 'up-noise', ratio: 0.00004, value: 0, color: '000000' },
    { name: 'down-noise', ratio: -0.00004, value: 0, color: '000000' },
    { name: 'up', ratio: 0.00006, value: 0.00006, color: '00B050' },
    { name: 'down', ratio: -0.00006, value: -0.00006, color: 'FF0000' },
  ];
  const toleranceModel = {
    columns: [
      { id: 'fair_value', label: 'Fair Value', comparisonRole: 'current', parentId: 'fair_value', directionHighlight: false },
      { id: 'fair_value__change', label: 'Change %', comparisonRole: 'change', parentId: 'fair_value', format: '0.00%' },
    ],
    scheduleRows: toleranceRows.map(function (item) {
      return { kind: 'property', values: { fair_value: 1, fair_value__change: item.ratio } };
    }),
    unmatchedRows: [],
  };
  const toleranceSheet = buildWorkbookFromModel(toleranceModel).Sheets['Tenancy Schedule'];
  toleranceRows.forEach(function (item, index) {
    const cell = toleranceSheet[XLSX.utils.encode_cell({ r: index + 2, c: 1 })];
    assert(cell.v === item.value && Object.is(cell.v, item.value) && cell.s.font.color.rgb === item.color && cell.z === '0.00%', 'fair value change ' + item.name + ' uses two-decimal percentage tolerance');
  });
  resetReportLayout();

  const {
    assessBreakdown,
    buildPortfolioGroups,
    classifyGroupValue,
    getBreakdownMode,
    getCustomConfig,
    reconcileCustomAssignments,
    resetPortfolioBreakdown,
    setBreakdownMode,
    setCustomConfig,
    breakdownSpecification,
  } = await vite.ssrLoadModule('/src/logic/portfolioBreakdown.js');
  assert(getBreakdownMode() === 'sector', 'portfolio breakdown defaults to sector');
  assert(classifyGroupValue('  Industrial   Park ').key === 'industrial park', 'grouping collapses whitespace');
  assert(classifyGroupValue('UNCLASSIFIED').unclassified && classifyGroupValue('').unclassified, 'blank and unclassified share one bucket');

  async function breakdownModel(rows, mode, extraRefs, customConfig) {
    const refs = propertyRefs.concat(extraRefs || []);
    const bytes = makeWorkbook(refs, rows.map(function (row) {
      return valuesRow(refs, Object.assign({
        'General|Property Name': row.name,
        'General|External ID': row.id,
        'General|Sector': row.sector,
        'General|Traditional Valuation Date': valuationDate,
        'General|City': 'Leeds',
        'General|Region / Country': row.region,
      }, row.extra || {}));
    }));
    const units = makeWorkbook(unitRefs, rows.map(function (row, index) {
      return unitMap(row.name, 'U' + (index + 1), 'Tenant ' + row.id, {});
    }));
    return transformToSchedule(
      await parseBuffer(bytes, 'breakdown-property.xlsx', 'property'),
      await parseBuffer(units, 'breakdown-units.xlsx', 'unit'),
      { breakdown: { mode: mode, customConfig: customConfig } }
    );
  }
  function groupOutline(model) {
    return model.scheduleRows.map(function (row) {
      if (row.kind === 'group') return 'group:' + row.group;
      if (row.kind === 'groupTotal') return 'total:' + row.values.property_reference;
      if (row.kind === 'property') return 'property:' + row.values.property_reference;
      if (row.kind === 'separator' || row.kind === 'grandTotal') return row.kind;
      return '';
    }).filter(Boolean).join('|');
  }

  const sectorBreakdown = await breakdownModel([
    { id: 'P1', name: 'Alpha', sector: 'Healthcare' },
    { id: 'P2', name: 'Beta', sector: 'Industrial' },
    { id: 'P3', name: 'Gamma', sector: ' healthcare ' },
    { id: 'P4', name: 'Delta', sector: '   ' },
  ], 'sector');
  assert(groupOutline(sectorBreakdown) === 'group:Healthcare|property:P1|property:P3|total:Healthcare TOTAL|separator|group:Industrial|property:P2|total:Industrial TOTAL|separator|group:Unclassified|property:P4|total:Unclassified TOTAL|separator|grandTotal', 'sector breakdown outline ' + groupOutline(sectorBreakdown));

  const regionBreakdown = await breakdownModel([
    { id: 'P1', name: 'Alpha', region: 'UK' },
    { id: 'P2', name: 'Beta', region: 'Ireland' },
    { id: 'P3', name: 'Gamma', region: ' uk ' },
    { id: 'P4', name: 'Delta', region: '' },
  ], 'region_country', [{ section: 'General', field: 'Region / Country' }]);
  assert(groupOutline(regionBreakdown) === 'group:UK|property:P1|property:P3|total:UK TOTAL|separator|group:Ireland|property:P2|total:Ireland TOTAL|separator|group:Unclassified|property:P4|total:Unclassified TOTAL|separator|grandTotal', 'region breakdown outline ' + groupOutline(regionBreakdown));

  const plainBreakdown = await breakdownModel([
    { id: 'P1', name: 'Alpha', sector: 'Healthcare' },
    { id: 'P2', name: 'Beta', sector: 'Industrial' },
    { id: 'P3', name: 'Gamma', sector: 'Offices' },
  ], 'none');
  assert(groupOutline(plainBreakdown) === 'property:P1|property:P2|property:P3|separator|grandTotal', 'no breakdown outline ' + groupOutline(plainBreakdown));
  assert(!plainBreakdown.scheduleRows.some(function (row) { return row.kind === 'group' || row.kind === 'groupTotal'; }), 'no breakdown has no group rows');

  const blankSectors = makeWorkbook(propertyRefs, [
    propertyMap('Blank A', ''),
    propertyMap('Blank B', '   '),
  ]);
  const blankParsed = await parseBuffer(blankSectors, 'blank-sectors.xlsx', 'property');
  setBreakdownMode('sector');
  const blankAssessment = assessBreakdown(blankParsed, 'sector');
  assert(blankAssessment.message === 'Sector is not populated. The schedule will be generated without group sections.', 'unpopulated sector note');
  assert(getBreakdownMode() === 'sector', 'unpopulated sector does not change the selection');
  const regionAssessment = assessBreakdown(blankParsed, 'region_country');
  assert(regionAssessment.message === 'Region / Country is not populated. The schedule will be generated without group sections.', 'unpopulated region note');

  const customBreakdown = await breakdownModel([
    { id: 'P1', name: 'Alpha House', sector: 'Healthcare' },
    { id: 'P2', name: 'Beta House', sector: 'Industrial' },
    { id: 'P3', name: 'Gamma House', sector: 'Offices' },
    { id: 'P4', name: 'Delta House', sector: 'Retail' },
    { id: 'P5', name: 'Echo House', sector: 'Healthcare' },
  ], 'custom', [], {
    groups: [{ id: 'core', name: 'Core' }, { id: 'value', name: 'Value Add' }],
    assignments: { p1: 'core', p3: 'core', p2: 'value', p5: 'value' },
  });
  assert(groupOutline(customBreakdown) === 'group:Core|property:P1|property:P3|total:Core TOTAL|separator|group:Value Add|property:P2|property:P5|total:Value Add TOTAL|separator|group:Unclassified|property:P4|total:Unclassified TOTAL|separator|grandTotal', 'custom breakdown outline ' + groupOutline(customBreakdown));

  setCustomConfig({
    groups: [{ id: 'core', name: 'Core' }, { id: 'value', name: 'Value Add' }],
    assignments: { p1: 'core', p2: 'value', p3: 'core' },
  });
  const replacement = makeWorkbook(propertyRefs, [
    propertyMap('Alpha House', 'Healthcare', { 'General|External ID': 'P1' }),
    propertyMap('Beta House', 'Industrial', { 'General|External ID': 'P2' }),
    propertyMap('Delta House', 'Retail', { 'General|External ID': 'P4' }),
  ]);
  reconcileCustomAssignments(await parseBuffer(replacement, 'replacement.xlsx', 'property'));
  const reconciled = getCustomConfig();
  assert(reconciled.assignments.p1 === 'core' && reconciled.assignments.p2 === 'value' && !reconciled.assignments.p3 && !reconciled.assignments.p4, 'custom assignments reconcile by external id ' + JSON.stringify(reconciled.assignments));
  setBreakdownMode('custom');
  const specBreakdown = breakdownSpecification();
  assert(specBreakdown.mode === 'custom' && !specBreakdown.assignments && !specBreakdown.groups, 'draft breakdown metadata excludes asset assignments');
  setBreakdownMode('sector');
  assert(breakdownSpecification().source.field === 'Sector', 'sector breakdown source field');
  setBreakdownMode('region_country');
  assert(breakdownSpecification().source.field === 'Region / Country', 'region breakdown source field');
  const groupedSheet = buildWorkbookFromModel(sectorBreakdown).Sheets['Tenancy Schedule'];
  assert(groupedSheet['!rows'][0].hpt === 40 && groupedSheet['!rows'][1].hpt === 8, 'breakdown header heights');
  function assertUngrouped(model, label) {
    assert(groupOutline(model).indexOf('group:') === -1 && groupOutline(model).indexOf('total:') === -1, label + ' has no group sections ' + groupOutline(model));
    assert(model.scheduleRows.some(function (row) { return row.kind === 'grandTotal'; }), label + ' keeps grand total');
  }
  const healthcareOnly = await breakdownModel([
    { id: 'P1', name: 'Alpha', sector: 'Healthcare' },
    { id: 'P2', name: 'Beta', sector: 'Healthcare' },
    { id: 'P3', name: 'Gamma', sector: ' healthcare ' },
    { id: 'P4', name: 'Delta', sector: 'HEALTHCARE' },
  ], 'sector');
  assertUngrouped(healthcareOnly, 'single sector');
  assert(groupOutline(healthcareOnly) === 'property:P1|property:P2|property:P3|property:P4|separator|grandTotal', 'single sector outline ' + groupOutline(healthcareOnly));
  const healthcareOnlyParsed = await parseBuffer(makeWorkbook(propertyRefs, [
    propertyMap('Alpha', 'Healthcare', { 'General|External ID': 'P1' }),
    propertyMap('Beta', 'Healthcare', { 'General|External ID': 'P2' }),
  ]), 'one-sector.xlsx', 'property');
  assert(assessBreakdown(healthcareOnlyParsed, 'sector').message === 'Only one Sector group is present. The schedule will be generated without group sections.', 'single sector note');
  assert(getBreakdownMode() === 'region_country', 'single sector note does not change the selected breakdown');

  const allBlankSector = await breakdownModel([
    { id: 'P1', name: 'Alpha', sector: '' },
    { id: 'P2', name: 'Beta', sector: 'Unclassified' },
    { id: 'P3', name: 'Gamma', sector: '   ' },
  ], 'sector');
  assertUngrouped(allBlankSector, 'all blank sector');

  const sectorAndBlank = await breakdownModel([
    { id: 'P1', name: 'Alpha', sector: 'Healthcare' },
    { id: 'P2', name: 'Beta', sector: 'Healthcare' },
    { id: 'P3', name: 'Gamma', sector: '' },
  ], 'sector');
  assert(groupOutline(sectorAndBlank) === 'group:Healthcare|property:P1|property:P2|total:Healthcare TOTAL|separator|group:Unclassified|property:P3|total:Unclassified TOTAL|separator|grandTotal', 'healthcare plus blank stays grouped ' + groupOutline(sectorAndBlank));

  const twoSectors = await breakdownModel([
    { id: 'P1', name: 'Alpha', sector: 'Healthcare' },
    { id: 'P2', name: 'Beta', sector: 'Industrial' },
  ], 'sector');
  assert(groupOutline(twoSectors) === 'group:Healthcare|property:P1|total:Healthcare TOTAL|separator|group:Industrial|property:P2|total:Industrial TOTAL|separator|grandTotal', 'two sectors stay grouped ' + groupOutline(twoSectors));

  const ukOnly = await breakdownModel([
    { id: 'P1', name: 'Alpha', region: 'UK' },
    { id: 'P2', name: 'Beta', region: ' uk ' },
    { id: 'P3', name: 'Gamma', region: 'UK' },
  ], 'region_country', [{ section: 'General', field: 'Region / Country' }]);
  assertUngrouped(ukOnly, 'single region');
  const regionRefs = propertyRefs.concat([{ section: 'General', field: 'Region / Country' }]);
  const ukOnlyParsed = await parseBuffer(makeWorkbook(regionRefs, [
    valuesRow(regionRefs, { 'General|Property Name': 'Alpha', 'General|External ID': 'P1', 'General|Sector': 'Healthcare', 'General|Region / Country': 'UK' }),
    valuesRow(regionRefs, { 'General|Property Name': 'Beta', 'General|External ID': 'P2', 'General|Sector': 'Healthcare', 'General|Region / Country': 'UK' }),
  ]), 'one-region.xlsx', 'property');
  assert(assessBreakdown(ukOnlyParsed, 'region_country').message === 'Only one Region / Country group is present. The schedule will be generated without group sections.', 'single region note');

  const twoRegions = await breakdownModel([
    { id: 'P1', name: 'Alpha', region: 'UK' },
    { id: 'P2', name: 'Beta', region: 'Ireland' },
    { id: 'P3', name: 'Gamma', region: 'UK' },
  ], 'region_country', [{ section: 'General', field: 'Region / Country' }]);
  assert(groupOutline(twoRegions) === 'group:UK|property:P1|property:P3|total:UK TOTAL|separator|group:Ireland|property:P2|total:Ireland TOTAL|separator|grandTotal', 'two regions stay grouped ' + groupOutline(twoRegions));

  const oneCustom = await breakdownModel([
    { id: 'P1', name: 'Alpha', sector: 'Healthcare' },
    { id: 'P2', name: 'Beta', sector: 'Industrial' },
    { id: 'P3', name: 'Gamma', sector: 'Offices' },
  ], 'custom', [], {
    groups: [{ id: 'core', name: 'Core' }],
    assignments: { p1: 'core', p2: 'core', p3: 'core' },
  });
  assertUngrouped(oneCustom, 'single custom group');

  const unassignedCustom = await breakdownModel([
    { id: 'P1', name: 'Alpha', sector: 'Healthcare' },
    { id: 'P2', name: 'Beta', sector: 'Industrial' },
  ], 'custom', [], {
    groups: [{ id: 'core', name: 'Core' }],
    assignments: {},
  });
  assertUngrouped(unassignedCustom, 'unassigned custom');

  const twoCustom = await breakdownModel([
    { id: 'P1', name: 'Alpha', sector: 'Healthcare' },
    { id: 'P2', name: 'Beta', sector: 'Industrial' },
    { id: 'P3', name: 'Gamma', sector: 'Offices' },
  ], 'custom', [], {
    groups: [{ id: 'core', name: 'Core' }, { id: 'value', name: 'Value Add' }],
    assignments: { p1: 'core', p2: 'value', p3: 'core' },
  });
  assert(groupOutline(twoCustom) === 'group:Core|property:P1|property:P3|total:Core TOTAL|separator|group:Value Add|property:P2|total:Value Add TOTAL|separator|grandTotal', 'two custom groups stay grouped ' + groupOutline(twoCustom));
  assert(getBreakdownMode() === 'region_country', 'generation does not change the selected breakdown');

  sectorBreakdown.scheduleRows.forEach(function (row, index) {
    const height = groupedSheet['!rows'][index + 2].hpt;
    if (row.kind === 'separator') assert(height === 8, 'breakdown separator height');
    else assert(height === 24, row.kind + ' breakdown height ' + height);
  });
  const { buildPortfolio } = await vite.ssrLoadModule('/src/model/portfolio.js');
  const {
    AM_DEFAULT_HORIZON,
    addCalendarMonths,
    assetQueryGroupOptions,
    canRunAssetQueries,
    deriveAssetManagementView,
    findingsForRegister,
    runAssetManagementReview,
  } = await vite.ssrLoadModule('/src/logic/assetQueries.js');
  const { readFileSync: readAmSource } = await import('node:fs');
  const amSource = readAmSource(resolve(root, 'src/logic/assetQueries.js'), 'utf8') + '\n' + readAmSource(resolve(root, 'src/ui/assetQueries.js'), 'utf8');
  assert(!/\bfetch\s*\(/.test(amSource) && amSource.indexOf('localStorage') === -1 && !/api\.openai|generativelanguage|anthropic/i.test(amSource), 'asset queries stay in the browser');
  assert(AM_DEFAULT_HORIZON === 36, 'event horizon defaults to 36 months');
  assert(amSource.indexOf('am-status') === -1 && amSource.indexOf('data-am-filter="status"') === -1, 'status filter is removed');
  assert(amSource.indexOf('Lease Event Detail') !== -1 && amSource.indexOf('Query detail') === -1 && amSource.indexOf('Potential AM query') === -1 && amSource.indexOf('Observation') === -1, 'drawer is lease event detail without generated wording');
  assert(!/Please (confirm|provide|discuss)/i.test(amSource) && amSource.indexOf('suggestedQuery') === -1 && amSource.indexOf('High Priority') === -1 && amSource.indexOf('AM_PRIORITY') === -1, 'no query text or priority ranking');
  assert(canRunAssetQueries(null, null) === false && canRunAssetQueries({}, null) === false && canRunAssetQueries(null, {}) === false && canRunAssetQueries({}, {}) === true, 'asset queries require both current files');
  assert(assetQueryGroupOptions({ effective: false, groups: [{ id: 'a', label: 'Healthcare' }] }).length === 0, 'single group hides the group filter');
  assert(assetQueryGroupOptions({ effective: true, groups: [{ id: 'healthcare', label: 'Healthcare' }, { id: 'industrial', label: 'Industrial' }] }).map(function (group) { return group.label; }).join('|') === 'Healthcare|Industrial', 'multiple groups are offered');

  const amValuation = new Date(2026, 8, 30);
  function amProperty(id, name, units) {
    return { standardValues: { property_reference: id, address: name, valuation: amValuation }, units: units };
  }
  function amUnit(name, tenant, values) {
    return { standardValues: Object.assign({ unit: name, tenant_name: tenant }, values) };
  }
  const amAlpha = amProperty('P1', 'Alpha House', [
    amUnit('A', 'Tenant A', { review_date: new Date(2026, 11, 31), contracted_rent_pa: 1000, deemed_rent_psf: 900, market_rent_pa: 1100, expiry_date: new Date(2040, 0, 1) }),
    amUnit('B', 'Tenant B', { break_date: new Date(2026, 5, 30), contracted_rent_pa: 800, deemed_rent_psf: 750, market_rent_pa: 820, rent_free_month: 6, expiry_date: new Date(2040, 0, 1) }),
    amUnit('C', 'Tenant C', { expiry_date: new Date(2027, 7, 31), contracted_rent_pa: 0, rent_free_month: 3, market_rent_pa: 400 }),
    amUnit('D', 'Tenant D', { expiry_date: new Date(2029, 11, 31) }),
  ]);
  const amBeta = amProperty('P2', 'Beta House', [
    amUnit('E', 'Tenant E', { break_date: new Date(2026, 9, 15), expiry_date: new Date(2040, 0, 1) }),
    amUnit('F', 'Tenant F', { review_date: new Date(2027, 2, 31), expiry_date: new Date(2040, 0, 1) }),
    amUnit('G', 'Tenant G', { expiry_date: new Date(2027, 4, 1) }),
    amUnit('H', 'Tenant H', { expiry_date: new Date(2027, 5, 1) }),
  ]);
  const amReview = runAssetManagementReview({
    properties: [amAlpha, amBeta],
    horizonMonths: 12,
    groups: [
      { id: 'healthcare', label: 'Healthcare', properties: [amAlpha] },
      { id: 'industrial', label: 'Industrial', properties: [amBeta] },
    ],
  });
  function titled(review, title) {
    return review.findings.filter(function (finding) { return finding.title === title; });
  }
  const upcomingReview = titled(amReview, 'Upcoming Rent Review').filter(function (finding) { return finding.unitName === 'A'; });
  assert(upcomingReview.length === 1 && upcomingReview[0].status === 'upcoming' && !upcomingReview[0].priority && upcomingReview[0].timing === '3 months after the valuation date', 'December review stays an upcoming rent review ' + (upcomingReview[0] && upcomingReview[0].timing));
  assert(upcomingReview[0].contractedRent === 1000 && upcomingReview[0].currentRent === 900 && upcomingReview[0].marketRent === 1100 && upcomingReview[0].reviewedRent === null && !upcomingReview[0].observation && !upcomingReview[0].suggestedQuery, 'rent review keeps factual lease amounts only');
  assert(upcomingReview[0].source === 'Unit / TS → Variable → Next Review', 'review source');
  const historicBreak = titled(amReview, 'Historic Break');
  assert(historicBreak.length === 1 && historicBreak[0].status === 'historic' && !historicBreak[0].priority && historicBreak[0].rentFreeMonths === 6 && historicBreak[0].breakVoidMonths === null, 'historic break stays a pre-valuation event with rent free and no break void');
  const upcomingExpiry = titled(amReview, 'Upcoming Lease Expiry').filter(function (finding) { return finding.unitName === 'C'; });
  assert(upcomingExpiry.length === 1 && upcomingExpiry[0].status === 'upcoming' && !upcomingExpiry[0].priority && upcomingExpiry[0].contractedRent === 0 && upcomingExpiry[0].currentRent === null && upcomingExpiry[0].rentFreeMonths === 3 && upcomingExpiry[0].expiryVoidMonths === null, 'August 2027 expiry stays an upcoming event and keeps a genuine zero rent');
  assert(!amReview.findings.some(function (finding) { return finding.unitName === 'D'; }), 'December 2029 expiry is outside 12 and 36 months');
  const exactHigh = runAssetManagementReview({
    properties: [amProperty('P3', 'Gamma', [amUnit('Z', 'Tenant Z', { review_date: addCalendarMonths(amValuation, 3) })])],
    horizonMonths: 12,
  });
  assert(exactHigh.findings.length === 1 && exactHigh.findings[0].status === 'upcoming' && !exactHigh.findings[0].priority, 'review on the former three-month boundary stays an upcoming event');
  const wider = runAssetManagementReview({
    properties: [amProperty('P1', 'Alpha House', [amUnit('D', 'Tenant D', { expiry_date: new Date(2029, 2, 31) })])],
    horizonMonths: 36,
  });
  assert(wider.findings.length === 1 && wider.findings[0].title === 'Upcoming Lease Expiry', '36 month horizon includes March 2029');
  const narrow = runAssetManagementReview({
    properties: [amProperty('P1', 'Alpha House', [amUnit('D', 'Tenant D', { expiry_date: new Date(2029, 2, 31) })])],
    horizonMonths: 12,
  });
  assert(narrow.findings.length === 0, '12 month horizon excludes March 2029');
  const horizonScope = runAssetManagementReview({
    properties: [amProperty('P9', 'Horizon House', [
      amUnit('Old', 'Tenant Old', { expiry_date: new Date(2019, 0, 15), contracted_rent_pa: 10 }),
      amUnit('Soon', 'Tenant Soon', { expiry_date: addCalendarMonths(amValuation, 5) }),
      amUnit('Later', 'Tenant Later', { expiry_date: addCalendarMonths(amValuation, 8) }),
      amUnit('Far', 'Tenant Far', { expiry_date: addCalendarMonths(amValuation, 40) }),
    ])],
    horizonMonths: 6,
  });
  assert(horizonScope.findings.some(function (finding) { return finding.unitName === 'Old' && finding.status === 'historic'; }), 'a 6 month horizon still includes pre-valuation events');
  assert(horizonScope.findings.some(function (finding) { return finding.unitName === 'Soon' && finding.status === 'upcoming'; }) && !horizonScope.findings.some(function (finding) { return finding.unitName === 'Later' || finding.unitName === 'Far'; }), 'event horizon limits future events only');
  const defaultScope = runAssetManagementReview({
    properties: [amProperty('P4', 'Delta House', [
      amUnit('Old', 'Tenant Old', { break_date: new Date(2019, 0, 1) }),
      amUnit('Mid', 'Tenant Mid', { expiry_date: addCalendarMonths(amValuation, 30) }),
      amUnit('Far', 'Tenant Far', { expiry_date: addCalendarMonths(amValuation, 40) }),
    ])],
  });
  assert(defaultScope.horizonMonths === 36 && defaultScope.findings.some(function (finding) { return finding.unitName === 'Old' && finding.status === 'historic'; }) && defaultScope.findings.some(function (finding) { return finding.unitName === 'Mid'; }) && !defaultScope.findings.some(function (finding) { return finding.unitName === 'Far'; }), 'the default horizon is 36 months and still keeps historic events');
  const statusIgnored = deriveAssetManagementView(amReview, { status: 'historic' });
  assert(statusIgnored.summary.historic > 0 && statusIgnored.summary.upcoming > 0, 'historic and upcoming events stay together without a status filter');
  const healthcareQueries = deriveAssetManagementView(amReview, { groupId: 'healthcare' });
  assert(healthcareQueries.findings.every(function (finding) { return finding.groupLabel === 'Healthcare'; }) && healthcareQueries.summary.propertiesReviewed === 1, 'group filter limits the dashboard');
  const marchBreaks = findingsForRegister(deriveAssetManagementView(amReview, {}).findings, { eventType: 'break', monthKey: '2026-10' });
  assert(marchBreaks.length === 1 && marchBreaks[0].unitName === 'E', 'chart focus keeps October breaks');
  const attention = deriveAssetManagementView(amReview, {}).propertyAttention;
  assert(attention[0].propertyId === 'P2' && attention[0].total > attention[1].total && attention[1].review > attention[0].review, 'attention ranks by event count, then events requiring review ' + attention.map(function (item) { return item.propertyId + ':' + item.review + '/' + item.total; }).join(','));
  assert(amReview.findings.filter(function (finding) { return finding.unitId.indexOf(':A:') !== -1 && finding.ruleId === 'rent_review'; }).length === 1, 'one finding per unit event');

  const amPropertyBytes = makeWorkbook(propertyRefs, [propertyMap('Alpha', 'Healthcare', { 'General|External ID': 'P1' })]);
  const amUnitBytes = makeWorkbook(unitRefs, [
    valuesRow(unitRefs, { 'General|Property Name': 'Alpha', 'General|Suite': 'A', 'General|Tenant Name': 'Tenant A', 'General|Lease Expiry': new Date(2040, 0, 1), 'Variable|Next Review': new Date(2026, 11, 31), 'General|Contracted Rent': 2500, 'Variable|Current Rent': 1800, 'Variable|Rental Value (ERV)': 2100, 'Variable|Free Rent (Months)': 3 }),
  ]);
  const amPortfolio = buildPortfolio(
    await parseBuffer(amPropertyBytes, 'am-property.xlsx', 'property'),
    await parseBuffer(amUnitBytes, 'am-units.xlsx', 'unit')
  );
  const amParsed = runAssetManagementReview({ properties: amPortfolio.properties, horizonMonths: 12 });
  const parsedReview = amParsed.findings.filter(function (finding) { return finding.title === 'Upcoming Rent Review'; })[0];
  assert(parsedReview && parsedReview.contractedRent === 2500 && parsedReview.currentRent === 1800 && parsedReview.marketRent === 2100 && parsedReview.rentFreeMonths === 3 && parsedReview.reviewedRent === null && parsedReview.valuationLabel === '30/09/2026', 'parsed current files use the property valuation date and canonical rent fields ' + amParsed.findings.map(function (finding) { return finding.title; }).join(','));

  const clientModules = {
    workbook: await vite.ssrLoadModule('/src/clientCompare/workbook.js'),
    fields: await vite.ssrLoadModule('/src/clientCompare/fields.js'),
    mirror: await vite.ssrLoadModule('/src/clientCompare/mirror.js'),
    values: await vite.ssrLoadModule('/src/clientCompare/values.js'),
    extract: await vite.ssrLoadModule('/src/clientCompare/extract.js'),
    engine: await vite.ssrLoadModule('/src/clientCompare/engine.js'),
    ae: await vite.ssrLoadModule('/src/clientCompare/aeAdapter.js'),
    exporter: await vite.ssrLoadModule('/src/clientCompare/exportWorkbook.js'),
  };
  const clientSource = readdirSync(resolve(root, 'src/clientCompare')).map(function (name) {
    return readFileSync(resolve(root, 'src/clientCompare', name), 'utf8');
  }).join('\n');
  assert(!/\bfetch\s*\(/.test(clientSource) && clientSource.indexOf('localStorage') === -1 && clientSource.indexOf('indexedDB') === -1, 'client comparison stays in the browser');
  assert(clientModules.ae.AE_STANDARD_SOURCES.review_date.section === 'Variable' && clientModules.ae.AE_STANDARD_SOURCES.review_date.field === 'Next Review', 'AE review date uses Variable Next Review');
  assert(clientModules.ae.AE_STANDARD_SOURCES.lease_end.field === 'Lease Expiry' && clientModules.ae.AE_STANDARD_SOURCES.contracted_rent.section === 'General', 'AE lease end and contracted rent use the canonical sources');
  assert(clientModules.ae.AE_STANDARD_SOURCES.property_id.field === 'External ID' && clientModules.ae.AE_STANDARD_SOURCES.unit_id.field === 'Suite', 'AE identifiers use External ID and Suite');

  function clientBook(sheets) {
    const book = XLSX.utils.book_new();
    Object.keys(sheets).forEach(function (name) {
      XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(sheets[name], { cellDates: true }), name);
    });
    return XLSX.write(book, { type: 'array', bookType: 'xlsx', cellDates: true });
  }
  const currentGrid = [
    ['Property ID', 'Unit ID', 'Description', 'Area', 'Occupier', 'Start', 'End', 'Passing Rent'],
    ['A', '001', 'Office', 100, 'Tenant Limited', '01/01/2024', '30/09/2026', '£125,000'],
    ['B', '001', 'Store', 50, 'Other Tenant', '01/01/2024', '31/12/2028', 80000],
  ];
  const previousGrid = [
    ['Notes', 'Property ID', 'Unit ID', 'Description', 'Area', 'Occupier', 'Start', 'End', 'Void', 'Passing Rent'],
    ['', 'A', '001', 'Office', 100, 'TENANT LIMITED ', '2024-01-01', '30/09/2026', 0, 125000],
    ['', 'B', '001', 'Store', 50, 'Other Tenant', '01/01/2024', '31/12/2028', 0, 80000],
  ];
  const currentModel = clientModules.workbook.readClientWorkbook(clientBook({
    Summary: [['Portfolio'], ['Not the schedule']],
    'Tenancy Schedule': currentGrid,
    Notes: [['Comment']],
  }), 'current.xlsx');
  assert(clientModules.workbook.suggestSheetName(currentModel.sheetNames) === 'Tenancy Schedule', 'the tenancy worksheet is suggested when several sheets exist');
  assert(clientModules.workbook.suggestSheetName(['Only sheet']) === 'Only sheet', 'a workbook with one worksheet selects it');
  assert(clientModules.workbook.suggestSheetName(['Summary', 'Notes']) === '', 'several worksheets without one clear schedule stay unselected');
  assert(clientSource.indexOf('Select a worksheet to enable column mapping.') !== -1, 'an unselected worksheet explains why column mapping is unavailable');
  assert(clientSource.indexOf('Ready for column mapping') !== -1, 'a processed worksheet shows that column mapping is available');
  assert(clientSource.indexOf('Select a worksheet first.') !== -1, 'disabled mapping controls explain that a worksheet is required');
  const introModel = clientModules.workbook.readClientWorkbook(clientBook({
    Schedule: [
      ['Client portfolio'],
      ['Valuation date 30 September 2026'],
      [],
      ['Property ID', 'Unit ID', 'Tenant Name', 'Lease End'],
      ['A', '001', 'Tenant A', '31/12/2029'],
    ],
  }), 'intro.xlsx');
  const introSheet = clientModules.workbook.getSheetMatrix(introModel, 'Schedule');
  assert(clientModules.workbook.suggestHeader(introSheet).headerRow === 3, 'introductory rows are not treated as the header');
  const currentSheet = clientModules.workbook.getSheetMatrix(currentModel, 'Tenancy Schedule');
  const previousModel = clientModules.workbook.readClientWorkbook(clientBook({ Data: previousGrid }), 'previous.xlsx');
  const previousSheet = clientModules.workbook.getSheetMatrix(previousModel, 'Data');
  const currentColumns = clientModules.workbook.columnCatalogue(currentSheet, 0, null);
  const previousColumns = clientModules.workbook.columnCatalogue(previousSheet, 0, null);
  const clientFields = clientModules.fields.defaultComparisonFields();
  function bind(list, id, columns, heading) {
    const column = columns.filter(function (item) { return item.normalizedPrimary === heading; })[0];
    const field = list.filter(function (item) { return item.id === id; })[0];
    field.currentMapping = clientModules.fields.mappingFromColumn(column, 'manual', 'Tenancy Schedule', 0);
  }
  bind(clientFields, 'property_id', currentColumns, 'property id');
  bind(clientFields, 'unit_id', currentColumns, 'unit id');
  bind(clientFields, 'tenant_name', currentColumns, 'occupier');
  bind(clientFields, 'lease_end', currentColumns, 'end');
  bind(clientFields, 'contracted_rent', currentColumns, 'passing rent');
  clientModules.mirror.applyMirror(clientFields, previousColumns, 'Data', 0, { force: false });
  const mirroredRent = clientFields.filter(function (field) { return field.id === 'contracted_rent'; })[0].previousMapping;
  const mirroredTenant = clientFields.filter(function (field) { return field.id === 'tenant_name'; })[0].previousMapping;
  assert(mirroredTenant.columnLetter === 'F' && mirroredTenant.rawHeader === 'Occupier' && mirroredTenant.origin === 'mirrored', 'tenant mapping follows the heading, not the column letter');
  assert(mirroredRent.columnLetter === 'J' && mirroredRent.origin === 'mirrored', 'rent mapping follows Passing Rent to its new column');
  const override = clientModules.fields.mappingFromColumn(previousColumns[6], 'manual', 'Data', 0);
  clientFields.filter(function (field) { return field.id === 'tenant_name'; })[0].previousMapping = override;
  bind(clientFields, 'tenant_name', currentColumns, 'description');
  clientModules.mirror.applyMirror(clientFields, previousColumns, 'Data', 0, { force: false });
  assert(clientFields.filter(function (field) { return field.id === 'tenant_name'; })[0].previousMapping.columnLetter === override.columnLetter && clientFields.filter(function (field) { return field.id === 'tenant_name'; })[0].previousMapping.origin === 'manual', 'a manual previous mapping is not overwritten');
  const moved = clientModules.workbook.retargetMapping({
    columnIndex: 5, columnLetter: 'F', normalizedHeader: 'lease expiry', rawHeader: 'Lease Expiry', origin: 'manual',
  }, [{ columnIndex: 5, columnLetter: 'F', rawHeader: 'Market Rent', normalizedHeader: 'market rent', normalizedPrimary: 'market rent', secondaryHeader: '' }], 'Notes', 0);
  assert(moved.columnIndex == null && moved.confirm === true, 'a worksheet change does not keep a physical column whose heading changed');
  const keptManual = clientModules.workbook.retargetMapping({
    columnIndex: 0, columnLetter: 'A', normalizedHeader: 'property id', rawHeader: 'Property ID', origin: 'manual', sheetName: 'Old',
  }, [{ columnIndex: 3, columnLetter: 'D', rawHeader: 'Property ID', normalizedHeader: 'property id', normalizedPrimary: 'property id', secondaryHeader: '' }], 'Schedule', 0);
  assert(keptManual.columnIndex === 3 && keptManual.origin === 'manual' && keptManual.sheetName === 'Schedule', 'a worksheet change keeps a manual mapping when the heading still exists');
  const parked = clientModules.workbook.retargetMapping({
    columnIndex: 0, columnLetter: 'A', normalizedHeader: 'property id', rawHeader: 'Property ID', origin: 'manual',
  }, [{ columnIndex: 1, columnLetter: 'B', rawHeader: 'Other', normalizedHeader: 'other', normalizedPrimary: 'other', secondaryHeader: '' }], 'Notes', 0);
  assert(parked.columnIndex == null && parked.confirm === true && parked.normalizedHeader === 'property id', 'an unresolved mapping keeps its heading for the next worksheet');
  const restored = clientModules.workbook.retargetMapping(parked, [{ columnIndex: 2, columnLetter: 'C', rawHeader: 'Property ID', normalizedHeader: 'property id', normalizedPrimary: 'property id', secondaryHeader: '' }], 'Schedule', 0);
  assert(restored.columnIndex === 2 && restored.origin === 'manual' && restored.confirm === false, 'selecting a worksheet restores a mapping by its heading');
  const activeSource = { sheetReady: true, sheetName: 'Data', workbookId: 3, model: { sheetNames: ['Data', 'Notes'] } };
  const activeMapping = Object.assign(clientModules.fields.mappingFromColumn({ columnIndex: 0, columnLetter: 'A', rawHeader: 'Property ID', normalizedHeader: 'property id' }, 'manual', 'Data', 0), { workbookId: 3 });
  assert(clientModules.fields.clientMappingActive(activeMapping, activeSource), 'a mapping counts when it belongs to the selected worksheet and workbook');
  assert(clientModules.fields.clientMappingActive(Object.assign({}, activeMapping, { columnIndex: 0 }), activeSource), 'column A remains a valid mapping');
  assert(!clientModules.fields.clientMappingActive(activeMapping, Object.assign({}, activeSource, { sheetReady: false, sheetName: '' })), 'a mapping does not count before a worksheet is selected');
  assert(!clientModules.fields.clientMappingActive(activeMapping, Object.assign({}, activeSource, { workbookId: 4 })), 'a mapping from a replaced workbook does not count');
  assert(!clientModules.fields.clientMappingActive(activeMapping, Object.assign({}, activeSource, { sheetName: 'Notes' })), 'a mapping from another worksheet does not count');
  assert(!clientModules.fields.worksheetReady(Object.assign({}, activeSource, { sheetReady: false })), 'worksheet readiness requires the sheet to be loaded');

  function valueOf(raw, type, display) {
    return clientModules.values.interpretValue(raw, type, display == null ? raw : display);
  }
  assert(clientModules.values.differenceBetween(valueOf('Tenant Limited', 'text'), valueOf('TENANT LIMITED ', 'text'), 'text') === null, 'text comparison ignores case and outer space');
  assert(clientModules.values.differenceBetween(valueOf('£125,000', 'currency', '£125,000'), valueOf(125000, 'currency', 125000), 'currency') === null, 'currency formats compare as the same amount');
  assert(clientModules.values.differenceBetween(valueOf('30/09/2026', 'date'), valueOf(new Date(Date.UTC(2026, 8, 30)), 'date', ''), 'date') === null, 'UK and UTC dates compare equal');
  const localAugust = clientModules.values.parseDateValue(new Date(2022, 7, 1), '01/08/2022');
  assert(localAugust && localAugust.toISOString() === '2022-08-01T00:00:00.000Z', 'an Excel local date of 1 August 2022 is not shifted to 31 July');
  const augustSerial = clientModules.values.excelDateSerial(localAugust);
  const taw = clientModules.values.interpretValue('TAW', 'date', 'TAW');
  const tawAgain = clientModules.values.interpretValue('TAW', 'date', 'TAW');
  const otherText = clientModules.values.interpretValue('TBD', 'date', 'TBD');
  assert(clientModules.values.differenceBetween(taw, tawAgain, 'date') === null, 'identical TAW text is not reported as a date difference');
  assert(clientModules.values.differenceBetween(taw, otherText, 'date').kind === 'invalid', 'different non-date contractual text remains a difference');
  assert(clientModules.values.differenceBetween(taw, clientModules.values.interpretValue('', 'date', ''), 'date'), 'TAW is not treated as a blank date');
  assert(clientModules.values.differenceBetween(valueOf(null, 'currency', ''), valueOf(0, 'currency', 0), 'currency').kind === 'value', 'a blank amount is not treated as zero');
  assert(clientModules.values.compositeKey('A', '001') !== clientModules.values.compositeKey('B', '001'), 'the same unit id in two properties stays distinct');

  function recordsFrom(model, sheetName, fields, side) {
    const matrix = clientModules.workbook.getSheetMatrix(model, sheetName);
    const view = fields.map(function (field) {
      return { id: field.id, type: field.type === 'identifier' ? 'identifier' : field.type, role: field.role, mapping: field[side] };
    });
    return clientModules.extract.extractClientRecords(matrix, { sheetName: sheetName, firstDataRow: 1, lastDataRow: null, carryProperty: false }, view);
  }
  bind(clientFields, 'tenant_name', currentColumns, 'occupier');
  clientModules.mirror.applyMirror(clientFields, previousColumns, 'Data', 0, { force: true });
  const clientCompared = clientModules.engine.compareRecords(
    recordsFrom(currentModel, 'Tenancy Schedule', clientFields, 'currentMapping').records,
    recordsFrom(previousModel, 'Data', clientFields, 'previousMapping').records,
    clientFields.filter(function (field) { return field.role !== 'identifier' && field.currentMapping.columnIndex != null && field.previousMapping.columnIndex != null; }),
    'previous'
  );
  const propertyA = clientCompared.rows.filter(function (row) { return row.propertyId === 'A' && row.unitId === '001' && row.status !== 'missing'; });
  assert(propertyA.length === 1 && propertyA[0].status === 'unchanged', 'equivalent tenant, date and rent values are unchanged ' + propertyA.map(function (row) { return row.status; }).join(','));
  const duplicateCurrent = recordsFrom(currentModel, 'Tenancy Schedule', clientFields, 'currentMapping').records.slice();
  duplicateCurrent.push(Object.assign({}, duplicateCurrent[0], { sourceRow: 9 }));
  const ambiguous = clientModules.engine.compareRecords(duplicateCurrent, recordsFrom(previousModel, 'Data', clientFields, 'previousMapping').records, [], 'previous');
  assert(ambiguous.rows.filter(function (row) { return row.key === duplicateCurrent[0].key; }).every(function (row) { return row.status === 'ambiguous'; }), 'duplicate composite keys are ambiguous on both sides');

  const aePropertyBytes = makeWorkbook(propertyRefs, [propertyMap('Alpha', 'Offices', { 'General|External ID': 'P1' })]);
  const aeUnitBytes = makeWorkbook(unitRefs, [unitMap('Alpha', 'U1', 'Tenant A', { 'General|Lease Expiry': new Date(2029, 11, 31), 'General|Contracted Rent': 1000, 'Variable|Next Review': new Date(2027, 0, 1) })]);
  const aePropertyParsed = await parseBuffer(aePropertyBytes, 'ae-property.xlsx', 'property');
  const aeUnitParsed = await parseBuffer(aeUnitBytes, 'ae-unit.xlsx', 'unit');
  const aeFields = clientModules.fields.defaultComparisonFields();
  clientModules.ae.applyAeDefaults(aeFields, aePropertyParsed, aeUnitParsed);
  assert(aeFields.filter(function (field) { return field.id === 'review_date'; })[0].aeMapping.section === 'Variable', 'AE review mapping is populated from the parsed unit file');
  const aeRecords = clientModules.ae.buildAeRecords(aePropertyParsed, aeUnitParsed, aeFields);
  assert(aeRecords.records.some(function (record) { return record.propertyId === 'P1' && record.unitId === 'U1' && record.values.contracted_rent.comparable === 1000; }), 'AE records use the property external id and unit suite');
  const clientWorkbook = clientModules.exporter.buildComparisonWorkbook(clientCompared, { fields: clientFields, currentSheet: 'Tenancy Schedule', previousSheet: 'Data' });
  assert(clientWorkbook.SheetNames.length === 2 && clientWorkbook.SheetNames[0] === 'TS Comparison' && clientWorkbook.SheetNames[1] === 'Change Summary', 'client comparison export contains only TS Comparison and Change Summary');

  function fillOf(cell) {
    return cell && cell.s && cell.s.fill && cell.s.fill.fgColor && cell.s.fill.fgColor.rgb;
  }
  function fontOf(cell) {
    return (cell && cell.s && cell.s.font) || {};
  }
  function interpreted(raw, type, display) {
    return clientModules.values.interpretValue(raw, type, display == null ? raw : display);
  }
  function record(propertyId, unitId, values) {
    return { propertyId: propertyId, unitId: unitId, values: values };
  }
  const tenantA = interpreted('Tenant A', 'text', 'Tenant A');
  const tenantB = interpreted('Tenant B', 'text', 'Tenant B');
  const end2028 = interpreted('31/12/2028', 'date', '31/12/2028');
  const end2030 = interpreted('31/12/2030', 'date', '31/12/2030');
  const rent100 = interpreted(100000, 'currency', '£100,000');
  const rent125 = interpreted(125000, 'currency', '£125,000');
  const selectedFields = [
    { id: 'tenant_name', label: 'Tenant Name', type: 'text', role: 'compare' },
    { id: 'lease_end', label: 'Lease End', type: 'date', role: 'compare' },
    { id: 'contracted_rent', label: 'Contracted Rent', type: 'currency', role: 'compare' },
  ];
  const sameTenant = interpreted('Tenant A', 'text', 'Tenant A');
  const exportResult = {
    mode: 'previous',
    fields: selectedFields,
    rows: [
      {
        status: 'changed', propertyId: '001', unitId: '011 A',
        differences: [
          { fieldId: 'tenant_name', label: 'Tenant Name' },
          { fieldId: 'lease_end', label: 'Lease End' },
          { fieldId: 'contracted_rent', label: 'Contracted Rent' },
        ],
        left: record('001', '011 A', { tenant_name: tenantB, lease_end: end2030, contracted_rent: rent125 }),
        right: record('001', '011 A', { tenant_name: tenantA, lease_end: end2028, contracted_rent: rent100 }),
      },
      {
        status: 'unchanged', propertyId: '010', unitId: '002',
        differences: [],
        left: record('010', '002', { tenant_name: sameTenant, lease_end: end2030, contracted_rent: rent100 }),
        right: record('010', '002', { tenant_name: sameTenant, lease_end: end2030, contracted_rent: rent100 }),
      },
      {
        status: 'currentOnly', propertyId: '020', unitId: '003', differences: [],
        left: record('020', '003', { tenant_name: tenantB, lease_end: end2030, contracted_rent: rent125 }),
        right: null,
      },
      {
        status: 'comparisonOnly', propertyId: '030', unitId: '004', differences: [],
        left: null,
        right: record('030', '004', { tenant_name: tenantA, lease_end: end2028, contracted_rent: rent100 }),
      },
      {
        status: 'ambiguous', propertyId: '040', unitId: '001', differences: [],
        left: record('040', '001', { tenant_name: tenantA, lease_end: taw, contracted_rent: rent100 }),
        right: null,
      },
      {
        status: 'ambiguous', propertyId: '040', unitId: '001', differences: [],
        left: null,
        right: record('040', '001', { tenant_name: tenantB, lease_end: tawAgain, contracted_rent: rent125 }),
      },
      {
        status: 'missing', propertyId: '050', unitId: '', missingReason: 'Unit ID is blank', differences: [],
        left: { propertyId: '005', unitId: '', values: {} },
        right: null,
      },
    ],
  };
  const styledBook = clientModules.exporter.buildComparisonWorkbook(exportResult);
  const comparison = styledBook.Sheets['TS Comparison'];
  const summarySheet = styledBook.Sheets['Change Summary'];
  const headers = ['A1', 'B1', 'C1', 'D1', 'E1', 'F1', 'G1', 'H1'].map(function (addr) { return comparison[addr] && comparison[addr].v; });
  assert(headers.join('|') === 'Status|Property|Unit|Version|Changes|Tenant Name|Lease End|Contracted Rent', 'dynamic fields follow the selected comparison order ' + headers.join('|'));
  assert(comparison['A2'].v === 'CHANGED' && comparison['D2'].v === 'CURRENT' && comparison['E2'].v === 'Tenant Name; Lease End; Contracted Rent', 'the current row carries uppercase status and semicolon-separated changes');
  assert(comparison['A3'].v === '' && comparison['E3'].v === '' && comparison['B3'].v === '001' && comparison['D3'].v === 'PREVIOUS', 'the previous row repeats the identifiers and leaves status and changes blank');
  assert(fillOf(comparison['A2']) === 'F7F9FC' && fontOf(comparison['A2']).name === 'Calibri' && fontOf(comparison['A2']).sz === 10 && fontOf(comparison['A2']).bold === true, 'current rows are bold Calibri 10 on #F7F9FC');
  assert(fillOf(comparison['A3']) === 'FFFFFF' && fontOf(comparison['A3']).bold === false && fontOf(comparison['A3']).sz === 10, 'previous rows are regular Calibri 10 on white');
  assert(fillOf(comparison['F2']) === 'FFF3BF' && fillOf(comparison['F3']) === 'FFF3BF' && fillOf(comparison['G2']) === 'FFF3BF' && fillOf(comparison['G3']) === 'FFF3BF' && fillOf(comparison['H2']) === 'FFF3BF' && fillOf(comparison['H3']) === 'FFF3BF', 'changed cells are highlighted on both versions');
  assert(fillOf(comparison['A1']) === '002060' && fontOf(comparison['A1']).color.rgb === 'FFFFFF' && fontOf(comparison['A1']).name === 'Calibri' && fontOf(comparison['A1']).sz === 11 && fontOf(comparison['A1']).bold === true && comparison['A1'].s.alignment.wrapText === true, 'comparison headers use #002060 and bold white Calibri 11');
  assert(!fontOf(comparison['H2']).color && !fontOf(comparison['H3']).color, 'changed values do not use red or green font colours');
  assert(comparison['H2'].t === 'n' && comparison['H2'].v === 125000 && comparison['H2'].z === '\u00a3#,##0;-\u00a3#,##0', 'contracted rent is a number with the annual currency format');
  assert(comparison['G2'].t === 'n' && comparison['G2'].z === 'dd/mm/yyyy' && comparison['G2'].v === clientModules.values.excelDateSerial(new Date(end2030.comparable)), 'lease end is an Excel date serial for the same calendar day');
  assert(comparison['B2'].t === 's' && comparison['B2'].v === '001' && comparison['C2'].v === '011 A', 'identifiers stay text, including leading zeroes');
  assert(comparison['A4'].v === 'UNCHANGED' && comparison['E4'].v === '' && comparison['A5'].v === '' && fillOf(comparison['F4']) === 'F7F9FC' && fillOf(comparison['F5']) === 'FFFFFF', 'an unchanged pair has blank changes and no yellow cells');
  assert(comparison['A6'].v === 'NEW' && comparison['D6'].v === 'CURRENT' && comparison['E6'].v === '' && comparison['A7'].v === 'REMOVED' && comparison['D7'].v === 'PREVIOUS' && comparison['B7'].v === '030', 'new and removed tenancies export only the available side');
  assert(comparison['A8'].v === 'AMBIGUOUS' && comparison['D8'].v === 'CURRENT' && comparison['E8'].v === 'Ambiguous match key' && comparison['A9'].v === 'AMBIGUOUS' && comparison['D9'].v === 'PREVIOUS' && comparison['G8'].v === 'TAW' && comparison['G9'].v === 'TAW', 'ambiguous records stay separate and keep non-date text');
  assert(comparison['A10'].v === 'MISSING' && comparison['E10'].v === 'Unit ID is blank', 'missing identifier exceptions remain in the workbook');
  const bodyVersions = [];
  Object.keys(comparison).forEach(function (addr) {
    if (addr.charAt(0) === 'D' && addr !== 'D1' && comparison[addr]) bodyVersions.push(comparison[addr].v);
  });
  assert(bodyVersions.filter(function (value) { return value === 'CURRENT'; }).length === 5 && bodyVersions.filter(function (value) { return value === 'PREVIOUS'; }).length === 4, 'matched pairs stay together and unmatched records are not duplicated ' + bodyVersions.join(','));
  assert(comparison['!cols'][0].wch === 10 && comparison['!cols'][4].wch === 10 && comparison['!cols'][5].wch === 13 && comparison['!cols'][6].wch === 11 && comparison['!cols'][7].wch === 17, 'column widths follow the AE label-based widths');
  assert(comparison['!autofilter'].ref === comparison['!ref'] && summarySheet['!autofilter'].ref === summarySheet['!ref'], 'both worksheets have AutoFilter across their used range');
  assert(summarySheet['A1'].v === 'Status' && summarySheet['D1'].v === 'Changed Fields' && !summarySheet['E1'], 'Change Summary has exactly four columns');
  assert(summarySheet['A2'].v === 'CHANGED' && summarySheet['D2'].v === 'Tenant Name; Lease End; Contracted Rent' && summarySheet['A3'].v === 'UNCHANGED' && summarySheet['D3'].v === '', 'Change Summary has one row per logical result and a blank unchanged field list');
  assert(fillOf(summarySheet['A1']) === '002060' && !summarySheet['A2'].s, 'Change Summary body cells stay unstyled');
  const revised = clientModules.exporter.buildComparisonWorkbook({
    mode: 'previous',
    fields: [
      { id: 'tenant_name', label: 'Tenant Name', type: 'text', role: 'compare' },
      { id: 'contracted_rent', label: 'Contracted Rent', type: 'currency', role: 'compare' },
      { id: 'market_rent', label: 'Market Rent', type: 'currency', role: 'compare' },
    ],
    rows: exportResult.rows.slice(0, 1),
  });
  const revisedHeaders = ['A1', 'B1', 'C1', 'D1', 'E1', 'F1', 'G1', 'H1'].map(function (addr) { return revised.Sheets['TS Comparison'][addr] && revised.Sheets['TS Comparison'][addr].v; });
  assert(revisedHeaders.join('|') === 'Status|Property|Unit|Version|Changes|Tenant Name|Contracted Rent|Market Rent', 'removing and reordering fields changes the exported columns');
  const aeExport = clientModules.exporter.buildComparisonWorkbook({
    mode: 'ae',
    fields: selectedFields.slice(0, 1),
    rows: [
      { status: 'currentOnly', propertyId: 'P', unitId: '1', differences: [], left: record('P', '1', { tenant_name: tenantB }), right: null },
      { status: 'comparisonOnly', propertyId: 'P', unitId: '2', differences: [], left: null, right: record('P', '2', { tenant_name: tenantA }) },
      { status: 'changed', propertyId: 'P', unitId: '3', differences: [{ fieldId: 'tenant_name', label: 'Tenant Name' }], left: record('P', '3', { tenant_name: tenantB }), right: record('P', '3', { tenant_name: tenantA }) },
    ],
  });
  const aeSheet = aeExport.Sheets['TS Comparison'];
  assert(aeSheet['A2'].v === 'CLIENT ONLY' && aeSheet['D2'].v === 'CLIENT' && aeSheet['A3'].v === 'AE ONLY' && aeSheet['D3'].v === 'AE' && aeSheet['D4'].v === 'CLIENT' && aeSheet['D5'].v === 'AE', 'client versus AE uses CLIENT and AE labels');
  const preservedAe = buildCompareWorkbook({
    columns: [{ id: 'tenant_name', label: 'Tenant Name' }, { id: 'contracted_rent_pa', label: 'Contracted Rent (pa)' }],
    pairs: [
      {
        status: 'new', propertyName: 'Beta', unitName: '002', changedFields: [], changedLabels: ['New unit'],
        current: { values: { tenant_name: 'New tenant', contracted_rent_pa: 500 } }, previous: null,
      },
      {
        status: 'changed', propertyName: 'Alpha', unitName: '001', changedFields: ['tenant_name'], changedLabels: ['Tenant Name'],
        current: { values: { tenant_name: 'B', contracted_rent_pa: 125000 } },
        previous: { values: { tenant_name: 'A', contracted_rent_pa: 100000 } },
      },
    ],
  });
  const preservedSheet = preservedAe.Sheets['TS Comparison'];
  assert(preservedAe.SheetNames.join('|') === 'TS Comparison|Change Summary', 'AE Valuation Change still exports the same two worksheets');
  assert(preservedSheet['A2'].v === 'NEW' && preservedSheet['E2'].v === 'New unit' && preservedSheet['D3'].v === 'PREVIOUS' && fillOf(preservedSheet['A2']) === 'F3FAF6' && fillOf(preservedSheet['A3']) === 'F3FAF6', 'AE new units still occupy two tinted rows');
  assert(preservedSheet['A4'].v === 'CHANGED' && preservedSheet['E4'].v === 'Tenant Name' && fillOf(preservedSheet['F4']) === 'FFF3BF' && fillOf(preservedSheet['F5']) === 'FFF3BF' && preservedSheet['G4'].z === '\u00a3#,##0', 'AE changed cells, labels and currency formats are unchanged');
  assert(preservedAe.Sheets['Change Summary']['A2'].v === 'NEW' && preservedAe.Sheets['Change Summary']['D2'].v === 'New unit' && preservedAe.Sheets['Change Summary']['D3'].v === 'Tenant Name', 'AE Change Summary contents are unchanged');
  const augustBook = clientModules.exporter.buildComparisonWorkbook({
    mode: 'previous',
    fields: [{ id: 'lease_end', label: 'Lease End', type: 'date', role: 'compare' }],
    rows: [{
      status: 'unchanged', propertyId: 'P', unitId: '1', differences: [],
      left: record('P', '1', { lease_end: clientModules.values.interpretValue(new Date(2022, 7, 1), 'date', '01/08/2022') }),
      right: record('P', '1', { lease_end: clientModules.values.interpretValue(new Date(2022, 7, 1), 'date', '01/08/2022') }),
    }],
  });
  const augustCell = augustBook.Sheets['TS Comparison'].F2;
  assert(augustCell.v === augustSerial && augustCell.z === 'dd/mm/yyyy', '1 August 2022 exports as that Excel date serial');
  const augustRoundTrip = XLSX.read(XLSX.write(augustBook, { type: 'buffer', bookType: 'xlsx', cellDates: true }), { type: 'buffer', cellDates: true });
  const augustRead = augustRoundTrip.Sheets['TS Comparison'].F2.v;
  assert(augustRead instanceof Date && augustRead.getFullYear() === 2022 && augustRead.getMonth() === 7 && augustRead.getDate() === 1, 'reading the exported date back keeps 1 August 2022');

  function mergedBook(sheets) {
    const book = XLSX.utils.book_new();
    Object.keys(sheets).forEach(function (name) {
      const spec = sheets[name];
      const sheet = XLSX.utils.aoa_to_sheet(spec.rows, { cellDates: true });
      if (spec.merges && spec.merges.length) sheet['!merges'] = spec.merges;
      XLSX.utils.book_append_sheet(book, sheet, name);
    });
    return XLSX.write(book, { type: 'array', bookType: 'xlsx', cellDates: true });
  }
  function cellText(matrix, rowIndex, columnIndex) {
    const cell = matrix.rows[rowIndex] && matrix.rows[rowIndex][columnIndex];
    return cell && String(cell.text || '').trim() ? String(cell.text).trim() : '';
  }
  const mergedModel = clientModules.workbook.readClientWorkbook(mergedBook({
    Schedule: {
      rows: [
        ['Lease Information', null, null, null, 'Rent'],
        ['Property ID', 'Unit ID', 'Tenant Name', 'Notes', 'Contracted Rent', 'Marker'],
        ['Property 001', 'Unit 001', 'Tenant A', null, 100, 'keep'],
        [null, 'Unit 002', null, null, 200, null],
        [null, 'Unit 003', null, null, 300, null],
        [null, 'Unit 004', 'Tenant B', null, null, null],
        ['Property 002', 'Unit 001', 'Solo', 40000, null, null],
      ],
      merges: [
        { s: { r: 0, c: 0 }, e: { r: 0, c: 3 } },
        { s: { r: 2, c: 0 }, e: { r: 5, c: 0 } },
        { s: { r: 2, c: 2 }, e: { r: 4, c: 2 } },
        { s: { r: 6, c: 3 }, e: { r: 6, c: 4 } },
      ],
    },
    Other: {
      rows: [
        ['Property ID', 'Unit ID', 'Rent'],
        ['P9', 'U1', 10],
        [null, 'U2', 20],
      ],
      merges: [{ s: { r: 1, c: 0 }, e: { r: 2, c: 0 } }],
    },
    Plain: {
      rows: [
        ['Property ID', 'Unit ID', 'Rent'],
        ['P', 'U', 5],
        [null, null, null],
      ],
    },
    Blocks: {
      rows: [
        ['Block', null],
        [null, 'Beside'],
      ],
      merges: [{ s: { r: 0, c: 0 }, e: { r: 1, c: 1 } }],
    },
  }), 'merged.xlsx');
  const originalSchedule = mergedModel.workbook.Sheets.Schedule;
  const mergeSnapshot = JSON.stringify(originalSchedule['!merges']);
  const mergedMatrix = clientModules.workbook.getSheetMatrix(mergedModel, 'Schedule');
  assert(JSON.stringify(originalSchedule['!merges']) === mergeSnapshot && originalSchedule.A3.v === 'Property 001' && !originalSchedule.A4, 'unmerging leaves the uploaded worksheet and its merge metadata unchanged');
  assert(cellText(mergedMatrix, 2, 0) === 'Property 001' && cellText(mergedMatrix, 3, 0) === 'Property 001' && cellText(mergedMatrix, 5, 0) === 'Property 001', 'a vertically merged property id is repeated on each covered unit row');
  assert(cellText(mergedMatrix, 2, 2) === 'Tenant A' && cellText(mergedMatrix, 4, 2) === 'Tenant A' && cellText(mergedMatrix, 5, 2) === 'Tenant B', 'a vertically merged tenant name fills only its own merge');
  assert(cellText(mergedMatrix, 2, 3) === '' && cellText(mergedMatrix, 5, 4) === '', 'blank cells outside a merge stay blank');
  assert(mergedMatrix.rows[6][3] && mergedMatrix.rows[6][3].value === 40000 && cellText(mergedMatrix, 6, 4) === '', 'a horizontally merged amount stays on its anchor column');
  assert(clientModules.workbook.suggestHeader(mergedMatrix).headerRow === 1, 'a horizontal section heading is not chosen instead of the detailed header row');
  const mergedColumns = clientModules.workbook.columnCatalogue(mergedMatrix, 1, null);
  const sectionAsHeader = clientModules.workbook.columnCatalogue(mergedMatrix, 0, null);
  assert(mergedColumns[0].rawHeader === 'Property ID' && mergedColumns[0].sectionHeading === 'Lease Information' && mergedColumns[4].rawHeader === 'Contracted Rent' && mergedColumns[4].sectionHeading === '', 'a horizontal section heading stays context and does not replace the column headings');
  assert(sectionAsHeader[0].rawHeader === 'Lease Information' && sectionAsHeader[1].rawHeader === '' && sectionAsHeader[3].rawHeader === '', 'a horizontal heading is not copied into the other columns it spans');
  assert(mergedColumns[5].columnLetter === 'F' && cellText(mergedMatrix, 2, 5) === 'keep', 'column letters and unrelated cell values stay in place');
  const otherMatrix = clientModules.workbook.getSheetMatrix(mergedModel, 'Other');
  const plainMatrix = clientModules.workbook.getSheetMatrix(mergedModel, 'Plain');
  const blockMatrix = clientModules.workbook.getSheetMatrix(mergedModel, 'Blocks');
  assert(cellText(otherMatrix, 1, 0) === 'P9' && cellText(otherMatrix, 2, 0) === 'P9' && cellText(mergedMatrix, 2, 0) === 'Property 001', 'each worksheet is unmerged from its own merge ranges');
  assert(cellText(plainMatrix, 1, 0) === 'P' && cellText(plainMatrix, 2, 0) === '' && plainMatrix.horizontalMerges.length === 0, 'a worksheet with no merges keeps genuine blank cells');
  assert(cellText(blockMatrix, 0, 0) === 'Block' && cellText(blockMatrix, 1, 0) === 'Block' && cellText(blockMatrix, 0, 1) === '' && cellText(blockMatrix, 1, 1) === 'Beside', 'a rectangular merge fills down its anchor column only');
  mergedMatrix.rows[2][5].text = 'SENTINEL';
  assert(clientModules.workbook.getSheetMatrix(mergedModel, 'Schedule').rows[2][5].text === 'SENTINEL', 'the unmerged worksheet is cached for later preview and extraction');
  mergedMatrix.rows[2][5].text = 'keep';
  const previousMerged = clientModules.workbook.readClientWorkbook(mergedBook({
    Previous: {
      rows: [
        ['Property ID', 'Unit ID', 'Tenant Name', 'Contracted Rent'],
        ['Property 001', 'Unit 001', 'Tenant A', 100],
        [null, 'Unit 002', 'Tenant A', 250],
        [null, 'Unit 003', 'TENANT A', 300],
        [null, 'Unit 004', 'Tenant B', null],
      ],
      merges: [{ s: { r: 1, c: 0 }, e: { r: 4, c: 0 } }],
    },
  }), 'previous-merged.xlsx');
  const previousMergedSheet = clientModules.workbook.getSheetMatrix(previousMerged, 'Previous');
  const previousMergedColumns = clientModules.workbook.columnCatalogue(previousMergedSheet, 0, null);
  const mergedFields = clientModules.fields.defaultComparisonFields();
  function mapMerged(list, id, columns, heading, side, sheetName, headerRow) {
    const column = columns.filter(function (item) { return item.normalizedPrimary === heading; })[0];
    list.filter(function (item) { return item.id === id; })[0][side] = clientModules.fields.mappingFromColumn(column, 'manual', sheetName, headerRow);
  }
  mapMerged(mergedFields, 'property_id', mergedColumns, 'property id', 'currentMapping', 'Schedule', 1);
  mapMerged(mergedFields, 'unit_id', mergedColumns, 'unit id', 'currentMapping', 'Schedule', 1);
  mapMerged(mergedFields, 'tenant_name', mergedColumns, 'tenant name', 'currentMapping', 'Schedule', 1);
  mapMerged(mergedFields, 'contracted_rent', mergedColumns, 'contracted rent', 'currentMapping', 'Schedule', 1);
  mapMerged(mergedFields, 'property_id', previousMergedColumns, 'property id', 'previousMapping', 'Previous', 0);
  mapMerged(mergedFields, 'unit_id', previousMergedColumns, 'unit id', 'previousMapping', 'Previous', 0);
  mapMerged(mergedFields, 'tenant_name', previousMergedColumns, 'tenant name', 'previousMapping', 'Previous', 0);
  mapMerged(mergedFields, 'contracted_rent', previousMergedColumns, 'contracted rent', 'previousMapping', 'Previous', 0);
  const currentMergedExtract = clientModules.extract.extractClientRecords(mergedMatrix, { sheetName: 'Schedule', firstDataRow: 2, lastDataRow: null, carryProperty: false }, mergedFields.map(function (field) {
    return { id: field.id, type: field.type, role: field.role, mapping: field.currentMapping };
  }));
  const previousMergedExtract = clientModules.extract.extractClientRecords(previousMergedSheet, { sheetName: 'Previous', firstDataRow: 1, lastDataRow: null, carryProperty: false }, mergedFields.map(function (field) {
    return { id: field.id, type: field.type, role: field.role, mapping: field.previousMapping };
  }));
  assert(currentMergedExtract.records.filter(function (record) { return record.propertyId === 'Property 001'; }).length === 4 && previousMergedExtract.records.filter(function (record) { return record.propertyId === 'Property 001'; }).length === 4, 'both schedules expose every unit under a merged property id');
  assert(currentMergedExtract.records.filter(function (record) { return record.propertyId === 'Property 002'; })[0].values.contracted_rent.state === 'blank', 'the comparison does not inherit a horizontally merged amount');
  const mergedCompared = clientModules.engine.compareRecords(currentMergedExtract.records, previousMergedExtract.records, mergedFields.filter(function (field) {
    return field.role !== 'identifier' && field.currentMapping.columnIndex != null && field.previousMapping.columnIndex != null;
  }), 'previous');
  const mergedUnit2 = mergedCompared.rows.filter(function (row) { return row.propertyId === 'Property 001' && row.unitId === 'Unit 002'; })[0];
  const mergedUnit1 = mergedCompared.rows.filter(function (row) { return row.propertyId === 'Property 001' && row.unitId === 'Unit 001'; })[0];
  assert(mergedUnit1 && mergedUnit1.status === 'unchanged' && mergedUnit2 && mergedUnit2.status === 'changed', 'comparison uses the unmerged property and unit rows ' + mergedCompared.rows.map(function (row) { return row.unitId + ':' + row.status; }).join(','));
  const parserSource = readFileSync(resolve(root, 'src/excel/parser.js'), 'utf8');
  assert(parserSource.indexOf('normaliseMergedCells') === -1, 'the AE parser does not use client worksheet unmerging');

  function multiTableRows() {
    const rows = [
      [null, null, 'Portfolio title', null],
      [null, null, 'Valuation date 30 September 2026', null],
      [null, null, null, null],
    ];
    ['A', 'B', 'C'].forEach(function (property) {
      rows.push(['Property ID', 'Unit ID', 'Tenant Name', 'Contracted Rent']);
      for (var unit = 1; unit <= 6; unit += 1) rows.push([property, 'U' + unit, 'Tenant ' + property + unit, unit * 1000]);
      rows.push([null, null, null, null], [null, null, null, null], [null, null, null, null]);
    });
    return rows;
  }
  const multiModel = clientModules.workbook.readClientWorkbook(mergedBook({ Tables: { rows: multiTableRows() } }), 'tables.xlsx');
  const multiMatrix = clientModules.workbook.getSheetMatrix(multiModel, 'Tables');
  const multiHeader = clientModules.workbook.suggestHeader(multiMatrix).headerRow;
  const multiColumns = clientModules.workbook.columnCatalogue(multiMatrix, multiHeader, null);
  const multiFields = clientModules.fields.defaultComparisonFields();
  mapMerged(multiFields, 'property_id', multiColumns, 'property id', 'currentMapping', 'Tables', multiHeader);
  mapMerged(multiFields, 'unit_id', multiColumns, 'unit id', 'currentMapping', 'Tables', multiHeader);
  mapMerged(multiFields, 'tenant_name', multiColumns, 'tenant name', 'currentMapping', 'Tables', multiHeader);
  mapMerged(multiFields, 'contracted_rent', multiColumns, 'contracted rent', 'currentMapping', 'Tables', multiHeader);
  const multiView = multiFields.map(function (field) {
    return { id: field.id, type: field.type, role: field.role, mapping: field.currentMapping };
  });
  const multiExtract = clientModules.extract.extractClientRecords(multiMatrix, { sheetName: 'Tables', carryProperty: false }, multiView);
  const multiProperties = {};
  multiExtract.records.forEach(function (record) { multiProperties[record.propertyId] = true; });
  assert(multiExtract.records.length === 18 && multiProperties.A && multiProperties.B && multiProperties.C && multiExtract.excludedHeaders === 3 && !multiExtract.records.some(function (record) { return record.propertyId === 'Property ID'; }), 'three vertical tables are scanned from row 1 without header configuration ' + multiExtract.records.length + '/' + multiExtract.excludedHeaders);
  const firstRowModel = clientModules.workbook.readClientWorkbook(mergedBook({ Only: { rows: [['P1', 'U1', 'Tenant A', 100]] } }), 'row1.xlsx');
  const firstMatrix = clientModules.workbook.getSheetMatrix(firstRowModel, 'Only');
  const firstColumns = clientModules.workbook.columnCatalogue(firstMatrix, 0, null);
  const firstFields = clientModules.fields.defaultComparisonFields();
  mapMerged(firstFields, 'property_id', firstColumns, 'p1', 'currentMapping', 'Only', 0);
  mapMerged(firstFields, 'unit_id', firstColumns, 'u1', 'currentMapping', 'Only', 0);
  const firstExtract = clientModules.extract.extractClientRecords(firstMatrix, { sheetName: 'Only', carryProperty: false }, firstFields.map(function (field) {
    return { id: field.id, type: field.type, role: field.role, mapping: field.currentMapping };
  }));
  assert(firstExtract.records.length === 1 && firstExtract.records[0].sourceRow === 1 && firstExtract.records[0].propertyId === 'P1' && firstExtract.excludedHeaders === 0, 'a tenancy on row 1 is kept');
  const duplicateRows = [
    ['Property ID', 'Unit ID', 'Tenant Name', 'Contracted Rent'],
    ['Property ID', 'Unit ID', 'Tenant Name', 'Contracted Rent'],
    ['A', '001', 'Tenant A', 10],
    ['A', '001', 'Tenant B', 12],
    ['B', '002', 'Tenant C', 20],
  ];
  const duplicateModel = clientModules.workbook.readClientWorkbook(mergedBook({ Dup: { rows: duplicateRows } }), 'dup.xlsx');
  const duplicateMatrix = clientModules.workbook.getSheetMatrix(duplicateModel, 'Dup');
  const duplicateColumns = clientModules.workbook.columnCatalogue(duplicateMatrix, 0, null);
  const duplicateFields = clientModules.fields.defaultComparisonFields();
  mapMerged(duplicateFields, 'property_id', duplicateColumns, 'property id', 'currentMapping', 'Dup', 0);
  mapMerged(duplicateFields, 'unit_id', duplicateColumns, 'unit id', 'currentMapping', 'Dup', 0);
  mapMerged(duplicateFields, 'tenant_name', duplicateColumns, 'tenant name', 'currentMapping', 'Dup', 0);
  const duplicateExtract = clientModules.extract.extractClientRecords(duplicateMatrix, { sheetName: 'Dup', carryProperty: false }, duplicateFields.map(function (field) {
    return { id: field.id, type: field.type, role: field.role, mapping: field.currentMapping };
  }));
  const duplicateCompared = clientModules.engine.compareRecords(duplicateExtract.records, [{ key: clientModules.values.compositeKey('A', '001'), propertyId: 'A', unitId: '001', missing: false, values: {} }], [], 'previous');
  assert(duplicateExtract.excludedHeaders === 2 && duplicateExtract.records.filter(function (record) { return record.propertyId === 'A' && record.unitId === '001'; }).length === 2 && duplicateCompared.rows.filter(function (row) { return row.propertyId === 'A' && row.unitId === '001'; }).every(function (row) { return row.status === 'ambiguous'; }), 'repeated headers are excluded and genuine duplicate keys stay ambiguous');
  const zeroModel = clientModules.workbook.readClientWorkbook(mergedBook({ Zero: { rows: [['Property ID', 'Unit ID', 'Tenant Name'], ['Property ID', 'Unit ID', 'Tenant Name'], [0, 0, 'Zero Tenant']] } }), 'zero.xlsx');
  const zeroMatrix = clientModules.workbook.getSheetMatrix(zeroModel, 'Zero');
  const zeroColumns = clientModules.workbook.columnCatalogue(zeroMatrix, 0, null);
  const zeroFields = clientModules.fields.defaultComparisonFields();
  mapMerged(zeroFields, 'property_id', zeroColumns, 'property id', 'currentMapping', 'Zero', 0);
  mapMerged(zeroFields, 'unit_id', zeroColumns, 'unit id', 'currentMapping', 'Zero', 0);
  mapMerged(zeroFields, 'tenant_name', zeroColumns, 'tenant name', 'currentMapping', 'Zero', 0);
  const zeroExtract = clientModules.extract.extractClientRecords(zeroMatrix, { sheetName: 'Zero', carryProperty: false }, zeroFields.map(function (field) {
    return { id: field.id, type: field.type, role: field.role, mapping: field.currentMapping };
  }));
  assert(zeroExtract.records.length === 1 && zeroExtract.records[0].propertyId === '0' && zeroExtract.records[0].unitId === '0', 'numeric zero identifiers are retained');
  const carryRows = [
    ['Property ID', 'Unit ID', 'Tenant Name'],
    ['Property ID', 'Unit ID', 'Tenant Name'],
    ['A', '001', 'Tenant A'],
    [null, '002', 'Tenant B'],
    [null, null, null],
    [null, '003', 'Tenant C'],
  ];
  const carryModel = clientModules.workbook.readClientWorkbook(mergedBook({ Carry: { rows: carryRows } }), 'carry.xlsx');
  const carryMatrix = clientModules.workbook.getSheetMatrix(carryModel, 'Carry');
  const carryColumns = clientModules.workbook.columnCatalogue(carryMatrix, 0, null);
  const carryFields = clientModules.fields.defaultComparisonFields();
  mapMerged(carryFields, 'property_id', carryColumns, 'property id', 'currentMapping', 'Carry', 0);
  mapMerged(carryFields, 'unit_id', carryColumns, 'unit id', 'currentMapping', 'Carry', 0);
  mapMerged(carryFields, 'tenant_name', carryColumns, 'tenant name', 'currentMapping', 'Carry', 0);
  const carryView = carryFields.map(function (field) {
    return { id: field.id, type: field.type, role: field.role, mapping: field.currentMapping };
  });
  const carryOff = clientModules.extract.extractClientRecords(carryMatrix, { sheetName: 'Carry', carryProperty: false }, carryView);
  const carryOn = clientModules.extract.extractClientRecords(carryMatrix, { sheetName: 'Carry', carryProperty: true }, carryView);
  assert(carryOff.records.length === 1 && carryOn.records.length === 2 && carryOn.records[1].propertyId === 'A' && carryOn.records[1].unitId === '002' && !carryOn.records.some(function (record) { return record.unitId === '003'; }), 'property carry stays inside one table and does not cross a blank row');
  const headingRows = [
    ['Centre', 'Unit No.', 'Tenant', 'Contracted Rent'],
    ['Site A', '6', 'Tenant A', 100000],
    ['Site A', '9', 'Tenant B', 120000],
  ];
  const headingModel = clientModules.workbook.readClientWorkbook(mergedBook({ Schedule: { rows: headingRows } }), 'heading.xlsx');
  const headingMatrix = clientModules.workbook.getSheetMatrix(headingModel, 'Schedule');
  const headingColumns = clientModules.workbook.columnCatalogue(headingMatrix, 0, null);
  const headingFields = clientModules.fields.defaultComparisonFields();
  mapMerged(headingFields, 'property_id', headingColumns, 'centre', 'currentMapping', 'Schedule', 0);
  mapMerged(headingFields, 'unit_id', headingColumns, 'unit no.', 'currentMapping', 'Schedule', 0);
  mapMerged(headingFields, 'tenant_name', headingColumns, 'tenant', 'currentMapping', 'Schedule', 0);
  mapMerged(headingFields, 'contracted_rent', headingColumns, 'contracted rent', 'currentMapping', 'Schedule', 0);
  const headingExtract = clientModules.extract.extractClientRecords(headingMatrix, { sheetName: 'Schedule', carryProperty: false }, headingFields.map(function (field) {
    return { id: field.id, type: field.type, role: field.role, mapping: field.currentMapping };
  }));
  assert(headingExtract.records.length === 2 && headingExtract.excludedHeaders === 1 && headingExtract.excludedHeaderRows[0] === 1 && !headingExtract.records.some(function (record) { return record.propertyId === 'Centre' || record.unitId === 'Unit No.'; }), 'a single spreadsheet header row is excluded when tenancy rows follow it');
  const presentation = await vite.ssrLoadModule('/src/compare/resultsView.js');
  const dynamicFields = [
    { id: 'tenant_name', label: 'Tenant Name', type: 'text' },
    { id: 'lease_end', label: 'Lease End', type: 'date' },
    { id: 'contracted_rent', label: 'Contracted Rent', type: 'currency' },
    { id: 'market_rent', label: 'Market Rent', type: 'currency' },
  ];
  function sampleRecord(propertyId, unitId, tenant, rent, end) {
    return {
      propertyId: propertyId,
      unitId: unitId,
      key: clientModules.values.compositeKey(propertyId, unitId),
      missing: false,
      sourceRow: 2,
      values: {
        tenant_name: clientModules.values.interpretValue(tenant, 'text', tenant),
        lease_end: clientModules.values.interpretValue(end, 'date', end),
        contracted_rent: clientModules.values.interpretValue(rent, 'currency', String(rent)),
        market_rent: clientModules.values.interpretValue(130000, 'currency', '130000'),
      },
    };
  }
  const paired = clientModules.engine.compareRecords(
    [sampleRecord('P001', 'U001', 'Tenant B', 125000, '31/12/2030')],
    [sampleRecord('P001', 'U001', 'Tenant A', 100000, '31/12/2028')],
    dynamicFields,
    'previous'
  );
  const pairedChanged = paired.rows.filter(function (row) { return row.status === 'changed'; });
  const pairedUnchanged = paired.rows.filter(function (row) { return row.status === 'unchanged'; });
  assert(paired.summary.matched === pairedChanged.length + pairedUnchanged.length && paired.summary.differences === 1 && pairedChanged[0].differences.length === 3, 'changed and unchanged counts reconcile to matched records');
  assert(pairedChanged[0].differences.map(function (diff) { return diff.label; }).join(', ') === 'Tenant Name, Lease End, Contracted Rent' && pairedChanged[0].differences.filter(function (diff) { return diff.fieldId === 'contracted_rent'; })[0].direction === 'up', 'rent increase is directional and text changes stay in the configured field order');
  const orderedFields = dynamicFields.filter(function (field) { return field.id !== 'market_rent'; });
  orderedFields.splice(1, 0, { id: 'area', label: 'Area', type: 'number' });
  const rerun = clientModules.engine.compareRecords(
    [Object.assign({}, sampleRecord('P001', 'U001', 'Tenant B', 125000, '31/12/2030'), { values: Object.assign({}, sampleRecord('P001', 'U001', 'Tenant B', 125000, '31/12/2030').values, { area: clientModules.values.interpretValue(1200, 'number', '1200') }) })],
    [Object.assign({}, sampleRecord('P001', 'U001', 'Tenant A', 100000, '31/12/2028'), { values: Object.assign({}, sampleRecord('P001', 'U001', 'Tenant A', 100000, '31/12/2028').values, { area: clientModules.values.interpretValue(1000, 'number', '1000') }) })],
    orderedFields,
    'previous'
  );
  assert(rerun.fields.map(function (field) { return field.label; }).join('|') === 'Tenant Name|Area|Lease End|Contracted Rent' && !rerun.fields.some(function (field) { return field.id === 'market_rent'; }), 'results follow the configured field order after a field is removed and another is added');
  const table = presentation.comparisonTableHtml({
    columns: rerun.fields.map(function (field) { return { id: field.id, label: field.label }; }),
    pairs: [{
      status: 'changed',
      propertyName: 'P001',
      unitName: 'U001',
      propertyKey: 'P001',
      changedFields: ['tenant_name', 'contracted_rent'],
      directions: { contracted_rent: 'up' },
      changesText: 'Tenant Name, Contracted Rent',
      searchText: 'P001 U001 Tenant A Tenant B',
      current: { values: { tenant_name: 'Tenant B', contracted_rent: '£125,000', lease_end: '31/12/2030', area: '1,200' } },
      previous: { values: { tenant_name: 'Tenant A', contracted_rent: '£100,000', lease_end: '31/12/2028', area: '1,000' } },
    }],
    identityLabels: { property: 'Property ID', unit: 'Unit ID' },
    versionLabels: { current: 'CURRENT', previous: 'PREVIOUS' },
    filter: { status: 'changed', search: 'tenant a' },
  });
  assert(table.head.indexOf('Area') > -1 && table.head.indexOf('Market Rent') === -1 && table.head.indexOf('Area') < table.head.indexOf('Lease End'), 'the shared table columns follow the active comparison fields');
  assert(table.body.indexOf('badge-current') !== -1 && table.body.indexOf('badge-previous') !== -1 && table.body.indexOf('cell-changed cell-up') !== -1 && table.body.indexOf('Tenant B') !== -1 && table.body.indexOf('Tenant A') !== -1, 'a matched tenancy stays paired and highlights the increased rent');
  const aeTable = presentation.comparisonTableHtml({
    columns: [{ id: 'tenant_name', label: 'Tenant Name' }],
    pairs: [{ status: 'new', propertyName: 'P001', unitName: 'U009', propertyKey: 'P001', changedFields: [], changesText: 'Client only', searchText: 'P001', current: { values: { tenant_name: 'Only Client' } }, previous: null }],
    versionLabels: { current: 'CLIENT', previous: 'AE' },
    statusLabels: { new: 'CLIENT ONLY', removed: 'AE ONLY', changed: 'DIFFERENCES FOUND', unchanged: 'MATCHED', ambiguous: 'AMBIGUOUS' },
    filter: { status: 'new' },
  });
  assert(aeTable.body.indexOf('CLIENT ONLY') !== -1 && aeTable.body.indexOf('>CLIENT<') !== -1 && aeTable.body.indexOf('REMOVED') === -1, 'client versus AE uses client and AE labels');
  const styles = readFileSync(resolve(root, 'src/styles.css'), 'utf8');
  assert(styles.indexOf('.compare-table th {') !== -1 && styles.indexOf('background: var(--navy);') !== -1 && styles.indexOf('#002060') === -1, 'comparison table headers use the application navy');

  resetPortfolioBreakdown();

  console.log(failures.length ? 'REGRESSION FAILED' : 'OK: regression');
} catch (err) {
  fail(err && err.stack ? err.stack : String(err));
} finally {
  await vite.close();
}

if (failures.length) process.exit(1);
