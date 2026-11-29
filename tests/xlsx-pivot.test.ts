import { CellValueType, DateSystem, excelDateSerial, numfmt } from '@univerjs/core';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it, vi } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import { blankWorkbook, parseDocument } from '../src/model';
import { buildPivot, summarizePivot, type PivotSpec } from '../src/pivot';
import { pivotLookupPosition } from '../src/pivot-lookup';
import { markPivotReport, pivotReportDestination, preparePivotReports } from '../src/pivot-report';
import { pivotDateFieldFormats, selectedPivotDate, type PivotDateOperator, type PivotDatePeriod } from '../src/pivot-dates';
import { selectedPivotLabel, type PivotLabelOperator } from '../src/pivot-labels';

function fixture() {
  const book = blankWorkbook('Sales analysis');
  const [sheetId] = book.sheetOrder;
  const sheet = book.sheets[sheetId];
  sheet.name = 'Sales & Costs';
  const grid = [
    ['Group', 'Period', 'Net'],
    ['Hardware', 'Q1', 9], ['Hardware', 'Q1', 21], ['Hardware', 'Q2', 30],
    ['Services', 'Q1', 100], ['Services', 'Q2', 20],
    ['Skip', 'Q1', 500],
  ];
  grid.forEach((row, r) => row.forEach((v, c) => { (sheet.cellData![r + 2] ??= {})[c + 2] = { v }; }));
  const pivot: PivotSpec = {
    id: 'average', title: 'Average by group', sheetId,
    rowField: 0, columnField: 1, valueField: 2, totals: true, rowTotals: false, aggregate: 'average',
    range: { startRow: 2, endRow: 8, startColumn: 2, endColumn: 4 },
    hiddenRows: ['Skip'],
  };
  const second: PivotSpec = {
    ...pivot, id: 'count', title: 'Count by group', columnField: null, hiddenRows: undefined, aggregate: 'count',
  };
  return { book, pivot, second, grid };
}

it('plans only the requested worksheet report and uses the restored anchor bounds after Undo', () => {
  const { book, pivot, second } = fixture();
  const { book: first, plans } = preparePivotReports(book, [second, pivot], { pivotId: pivot.id });
  expect(plans).toHaveLength(1);
  expect(first.sheetOrder).toHaveLength(2);
  const [{ outputSheetId, destination: range, filterRange }] = plans;
  const destination = { sheetId: outputSheetId, range, filterRange, linked: true } as const;
  const sheet = first.sheets[outputSheetId];
  markPivotReport(sheet, pivot.id, destination);

  // The saved definition can still contain the newer size after the worksheet cells have been undone.
  const stale = { ...pivot, destination: { ...destination, range: { ...range, endRow: range.endRow + 1 } } };
  expect(pivotReportDestination(first, stale)).toEqual(destination);
  const again = preparePivotReports(first, [second, stale], { pivotId: pivot.id });
  expect(again.book.sheetOrder).toEqual(first.sheetOrder);
  expect(again.plans[0].destination).toEqual(range);

  const anchor = sheet.cellData![range.startRow][range.startColumn];
  sheet.cellData![range.startRow][range.startColumn] = { ...anchor, custom: undefined };
  expect(() => preparePivotReports(first, [stale, second], { pivotId: pivot.id })).toThrow('anchor was cleared');
  expect(preparePivotReports(first, [stale]).book.sheetOrder).toHaveLength(3);
});

it('indexes visible native PivotTable cells by their measure and complete item path', async () => {
  const { book, pivot } = fixture();
  const nested: PivotSpec = { ...pivot, columnField: null, aggregate: 'sum', additionalRowFields: [1],
    rowSubtotals: [{ field: 0, position: 'before' }] };
  const filtered: PivotSpec = { ...pivot, id: 'filtered', title: 'Filtered sales', columnField: null, aggregate: 'sum',
    reportFilters: [{ field: 1, selection: { mode: 'one', value: 'Q1' } }] };
  const result = await importXlsx(await exportXlsx(book, undefined, [nested, filtered]), 'lookup.xlsx');
  if (!result.ok) throw new Error(result.error);
  const { sheetId, range, lookup } = result.value.pivots![0].destination!;
  const cellData = result.value.workbook.sheets[sheetId].cellData;
  const value = (caption: string, ...pairs: [string, string][]) => {
    const position = pivotLookupPosition(lookup!, range, caption, pairs);
    return position && cellData?.[position.startRow]?.[position.startColumn]?.v;
  };
  expect(value('Net', ['Period', 'Q2'], ['Group', 'Hardware'])).toBe(30);
  expect(value('Sum of Net', ['Group', 'Services'], ['Period', 'Q1'])).toBe(100);
  expect(value('Net', ['Group', 'Hardware'])).toBe(60);
  expect(value('Net')).toBe(180);
  expect(value('Net', ['Period', 'Q1'])).toBeUndefined();
  expect(value('Net', ['Group', 'Skip'], ['Period', 'Q1'])).toBeUndefined();
  const { sheetId: filterSheet, range: filterRange, lookup: filterLookup } = result.value.pivots![1].destination!;
  const position = pivotLookupPosition(filterLookup!, filterRange, 'Net', [['Group', 'Hardware'], ['Period', 'Q1']]);
  expect(result.value.workbook.sheets[filterSheet].cellData?.[position!.startRow]?.[position!.startColumn]?.v).toBe(30);
  expect(pivotLookupPosition(filterLookup!, filterRange, 'Net', [['Group', 'Hardware'], ['Period', 'Q2']])).toBeUndefined();
  expect(parseDocument(JSON.stringify(result.value))).toMatchObject({ ok: true });
});

it('groups native PivotTables into calendar periods without changing the raw dates or calculated measures', async () => {
  const book = blankWorkbook('Grouped sales');
  book.dateSystem = DateSystem.Date1904;
  const [sheetId] = book.sheetOrder;
  const sheet = book.sheets[sheetId];
  const date = (year: number, month: number, day: number) => excelDateSerial(new Date(Date.UTC(year, month - 1, day)), book.dateSystem);
  const start = date(2024, 1, 1);
  const end = date(2025, 12, 31);
  const grid = [['Ordered', 'Amount'], [date(2025, 12, 31), 7], [date(2024, 4, 1), 5], [date(2024, 2, 29), 6],
    [date(2026, 1, 1), 11], [date(2023, 12, 31), 3], [null, 4]];
  grid.forEach((row, r) => row.forEach((v, c) => {
    (sheet.cellData![r] ??= {})[c] = { v, ...(r && c === 0 && v !== null ? { s: { n: { pattern: 'yyyy-mm-dd' } } } : {}) };
  }));
  const range = { start, end, fixedStart: true, fixedEnd: true } as const;
  const pivot: PivotSpec = {
    id: 'periods', title: 'Sales by month and year', sheetId,
    range: { startRow: 0, endRow: grid.length - 1, startColumn: 0, endColumn: 1 },
    rowField: 2, columnField: 3, valueField: 2, aggregate: 'sum', totals: true,
    dateGroups: [
      { field: 0, name: 'Months', unit: 'months', range },
      { field: 0, name: 'Years', unit: 'years', range },
      { field: 0, name: 'Quarters', unit: 'quarters', range },
    ],
    calculatedFields: [{ name: 'Double Amount', formula: '=Amount*2' }],
    reportFilters: [{ field: 4, selection: { mode: 'many', hidden: ['Qtr2'] } }],
  };
  const result = buildPivot(grid, pivot, book.dateSystem);
  expect(result).toEqual([
    ['Months', '<1/1/2024', '2024', '2025', '>12/31/2025', '(blank)', 'Grand total'],
    ['<1/1/2024', 6, null, null, null, null, 6],
    ['Feb', null, 12, null, null, null, 12],
    ['Dec', null, null, 14, null, null, 14],
    ['>12/31/2025', null, null, null, 22, null, 22],
    ['(blank)', null, null, null, null, 8, 8],
    ['Grand total', 6, 12, 14, 22, 8, 62],
  ]);
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const zip = await JSZip.loadAsync(bytes);
  const definition = await zip.file('xl/pivotCache/pivotCacheDefinition1.xml')!.async('string');
  expect(definition).toContain('<fieldGroup par="4"/>');
  expect(definition).toContain('<rangePr groupBy="months" startDate="2024-01-01T00:00:00" endDate="2025-12-31T00:00:00" autoStart="0" autoEnd="0"/>');
  expect(definition).toContain('<d v="2024-02-29T00:00:00"/>');
  const layout = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(layout).toContain('<rowFields count="1"><field x="3"/></rowFields>');
  expect(layout).toContain('<colFields count="1"><field x="4"/></colFields>');
  expect(layout).toContain('<pageField fld="5"');
  expect(layout).toContain('name="Sum of Double Amount" fld="2"');
  const imported = await importXlsx(bytes, 'grouped-dates.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  expect(imported.value.pivots).toHaveLength(1);
  const copy = imported.value.pivots![0];
  expect(copy).toMatchObject({ rowField: 2, columnField: 3, valueField: 2, reportFilters: pivot.reportFilters, dateGroups: pivot.dateGroups });
  expect(buildPivot(grid, copy, book.dateSystem)).toEqual(result);
  expect(parseDocument(JSON.stringify(imported.value))).toMatchObject({ ok: true });
});

it('round-trips fixed-day intervals and hour-of-day groups as editable Excel PivotTables', async () => {
  const book = blankWorkbook('Visits');
  const [sheetId] = book.sheetOrder;
  const sheet = book.sheets[sheetId];
  const start = excelDateSerial(new Date(Date.UTC(2025, 2, 10)), DateSystem.Date1900);
  const grid: [string | number, string | number][] = [['Timestamp', 'Visits'], [start + 8 + 9 / 24, 3],
    [start + 10 / 24, 5], [start + 7 + 10 / 24, 7], [start + 2 + 9 / 24, 11]];
  grid.forEach((row, r) => row.forEach((v, c) => {
    (sheet.cellData![r] ??= {})[c] = { v, ...(r && c === 0 ? { s: { n: { pattern: 'yyyy-mm-dd hh:mm' } } } : {}) };
  }));

  const days: PivotSpec = { id: 'weekly', title: 'Weekly visits', sheetId,
    range: { startRow: 0, endRow: grid.length - 1, startColumn: 0, endColumn: 1 },
    rowField: 2, columnField: null, valueField: 1, aggregate: 'sum', totals: true,
    dateGroups: [{ field: 0, name: 'Weeks', unit: 'days', interval: 7, range: { start, end: start + 8, fixedStart: true, fixedEnd: true } }],
  };
  const hours: PivotSpec = { ...days, id: 'hourly', title: 'Hourly visits',
    dateGroups: [{ field: 0, name: 'Hours', unit: 'hours' }],
  };
  const single: PivotSpec = { ...hours, id: 'single', title: 'One recorded visit', range: { ...hours.range, endRow: 1 } };
  const expectedDays = [['Weeks', 'Sum of Visits'], ['3/10/2025 - 3/16/2025', 16], ['3/17/2025 - 3/18/2025', 10], ['Grand total', 26]];
  const expectedHours = [['Hours', 'Sum of Visits'], ['9 AM', 14], ['10 AM', 12], ['Grand total', 26]];
  expect(buildPivot(grid, days)).toEqual(expectedDays);
  expect(buildPivot(grid, hours)).toEqual(expectedHours);

  const bytes = await exportXlsx(book, undefined, [days, hours, single]);
  const zip = await JSZip.loadAsync(bytes);
  expect(await zip.file('xl/pivotCache/pivotCacheDefinition1.xml')!.async('string')).toMatch(
    /<rangePr groupBy="days" [^>]+autoStart="0" autoEnd="0" groupInterval="7"\/>/,
  );
  expect(await zip.file('xl/pivotCache/pivotCacheDefinition2.xml')!.async('string')).toMatch(/<rangePr groupBy="hours" [^>]*startDate="2025-03-10T10:00:00"/);
  expect(await zip.file('xl/pivotCache/pivotCacheDefinition3.xml')!.async('string')).toContain(
    'startDate="2025-03-18T09:00:00" endDate="2025-03-18T09:00:00.001"',
  );
  const reopened = await importXlsx(bytes, 'visits-by-period.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  expect(reopened.value.pivots).toHaveLength(3);
  const [weekly, hourly] = reopened.value.pivots!;
  expect(weekly.dateGroups).toMatchObject(days.dateGroups!);
  expect(hourly.dateGroups).toMatchObject(hours.dateGroups!);
  expect(buildPivot(grid, weekly)).toEqual(expectedDays);
  expect(buildPivot(grid, hourly)).toEqual(expectedHours);
});

it('writes more than one editable PivotTable with source references, cache records, and actual worksheet values', async () => {
  const { book, pivot, second } = fixture();
  const bytes = await exportXlsx(book, undefined, [pivot, second]);
  const zip = await JSZip.loadAsync(bytes);
  const a = (part: string) => zip.file(part)!.async('string');
  expect(await a('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('<worksheetSource ref="C3:E9" sheet="Sales &amp; Costs"/>');
  expect(await a('xl/pivotCache/pivotCacheRecords1.xml')).toContain('count="6"');
  expect(await a('xl/pivotTables/pivotTable1.xml')).toContain('subtotal="average"');
  expect(await a('xl/pivotTables/pivotTable1.xml')).toContain('<item h="1" x="2"/>');
  expect(await a('xl/worksheets/_rels/sheet2.xml.rels')).toContain('Target="../pivotTables/pivotTable1.xml"');
  expect(await a('xl/worksheets/_rels/sheet3.xml.rels')).toContain('Target="../pivotTables/pivotTable2.xml"');
  expect(await a('xl/workbook.xml')).toContain('<pivotCache cacheId="2"');
  expect(book.sheetOrder).toHaveLength(1);

  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  expect(excel.getWorksheet('Average by group')?.getCell('B5').value).toBe(130 / 3);
  expect(excel.getWorksheet('Count by group')?.getCell('B5').value).toBe(6);
  const result = await importXlsx(bytes, 'edited.xlsx');
  if (!result.ok) throw new Error(result.error);
  expect(result.value.pivots).toMatchObject([
    { title: pivot.title, range: pivot.range, aggregate: 'average', columnField: 1, hiddenRows: ['Skip'], rowTotals: false, columnTotals: true },
    { title: second.title, range: second.range, aggregate: 'count', columnField: null },
  ]);
  expect(parseDocument(JSON.stringify(result.value))).toMatchObject({ ok: true });
  const again = await importXlsx(await exportXlsx(result.value.workbook, undefined, result.value.pivots), 'again.xlsx');
  if (!again.ok) throw new Error(again.error);
  expect(again.value.workbook.sheetOrder).toHaveLength(3);
  expect(again.value.pivots?.[0].destination?.range).toEqual(result.value.pivots?.[0].destination?.range);
});

it('keeps the cached output of an unsupported Excel pivot layout as cells', async () => {
  const { book, pivot } = fixture();
  const zip = await JSZip.loadAsync(await exportXlsx(book, undefined, [pivot]));
  const part = 'xl/pivotTables/pivotTable1.xml';
  const xml = await zip.file(part)!.async('string');
  zip.file(part, xml.replace('</pivotTableDefinition>', '<filters count="1"><filter fld="0" type="captionEqual" id="0" stringValue1="Hardware"/></filters></pivotTableDefinition>'));
  const result = await importXlsx(await zip.generateAsync({ type: 'arraybuffer' }), 'unsupported.xlsx');
  if (!result.ok) throw new Error(result.error);
  expect(result.value.pivots).toBeUndefined();
  expect(result.value.warnings).toContain('1 PivotTable(s) use an unsupported layout or source. Their saved results remain in the worksheet cells.');
  const [_, output] = result.value.workbook.sheetOrder;
  expect(result.value.workbook.sheets[output].cellData?.[4]?.[1]?.v).toBe(130 / 3);
});

it('summarizes numeric counts, product, sample and population statistics across subtotals and XLSX', async () => {
  const book = blankWorkbook('Measure statistics');
  const [sheetId] = book.sheetOrder;
  const sheet = book.sheets[sheetId];
  const source = [
    ['Group', 'City', 'Channel', 'Amount'],
    ['A', 'North', 'Web', 2], ['A', 'South', 'Web', 4], ['A', 'North', 'Store', 6],
    ['B', 'West', 'Web', 5], ['B', 'West', 'Web', '7'], ['B', 'West', 'Web', true],
    ['#DIV/0!', 'East', 'Store', null],
  ];
  for (const [r, values] of source.entries()) for (const [c, v] of values.entries()) {
    if (v !== null) (sheet.cellData![r] ??= {})[c] = { v };
  }
  const pivot: PivotSpec = {
    id: 'stats', title: 'Numeric summaries', sheetId, rowField: 0, additionalRowFields: [1], columnField: 2,
    valueField: 3, aggregate: 'countNums', totals: true, rowSubtotals: [{ field: 0, position: 'after' }],
    additionalMeasures: (['product', 'stdDev', 'stdDevp', 'var', 'varp'] as const).map(aggregate => ({ field: 3, aggregate })),
    range: { startRow: 0, endRow: source.length - 1, startColumn: 0, endColumn: 3 },
  };
  const summary = summarizePivot(source, pivot);
  expect(summary.output.find(row => row[0] === 'A Total')?.slice(-6)).toEqual([3, 48, 2, Math.sqrt(8 / 3), 4, 8 / 3]);
  const b = summary.output.findIndex(row => row[0] === 'B Total');
  expect(summary.output[b].slice(-6)).toEqual([1, 5, '#DIV/0!', 0, '#DIV/0!', 0]);
  const empty = summary.output.findIndex(row => row[0] === '#DIV/0!');
  expect(summary.output[empty].slice(-6)).toEqual([0, 0, '#DIV/0!', '#DIV/0!', '#DIV/0!', '#DIV/0!']);
  const grand = summary.output.at(-1)!.slice(-6);
  expect(grand.slice(0, 2)).toEqual([4, 240]);
  [Math.sqrt(35 / 12), Math.sqrt(35 / 16), 35 / 12, 35 / 16].forEach((value, index) => expect(grand[index + 2]).toBeCloseTo(value));

  const bytes = await exportXlsx(book, undefined, [pivot]);
  const exported = new ExcelJS.Workbook();
  await exported.xlsx.load(bytes);
  const output = exported.getWorksheet(pivot.title)!;
  const sampleColumn = summary.output[0].length - 3;
  expect(output.getCell(b + summary.headerRows, sampleColumn).value).toEqual({ error: '#DIV/0!' });
  expect(output.getCell(empty + summary.headerRows, 1).value).toBe('#DIV/0!');
  const imported = await importXlsx(bytes, 'statistics.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  expect(imported.value.pivots?.[0]).toMatchObject({ aggregate: 'countNums', additionalMeasures: pivot.additionalMeasures });
  expect(parseDocument(JSON.stringify(imported.value))).toMatchObject({ ok: true });
});

it('ranks and filters population variance with large values and a small spread', () => {
  const base = 1_000_000_000_000;
  const source = [
    ['Group', 'Category', 'Amount'],
    ['Narrow', 'Shop', base + 1], ['Narrow', 'Web', base + 2],
    ['Wide', 'Shop', base + 1], ['Wide', 'Web', base + 5],
  ];
  const layout = {
    rowField: 0, additionalRowFields: [1], columnField: null, valueField: 2, aggregate: 'varp' as const, totals: true,
    rowSubtotals: [{ field: 0, position: 'before' as const }],
    measureSorts: [{ field: 0, measure: 0, direction: 'descending' as const }],
  };
  expect(buildPivot(source, layout).filter(row => String(row[0]).endsWith(' Total'))).toEqual([
    ['Wide Total', null, 4], ['Narrow Total', null, 0.25],
  ]);
  expect(buildPivot(source, { ...layout, valueFilters: [{ field: 0, measure: 0, operator: 'valueGreaterThan', value: 1 }] }).at(-1))
    .toEqual(['Grand total', null, 4]);
});

it('round-trips multiple custom subtotals on outer row and column fields without changing measure totals', async () => {
  const book = blankWorkbook('Custom subtotal source');
  const [sheetId] = book.sheetOrder;
  const source = [
    ['Region', 'City', 'Mode', 'Product', 'Amount'],
    ['East', 'Metro', 'Road', 'A', 10], ['East', 'Metro', 'Sea', 'B', 30],
    ['East', 'River', 'Road', 'A', 2], ['East', 'River', 'Road', 'B', 8], ['West', 'Ridge', 'Road', 'A', 13],
  ];
  for (const [r, values] of source.entries()) for (const [c, v] of values.entries()) {
    (book.sheets[sheetId].cellData![r] ??= {})[c] = { v };
  }
  const rows: PivotSpec = {
    id: 'row-custom', title: 'Custom rows', sheetId, rowField: 0, additionalRowFields: [1], columnField: 2, additionalColumnFields: [3],
    valueField: 4, aggregate: 'max', totals: true,
    rowSubtotals: [{ field: 0, position: 'after', functions: ['count', 'average'] }],
    columnSubtotals: [{ field: 2, position: 'after' }],
    range: { startRow: 0, endRow: source.length - 1, startColumn: 0, endColumn: 4 },
  };
  const columns: PivotSpec = {
    ...rows, id: 'column-custom', title: 'Custom columns', rowSubtotals: undefined,
    columnSubtotals: [{ field: 2, position: 'after', functions: ['sum', 'countNums'] }],
  };
  const rowSummary = summarizePivot(source, rows);
  expect(rowSummary.output.find(row => row[0] === 'East Count')?.at(-1)).toBe(4);
  expect(rowSummary.output.find(row => row[0] === 'East Average')?.at(-1)).toBe(12.5);
  expect(rowSummary.output.find(row => row[0] === 'East Average')?.[rowSummary.output[0].indexOf('Road Total')]).toBeCloseTo(20 / 3);
  expect(rowSummary.output.at(-1)?.at(-1)).toBe(30);
  const columnSummary = summarizePivot(source, columns);
  expect(columnSummary.output.at(-1)?.[columnSummary.output[0].indexOf('Road Sum')]).toBe(33);
  expect(columnSummary.output.at(-1)?.[columnSummary.output[0].indexOf('Road Count Numbers')]).toBe(4);
  expect(columnSummary.output.at(-1)?.at(-1)).toBe(30);

  const bytes = await exportXlsx(book, undefined, [rows, columns]);
  const zip = await JSZip.loadAsync(bytes);
  const rowXml = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
  const columnXml = await zip.file('xl/pivotTables/pivotTable2.xml')!.async('string');
  expect(rowXml).toContain('countASubtotal="1" avgSubtotal="1"');
  expect(rowXml).toContain('<item t="countA"/><item t="avg"/>');
  expect(rowXml).toContain('<i t="countA">');
  expect(columnXml).toContain('sumSubtotal="1" countSubtotal="1"');
  expect(columnXml).toContain('<i t="count">');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  expect(excel.getWorksheet(columns.title)?.getCell('E2').value).toBe('Road Sum');
  const restored = await importXlsx(bytes, 'custom-subtotals.xlsx');
  if (!restored.ok) throw new Error(restored.error);
  expect(restored.value.pivots).toMatchObject([
    { rowSubtotals: rows.rowSubtotals, columnSubtotals: rows.columnSubtotals },
    { columnSubtotals: columns.columnSubtotals },
  ]);
  expect(buildPivot(source, restored.value.pivots![0])).toEqual(rowSummary.output);
  expect(buildPivot(source, restored.value.pivots![1])).toEqual(columnSummary.output);
});

it('places innermost custom subtotals after all groups and combines identical items across parents', async () => {
  const book = blankWorkbook('Inner subtotals');
  const [sheetId] = book.sheetOrder;
  const source = [
    ['Region', 'City', 'Amount'], ['East', 'Metro', 10], ['East', 'River', 20],
    ['West', 'Metro', 5], ['West', 'Coast', 30], ['West', 'Metro', 7],
  ];
  for (const [r, values] of source.entries()) for (const [c, v] of values.entries()) {
    (book.sheets[sheetId].cellData![r] ??= {})[c] = { v };
  }
  const rows: PivotSpec = {
    id: 'inner-rows', title: 'City rows', sheetId, rowField: 0, additionalRowFields: [1], columnField: null,
    valueField: 2, aggregate: 'sum', totals: true,
    rowSubtotals: [{ field: 0, position: 'after' }, { field: 1, position: 'after', functions: ['count', 'average'] }],
    range: { startRow: 0, endRow: source.length - 1, startColumn: 0, endColumn: 2 },
  };
  const columns: PivotSpec = {
    ...rows, id: 'inner-columns', title: 'City columns', rowField: null, additionalRowFields: undefined, rowSubtotals: undefined,
    columnField: 0, additionalColumnFields: [1], columnSubtotals: [{ field: 1, position: 'after', functions: ['count'] }],
  };
  const rowSummary = buildPivot(source, rows);
  expect(rowSummary.slice(-8)).toEqual([
    ['West Total', null, 42], [null, 'Metro Count', 3], [null, 'Metro Average', 22 / 3],
    [null, 'River Count', 1], [null, 'River Average', 20], [null, 'Coast Count', 1], [null, 'Coast Average', 30], ['Grand total', null, 72],
  ]);
  const columnSummary = buildPivot(source, columns);
  expect(columnSummary[0].slice(-4)).toEqual(['Metro Count', 'River Count', 'Coast Count', 'Grand total']);
  expect(columnSummary[1].slice(-4)).toEqual([3, 1, 1, 72]);

  const bytes = await exportXlsx(book, undefined, [rows, columns]);
  const zip = await JSZip.loadAsync(bytes);
  const rowXml = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
  const columnXml = await zip.file('xl/pivotTables/pivotTable2.xml')!.async('string');
  expect(rowXml).toContain('<i t="countA"><x v="1048832"/><x v="0"/></i>');
  expect(columnXml).toContain('<i t="countA"><x v="1048832"/><x v="0"/></i>');
  const restored = await importXlsx(bytes, 'inner.xlsx');
  if (!restored.ok) throw new Error(restored.error);
  expect(restored.value.pivots).toMatchObject([{ rowSubtotals: rows.rowSubtotals }, { columnSubtotals: columns.columnSubtotals }]);
  expect(buildPivot(source, restored.value.pivots![0])).toEqual(rowSummary);
  expect(buildPivot(source, restored.value.pivots![1])).toEqual(columnSummary);
});

it('applies case-insensitive label conditions, ranges, and Excel wildcard escapes', () => {
  const tests: [PivotLabelOperator, string, string, boolean, string?][] = [
    ['captionEqual', 'R*i?', 'rIVeR', false],
    ['captionEqual', 'R*?er', 'rIVeR', true],
    ['captionNotEqual', 'E*', 'east', false],
    ['captionBeginsWith', 'a~*', 'A*B', true],
    ['captionNotBeginsWith', 'a', 'A*B', false],
    ['captionEndsWith', '~?', 'Question?', true],
    ['captionNotEndsWith', '??', 'Q1', false],
    ['captionContains', '~', 'price~5', true],
    ['captionContains', 'café', 'Café total', true],
    ['captionNotContains', 'ret', 'Trade', true],
    ['captionGreaterThan', 'Bravo', 'charlie', true],
    ['captionGreaterThanOrEqual', 'Bravo', 'BRAVO', true],
    ['captionLessThan', 'Bravo', 'bravo', false],
    ['captionLessThanOrEqual', 'Bravo', 'alpha', true],
    ['captionBetween', 'a', 'b', true, 'B'],
    ['captionNotBetween', 'a', 'b', false, 'B'],
  ];
  for (const [operator, text, caption, matches, end] of tests) {
    expect(selectedPivotLabel({ field: 0, operator, text, end })(caption), operator).toBe(matches);
  }
});

it('applies every absolute date condition to whole days or exact timestamps', () => {
  const values = [45350.5, 45351, 45351.5, 45352, 45352.5, 45353, null, '2024-02-29', false];
  const cases: [PivotDateOperator, number[], number[], number?][] = [
    ['dateEqual', [1, 2], [1]],
    ['dateNotEqual', [0, 3, 4, 5], [0, 2, 3, 4, 5]],
    ['dateOlderThan', [0], [0]],
    ['dateOlderThanOrEqual', [0, 1, 2], [0, 1]],
    ['dateNewerThan', [3, 4, 5], [2, 3, 4, 5]],
    ['dateNewerThanOrEqual', [1, 2, 3, 4, 5], [1, 2, 3, 4, 5]],
    ['dateBetween', [1, 2, 3, 4], [1, 2, 3], 45352],
    ['dateNotBetween', [0, 5], [0, 4, 5], 45352],
  ];
  for (const [operator, byDay, byTime, end] of cases) for (const wholeDay of [true, false]) {
    const matches = selectedPivotDate({ field: 0, operator, value: 45351, end, wholeDay });
    expect(values.map((value, index) => matches(value) ? index : -1).filter(index => index >= 0), operator)
      .toEqual(wholeDay ? byDay : byTime);
  }
  const oneSecond = 45351 + 1 / 86400;
  const match = selectedPivotDate({ field: 0, operator: 'dateEqual', value: oneSecond, wholeDay: false });
  expect(match(oneSecond + 1e-10)).toBe(true);
  expect(match(oneSecond + 1 / 86_400_000)).toBe(false);
});

it.each([DateSystem.Date1900, DateSystem.Date1904])('applies relative date periods at leap, week, month, quarter, and year boundaries (%s)', dateSystem => {
  const today = new Date(2024, 1, 29, 20, 30);
  const serial = (value: string) => numfmt.parseDate(value, { dateSystem })!.v;
  const cases: [PivotDatePeriod, string, string][] = [
    ['yesterday', '2024-02-28', '2024-02-29'], ['today', '2024-02-29', '2024-03-01'], ['tomorrow', '2024-03-01', '2024-03-02'],
    ['lastWeek', '2024-02-18', '2024-02-25'], ['thisWeek', '2024-02-25', '2024-03-03'], ['nextWeek', '2024-03-03', '2024-03-10'],
    ['lastMonth', '2024-01-01', '2024-02-01'], ['thisMonth', '2024-02-01', '2024-03-01'], ['nextMonth', '2024-03-01', '2024-04-01'],
    ['lastQuarter', '2023-10-01', '2024-01-01'], ['thisQuarter', '2024-01-01', '2024-04-01'], ['nextQuarter', '2024-04-01', '2024-07-01'],
    ['lastYear', '2023-01-01', '2024-01-01'], ['thisYear', '2024-01-01', '2025-01-01'], ['nextYear', '2025-01-01', '2026-01-01'],
    ['yearToDate', '2024-01-01', '2024-03-01'],
  ];
  for (const [operator, first, afterLast] of cases) {
    const matches = selectedPivotDate({ field: 0, operator }, dateSystem, today);
    const start = serial(first), until = serial(afterLast);
    expect([start - 0.25, start, until - 0.25, until, null, first].map(matches), operator)
      .toEqual([false, true, true, false, false, false]);
  }
  for (let month = 1; month <= 12; month++) {
    const day = `${String(month).padStart(2, '0')}-24`;
    const matchMonth = selectedPivotDate({ field: 0, operator: `M${month}` as PivotDatePeriod }, dateSystem, today);
    const matchQuarter = selectedPivotDate({ field: 0, operator: `Q${Math.ceil(month / 3)}` as PivotDatePeriod }, dateSystem, today);
    expect(matchMonth(serial(`2020-${day}`))).toBe(true);
    expect(matchMonth(serial(`2021-${day}`) + 0.5)).toBe(true);
    for (const nonmatching of [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12].filter(item => item !== month)) {
      const serialOtherMonth = serial(`2021-${String(nonmatching).padStart(2, '0')}-01`);
      expect(matchMonth(serialOtherMonth)).toBe(false);
      expect(matchQuarter(serialOtherMonth)).toBe(Math.ceil(nonmatching / 3) === Math.ceil(month / 3));
    }
  }
});

it('exchanges dynamic date conditions and recalculates them against the current calendar', async () => {
  const book = blankWorkbook('Relative dates');
  const [sheetId] = book.sheetOrder;
  const sheet = book.sheets[sheetId];
  const source = [['Ordered', 'Amount'], [45350.5, 15], [45351.75, 22], [45352.25, 34]];
  for (const [r, values] of source.entries()) for (const [c, v] of values.entries()) {
    (sheet.cellData![r] ??= {})[c] = { v, ...(r && c === 0 ? { s: { n: { pattern: 'yyyy-mm-dd hh:mm:ss' } } } : {}) };
  }
  const pivot: PivotSpec = {
    id: 'today', title: 'Orders today', sheetId, rowField: 0, columnField: null, valueField: 1, aggregate: 'sum', totals: true,
    range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 }, dateFilters: [{ field: 0, operator: 'today' }],
  };
  vi.useFakeTimers({ toFake: ['Date'] });
  try {
    vi.setSystemTime(new Date(2024, 1, 29, 12));
    const bytes = await exportXlsx(book, undefined, [pivot]);
    const zip = await JSZip.loadAsync(bytes);
    const part = 'xl/pivotTables/pivotTable1.xml';
    const definition = await zip.file(part)!.async('string');
    expect(definition).toContain('type="today" evalOrder="-1"');
    expect(definition).toContain('<dynamicFilter type="today"/>');
    const excel = new ExcelJS.Workbook();
    await excel.xlsx.load(bytes);
    expect(excel.getWorksheet(pivot.title)?.getCell('B3').value).toBe(22);
    const imported = await importXlsx(bytes, 'relative.xlsx');
    if (!imported.ok) throw new Error(imported.error);
    const restored = imported.value.pivots![0];
    expect(restored.dateFilters).toEqual(pivot.dateFilters);
    expect(parseDocument(JSON.stringify(imported.value))).toMatchObject({ ok: true, value: { pivots: [{ dateFilters: pivot.dateFilters }] } });
    vi.setSystemTime(new Date(2024, 2, 1, 12));
    expect(buildPivot(source, restored).at(-1)?.at(-1)).toBe(34);
    zip.file(part, definition.replace('<dynamicFilter type="today"/>', '<dynamicFilter type="yesterday"/>'));
    const mismatch = await importXlsx(await zip.generateAsync({ type: 'arraybuffer' }), 'mismatch.xlsx');
    expect(mismatch).toMatchObject({ ok: true, value: { warnings: expect.arrayContaining([
      '1 PivotTable(s) use an unsupported layout or source. Their saved results remain in the worksheet cells.',
    ]) } });
  } finally {
    vi.useRealTimers();
  }
});

it.each([DateSystem.Date1900, DateSystem.Date1904])('filters both axes before ranking and exchanges native PivotTable date criteria (%s)', async dateSystem => {
  const book = blankWorkbook('Dated workbook');
  book.dateSystem = dateSystem;
  const [sheetId] = book.sheetOrder;
  const february = dateSystem === DateSystem.Date1904 ? 43889 : 45351;
  const march = february + 1;
  const source = [
    ['Ordered', 'Shipped', 'Amount'],
    [february - 1, march + 0.5, 100],
    [february, march + 0.5, 10],
    [march + 0.75, march + 0.5, 20],
    [march + 0.75, march + 0.75, 500],
    [march + 1, march + 0.5, 1_000],
    [null, march + 0.5, 2_000],
  ];
  const sheet = book.sheets[sheetId];
  for (const [r, cells] of source.entries()) for (const [c, v] of cells.entries()) if (v !== null) {
    (sheet.cellData![r] ??= {})[c] = { v, ...(r && c < 2 ? { s: { n: { pattern: 'yyyy-mm-dd hh:mm:ss' } } } : {}) };
  }
  const dateFilters: PivotSpec['dateFilters'] = [
    { field: 0, operator: 'dateBetween', value: february, end: march, wholeDay: true },
    { field: 1, operator: 'dateEqual', value: march + 0.5, wholeDay: false },
  ];
  const pivot: PivotSpec = {
    id: 'dated', title: 'Filtered dates', sheetId, rowField: 0, columnField: 1, valueField: 2, aggregate: 'sum', totals: true,
    range: { startRow: 0, endRow: source.length - 1, startColumn: 0, endColumn: 2 }, dateFilters,
    valueFilters: [{ field: 0, operator: 'count', measure: 0, value: 1 }],
  };
  const { output, numberFormat } = summarizePivot(source, pivot, dateSystem);
  expect(output).toEqual([['Ordered', '2024-03-01 12:00:00.000', 'Grand total'], [march + 0.75, 20, 20], ['Grand total', 20, 20]]);
  expect(numberFormat(1, 0)).toBe('yyyy-mm-dd hh:mm:ss.000');
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const zip = await JSZip.loadAsync(bytes);
  const part = 'xl/pivotTables/pivotTable1.xml';
  const definition = await zip.file(part)!.async('string');
  expect(definition).toContain('multipleFieldFilters="1"');
  expect(definition).toContain(`<customFilter operator="greaterThanOrEqual" val="${february}"/><customFilter operator="lessThanOrEqual" val="${march}"/>`);
  expect(definition).toContain('useWholeDay="1"');
  expect(definition).toContain(`<customFilter operator="equal" val="${march + 0.5}"/>`);
  const cache = await zip.file('xl/pivotCache/pivotCacheDefinition1.xml')!.async('string');
  expect(cache).toContain('containsDate="1" containsNonDate="0" minDate="2024-02-28T00:00:00" maxDate="2024-03-02T00:00:00"');
  expect(cache).toContain('<d v="2024-03-01T18:00:00"/>');
  expect(cache).toContain('<d v="2024-03-01T12:00:00"/>');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  expect(excel.getWorksheet(pivot.title)?.getCell('B3').value).toBe(20);
  const imported = await importXlsx(bytes, 'dates.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  expect(imported.value.workbook.dateSystem).toBe(dateSystem);
  expect(imported.value.pivots?.[0]).toMatchObject({ dateFilters, valueFilters: pivot.valueFilters });
  expect(parseDocument(JSON.stringify(imported.value))).toMatchObject({ ok: true, value: { pivots: [{ dateFilters }] } });

  // The other producer may store an exclusive lower comparison in dateBetween.
  zip.file(part, definition.replace('operator="greaterThanOrEqual"', 'operator="greaterThan"'));
  const exclusive = await importXlsx(await zip.generateAsync({ type: 'arraybuffer' }), 'exclusive.xlsx');
  if (!exclusive.ok) throw new Error(exclusive.error);
  expect(exclusive.value.pivots?.[0]?.dateFilters?.[0]).toMatchObject({ excludeStart: true });
  const exclusiveLayout = { ...exclusive.value.pivots![0], valueFilters: undefined };
  expect(buildPivot(source, exclusiveLayout).at(-1)?.at(-1)).toBe(20);
  zip.file(part, definition.replace('useWholeDay="1"', 'useWholeDay="maybe"'));
  const malformed = await importXlsx(await zip.generateAsync({ type: 'arraybuffer' }), 'malformed-date-filter.xlsx');
  if (!malformed.ok) throw new Error(malformed.error);
  expect(malformed.value.pivots).toBeUndefined();
  expect(malformed.value.warnings).toContain('1 PivotTable(s) use an unsupported layout or source. Their saved results remain in the worksheet cells.');
});

it('round-trips editable Excel label filters on both axes together with item filters', async () => {
  const { book, pivot } = fixture();
  pivot.labelFilters = [
    { field: 0, operator: 'captionEndsWith', text: 'WARE' },
    { field: 1, operator: 'captionBetween', text: 'Q1', end: 'Q1' },
  ];
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const zip = await JSZip.loadAsync(bytes);
  const part = 'xl/pivotTables/pivotTable1.xml';
  const xml = await zip.file(part)!.async('string');
  expect(xml).toContain('multipleFieldFilters="1"');
  expect(xml).toContain('<customFilter operator="equal" val="*WARE"/>');
  expect(xml).toContain('<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="Q1"/><customFilter operator="lessThanOrEqual" val="Q1"/>');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const grid = excel.getWorksheet(pivot.title)!;
  expect(grid.getCell('A3').value).toBe('Hardware');
  expect(grid.getCell('B3').value).toBe(15);
  expect(grid.getCell('A4').value).toBe('Grand total');
  expect(grid.getCell('B4').value).toBe(15);
  const loaded = await importXlsx(bytes, 'filtered.xlsx');
  if (!loaded.ok) throw new Error(loaded.error);
  expect(loaded.value.pivots?.[0]).toMatchObject({ hiddenRows: ['Skip'], labelFilters: pivot.labelFilters });
  const native = parseDocument(JSON.stringify(loaded.value));
  expect(native).toMatchObject({ ok: true, value: { pivots: [{ labelFilters: pivot.labelFilters }] } });
  const incoming = loaded.value.pivots![0];
  incoming.labelFilters![0] = { field: 0, operator: 'captionContains', text: 'vice' };
  const edited = await exportXlsx(loaded.value.workbook, undefined, [incoming]);
  await excel.xlsx.load(edited);
  expect(excel.getWorksheet(pivot.title)!.getCell('A3').value).toBe('Services');
  expect(excel.getWorksheet(pivot.title)!.getCell('B4').value).toBe(100);
});

it('ranks siblings by their measure, retains ties, and recalculates weighted totals', () => {
  const rows = [
    ['Area', 'Product', 'Amount'],
    ['East', 'A', 20], ['East', 'A', 10], ['East', 'B', 30], ['East', 'C', 30], ['East', 'Skip', 500],
    ['West', 'A', 100], ['West', 'B', 40], ['West', 'A', 20],
  ];
  const { pivot } = fixture();
  const layout = {
    ...pivot, additionalRowFields: [1], columnField: null, hiddenRows: undefined,
    hiddenRowItems: [{ field: 1, items: ['Skip'] }],
    rowSubtotals: [{ field: 0, position: 'after' as const }],
    measureSorts: [{ field: 1, measure: 0, direction: 'descending' as const }],
    valueFilters: [{ field: 1, measure: 0, operator: 'count' as const, value: 1 }],
  };
  expect(buildPivot(rows, layout)).toEqual([
    ['Area', 'Product', 'Average of Amount'],
    ['East', 'B', 30], ['East', 'C', 30], ['East Total', null, 30],
    ['West', 'A', 60], ['West Total', null, 60],
    ['Grand total', null, 45],
  ]);
  rows[3][2] = 100;
  expect(buildPivot(rows, { ...layout, valueFilters: [{ ...layout.valueFilters[0], value: 2 }] }).slice(1, 3))
    .toEqual([['East', 'B', 100], ['East', 'C', 30]]);
});

it('uses the new subtotals when applying each successive value filter', () => {
  const { pivot } = fixture();
  const rows = [['Group', 'Month', 'Net'], ['A', 'Jan', 100], ['A', 'Feb', 3], ['B', 'Jan', 1], ['B', 'Feb', 95]];
  const row = { field: 0, measure: 0, operator: 'count' as const, value: 1 };
  const column = { field: 1, measure: 0, operator: 'count' as const, value: 1, bottom: true };
  expect(buildPivot(rows, { ...pivot, aggregate: 'sum', valueFilters: [row, column] }).slice(1))
    .toEqual([['A', 3], ['Grand total', 3]]);
  expect(buildPivot(rows, { ...pivot, aggregate: 'sum', valueFilters: [column, row] }).slice(1))
    .toEqual([['B', 95], ['Grand total', 95]]);
});

it('ranks by cumulative percent or sum and exchanges the native rank settings', async () => {
  const { book, pivot } = fixture();
  const rows = [['Group', 'Period', 'Net'], ['A', 'Q1', 70], ['B', 'Q1', 20], ['C', 'Q1', 10]];
  const sheet = book.sheets[pivot.sheetId];
  rows.forEach((row, r) => row.forEach((v, c) => { sheet.cellData![r + 2][c + 2] = { v }; }));
  const grouped = { ...pivot, columnField: null, aggregate: 'sum' as const, range: { ...pivot.range, endRow: 5 } };
  const percent = { field: 0, measure: 0, operator: 'percent' as const, value: 75 };
  const sum = { field: 0, measure: 0, operator: 'sum' as const, value: 25, bottom: true };
  expect(buildPivot(rows, { ...grouped, valueFilters: [percent] }).slice(1))
    .toEqual([['A', 70], ['B', 20], ['Grand total', 90]]);
  expect(buildPivot(rows, { ...grouped, valueFilters: [sum] }).slice(1))
    .toEqual([['B', 20], ['C', 10], ['Grand total', 30]]);
  expect(buildPivot(rows, { ...grouped, valueFilters: [{ ...percent, value: 100 }] }).at(-1)).toEqual(['Grand total', 100]);
  expect(buildPivot(rows, { ...grouped, valueFilters: [{ ...percent, value: 0 }] })).toHaveLength(2);
  const bytes = await exportXlsx(book, undefined, [
    { ...grouped, valueFilters: [percent] }, { ...grouped, id: 'sum-ranking', title: 'Bottom sum', valueFilters: [sum] },
  ]);
  const parts = await JSZip.loadAsync(bytes);
  expect(await parts.file('xl/pivotTables/pivotTable1.xml')!.async('string')).toContain('<top10 percent="1" val="75" filterVal="75"/>');
  expect(await parts.file('xl/pivotTables/pivotTable2.xml')!.async('string')).toContain('<top10 top="0" val="25" filterVal="25"/>');
  const result = await importXlsx(bytes, 'ranked.xlsx');
  if (!result.ok) throw new Error(result.error);
  expect(result.value.pivots?.map(pivot => pivot.valueFilters)).toEqual([[percent], [sum]]);
});

it('preserves native comparison filters, bottom-item selection, and measure sort across XLSX', async () => {
  const { book, pivot } = fixture();
  const cells = book.sheets[pivot.sheetId].cellData!;
  cells[2][5] = { v: 'Access' };
  for (let r = 3; r <= 8; r++) cells[r][5] = { v: 'Public' };
  cells[9] = { 2: { v: 'Hardware' }, 3: { v: 'Q1' }, 4: { v: 200 }, 5: { v: 'Private' } };
  pivot.range = { ...pivot.range, endRow: 9, endColumn: 5 };
  pivot.hiddenSourceItems = [{ field: 3, items: ['Private'] }];
  pivot.valueFilters = [
    { field: 0, measure: 0, operator: 'valueBetween', value: 50, end: 75 },
    { field: 1, measure: 0, operator: 'count', value: 1, bottom: true },
  ];
  pivot.measureSorts = [{ field: 0, measure: 0, direction: 'descending' }];
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(xml).toContain('measureFilter="1" sortType="descending"');
  expect(xml).toContain('<reference field="4294967294" count="1" selected="0"><x v="0"/>');
  expect(xml).toContain('<top10 top="0" val="1" filterVal="1"/>');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const grid = excel.getWorksheet(pivot.title)!;
  expect(grid.getCell('A3').value).toBe('Services');
  expect(grid.getCell('B4').value).toBe(20);
  const loaded = await importXlsx(bytes, 'value-filtered.xlsx');
  if (!loaded.ok) throw new Error(loaded.error);
  expect(loaded.value.pivots?.[0]).toMatchObject({
    valueFilters: pivot.valueFilters, measureSorts: pivot.measureSorts, hiddenSourceItems: pivot.hiddenSourceItems,
  });
  expect(parseDocument(JSON.stringify(loaded.value))).toMatchObject({ ok: true, value: { pivots: [{ valueFilters: pivot.valueFilters }] } });
});

it('retains imported item order when new categories appear, with independent measure sorting on nested items', async () => {
  const { book, pivot } = fixture();
  const rows = [['Group', 'Period', 'Net'], ['Hardware', 'Q1', 9], ['New', 'Q1', 10], ['Services', 'Q2', 20], ['Services', 'Q1', 100]];
  const data = book.sheets[pivot.sheetId].cellData!;
  rows.forEach((row, r) => row.forEach((v, c) => { data[r + 2][c + 2] = { v }; }));
  pivot.range = { ...pivot.range, endRow: 6 };
  pivot.additionalRowFields = [1];
  pivot.columnField = null;
  pivot.axisItemOrder = [{ field: 0, items: ['Services', 'Hardware'] }, { field: 1, items: ['Q2', 'Q1'] }];
  pivot.measureSorts = [{ field: 1, measure: 0, direction: 'descending' }];
  expect(buildPivot(rows, pivot).slice(1, -1)).toEqual([
    ['Services', 'Q1', 100], ['Services', 'Q2', 20], ['Hardware', 'Q1', 9], ['New', 'Q1', 10],
  ]);
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const result = await importXlsx(bytes, 'ordered.xlsx');
  if (!result.ok) throw new Error(result.error);
  expect(result.value.pivots?.[0]).toMatchObject({
    axisItemOrder: [{ field: 0, items: ['Services', 'Hardware', 'New'] }, { field: 1, items: ['Q2', 'Q1'] }],
    measureSorts: pivot.measureSorts,
  });
});

it('shows percentages of the row, column, and grand totals with weighted measures on either axis', () => {
  const { pivot } = fixture();
  const rows = [['Group', 'Period', 'Net'], ['A', 'Q1', 10], ['A', 'Q1', 30], ['A', 'Q2', 20], ['B', 'Q1', 40]];
  const layout = {
    ...pivot, rowTotals: true, hiddenRows: undefined, valueDisplay: 'percentOfTotal' as const,
    additionalMeasures: [
      { field: 2, aggregate: 'sum' as const, display: 'percentOfRow' as const },
      { field: 2, aggregate: 'sum' as const, display: 'percentOfCol' as const },
      { field: 2, aggregate: 'sum' as const },
    ],
  };
  const { output, numberFormat } = summarizePivot(rows, layout);
  expect(output[1]).toEqual(['A', 0.8, 2 / 3, 0.5, 40, 0.8, 1 / 3, 1, 20, 0.8, 1, 0.6, 60]);
  expect(output[2]).toEqual(['B', 1.6, 1, 0.5, 40, null, null, null, null, 1.6, 1, 0.4, 40]);
  expect(output[3]).toEqual(['Grand total', 80 / 3 / 25, 0.8, 1, 80, 0.8, 0.2, 1, 20, 1, 1, 1, 100]);
  expect([numberFormat(0, 1), numberFormat(1, 1), numberFormat(1, 4)]).toEqual([undefined, '0.00%', undefined]);
  const vertical = summarizePivot(rows, { ...layout, rowMeasurePosition: 1 });
  expect(vertical.output.slice(1, 5).map(row => row.slice(2))).toEqual([
    [0.8, 0.8, 0.8], [2 / 3, 1 / 3, 1], [0.5, 1, 0.6], [40, 20, 60],
  ]);
  expect([vertical.numberFormat(1, 2), vertical.numberFormat(4, 2), vertical.numberFormat(9, 2)])
    .toEqual(['0.00%', undefined, '0.00%']);
});

it('exports editable Excel Show Values As settings and numeric percentage cells', async () => {
  const { book, pivot } = fixture();
  pivot.valueDisplay = 'percentOfCol';
  pivot.additionalMeasures = [{ field: 2, aggregate: 'sum', name: 'Share of all', display: 'percentOfTotal' }];
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const xml = await (await JSZip.loadAsync(bytes)).file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(xml).toContain('showDataAs="percentOfCol" numFmtId="10"');
  expect(xml).toContain('showDataAs="percentOfTotal" numFmtId="10"');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const sheet = excel.getWorksheet(pivot.title)!;
  expect(sheet.getCell('B4').value).toBeCloseTo(15 / (130 / 3));
  expect(sheet.getCell('C4').value).toBeCloseTo(30 / 180);
  expect(sheet.getCell('C4').numFmt).toBe('0.00%');
  const copy = await importXlsx(bytes, 'value-display.xlsx');
  if (!copy.ok) throw new Error(copy.error);
  expect(copy.value.pivots?.[0]).toMatchObject({ valueDisplay: pivot.valueDisplay, additionalMeasures: pivot.additionalMeasures });
  copy.value.pivots![0].valueDisplay = undefined;
  const normal = new ExcelJS.Workbook();
  await normal.xlsx.load(await exportXlsx(copy.value.workbook, undefined, copy.value.pivots));
  expect(normal.getWorksheet(pivot.title)!.getCell('B4').value).toBe(15);
  expect(normal.getWorksheet(pivot.title)!.getCell('B4').numFmt).toBeUndefined();
  expect(normal.getWorksheet(pivot.title)!.getCell('C4').numFmt).toBe('0.00%');
});

it('calculates PivotTable Index and round-trips its numeric values and native display setting', async () => {
  const { book, pivot, grid } = fixture();
  pivot.aggregate = 'sum';
  pivot.valueDisplay = 'index';
  pivot.rowTotals = true;
  pivot.additionalMeasures = [{ field: 2, aggregate: 'sum', display: 'percentOfTotal' }];
  const { output, numberFormat } = summarizePivot(grid, pivot);
  expect(output.slice(1)).toEqual([
    ['Hardware', 9 / 13, 1 / 6, 1.8, 1 / 6, 1, 1 / 3],
    ['Services', 15 / 13, 5 / 9, 0.6, 1 / 9, 1, 2 / 3],
    ['Grand total', 1, 13 / 18, 1, 5 / 18, 1, 1],
  ]);
  expect([numberFormat(1, 1), numberFormat(1, 2)]).toEqual(['#,##0.00', '0.00%']);
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const xml = await (await JSZip.loadAsync(bytes)).file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(xml).toContain('showDataAs="index" numFmtId="4"');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const sheet = excel.getWorksheet(pivot.title)!;
  expect(sheet.getCell('B4').value).toBeCloseTo(9 / 13);
  expect(sheet.getCell('B4').numFmt).toBe('#,##0.00');
  expect(sheet.getCell('C4').numFmt).toBe('0.00%');
  const copy = await importXlsx(bytes, 'index-display.xlsx');
  if (!copy.ok) throw new Error(copy.error);
  const imported = copy.value.pivots![0];
  expect(imported).toMatchObject({ valueDisplay: 'index', additionalMeasures: pivot.additionalMeasures });
  expect(buildPivot(grid, imported)).toEqual(output);

  const zeroTotal = summarizePivot([['Group', 'Period', 'Net'], ['Hardware', 'Q1', 10], ['Hardware', 'Q2', -10],
    ['Services', 'Q1', 5]], { ...pivot, additionalMeasures: undefined });
  expect(zeroTotal.output[1]).toEqual(['Hardware', '#DIV/0!', '#DIV/0!', '#DIV/0!']);
  expect(zeroTotal.output[2][2]).toBeNull();
});

it('writes zero-denominator percentages as native Excel errors', async () => {
  const { book, pivot } = fixture();
  pivot.valueDisplay = 'percentOfTotal';
  pivot.columnField = null;
  pivot.aggregate = 'sum';
  pivot.range = { ...pivot.range, endRow: 4 };
  book.sheets[pivot.sheetId].cellData![4][4] = { v: -9 };
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(await exportXlsx(book, undefined, [pivot]));
  expect(excel.getWorksheet(pivot.title)!.getCell('B2').value).toEqual({ error: '#DIV/0!' });
});

it('accumulates PivotTable running totals in displayed order on either axis and preserves the base field in XLSX', async () => {
  const { book, pivot } = fixture();
  pivot.aggregate = 'sum';
  pivot.rowTotals = true;
  pivot.valueDisplay = 'runTotal';
  pivot.valueBaseField = 1;
  pivot.additionalMeasures = [{ field: 2, aggregate: 'sum', display: 'runTotal', baseField: 0 }];
  pivot.axisItemOrder = [{ field: 1, items: ['Q2', 'Q1'] }];
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const xml = await (await JSZip.loadAsync(bytes)).file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(xml).toContain('showDataAs="runTotal" baseField="1" baseItem="0"');
  expect(xml).toContain('showDataAs="runTotal" baseField="0" baseItem="0"');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const sheet = excel.getWorksheet(pivot.title)!;
  const values = (row: number) => Array.from({ length: 7 }, (_, column) => sheet.getRow(row).getCell(column + 1).value);
  expect(values(4)).toEqual(['Hardware', 30, 30, 60, 30, null, 60]);
  expect(values(5)).toEqual(['Services', 20, 50, 120, 130, null, 180]);
  expect(sheet.getCell('B6').value).toBe(50);
  expect(sheet.getCell('D6').value).toBe(180);
  expect(sheet.getCell('E6').value).toBeNull();
  const copy = await importXlsx(bytes, 'running-total.xlsx');
  if (!copy.ok) throw new Error(copy.error);
  expect(copy.value.pivots?.[0]).toMatchObject({
    valueDisplay: 'runTotal', valueBaseField: 1, additionalMeasures: pivot.additionalMeasures,
  });
});

it('keeps running totals separate by parent, opposite axis member, and measure', () => {
  const { pivot } = fixture();
  const rows = [
    ['Region', 'Product', 'Month', 'Amount'],
    ['North', 'A', 'Jan', 10], ['North', 'A', 'Feb', 30], ['North', 'B', 'Feb', 15],
    ['South', 'A', 'Jan', 40], ['South', 'B', 'Jan', 8],
  ];
  const layout = {
    ...pivot, valueField: 3, columnField: 2, aggregate: 'sum' as const, rowTotals: true,
    valueDisplay: 'runTotal' as const, valueBaseField: 1,
    additionalRowFields: [1], rowMeasurePosition: 2,
    rowSubtotals: [{ field: 0, position: 'after' as const }],
    additionalMeasures: [{ field: 3, aggregate: 'sum' as const, name: 'By month', display: 'runTotal' as const, baseField: 2 }],
  };
  const output = buildPivot(rows, layout);
  expect(output.slice(1, 7).map(row => row.slice(3))).toEqual([
    [10, 30, 40], [10, 40, null], [10, 45, 55], [null, 15, null], [null, null, null], [10, 55, null],
  ]);
  expect(output.slice(7).map(row => row.slice(3))).toEqual([
    [40, null, 40], [40, 40, null], [48, null, 48], [8, 8, null], [null, null, null], [48, 48, null],
    [null, null, null], [58, 103, null],
  ]);
  expect(buildPivot(rows, { ...layout, valueBaseField: 3 })[1].slice(-3)).toEqual(['#N/A', '#N/A', '#N/A']);
});

it('preserves Excel’s running percentages and both rank directions with their base fields', async () => {
  const { book, pivot, grid } = fixture();
  pivot.aggregate = 'sum';
  pivot.rowTotals = true;
  pivot.valueDisplay = 'percentOfRunningTotal';
  pivot.valueBaseField = 0;
  pivot.additionalMeasures = [
    { field: 2, aggregate: 'sum', display: 'rankAscending', baseField: 0 },
    { field: 2, aggregate: 'sum', display: 'rankDescending', baseField: 0 },
  ];
  const output = buildPivot(grid, pivot);
  expect(output.slice(1)).toEqual([
    ['Hardware', 3 / 13, 1, 2, 0.6, 2, 1, 1 / 3, 1, 2],
    ['Services', 1, 2, 1, 1, 1, 2, 1, 2, 1],
    ['Grand total', ...Array(9).fill(null)],
  ]);
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const xml = await (await JSZip.loadAsync(bytes)).file('xl/pivotTables/pivotTable1.xml')!.async('string');
  for (const display of ['percentOfRunningTotal', 'rankAscending', 'rankDescending']) {
    expect(xml).toContain(`pivotShowAs="${display}"`);
  }
  expect(xml).not.toContain('showDataAs');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  expect(excel.getWorksheet(pivot.title)!.getCell('B4').numFmt).toBe('0.00%');
  const copy = await importXlsx(bytes, 'extended-display.xlsx');
  if (!copy.ok) throw new Error(copy.error);
  const imported = copy.value.pivots![0];
  expect(imported).toMatchObject({
    valueDisplay: pivot.valueDisplay, valueBaseField: pivot.valueBaseField, additionalMeasures: pivot.additionalMeasures,
  });
  expect(buildPivot(grid, imported)).toEqual(output);

  const ties = [['Group', 'Period', 'Net'], ['A', 'Q1', 10], ['B', 'Q1', 10], ['C', 'Q1', 20], ['D', 'Q2', 30]];
  const ranked = buildPivot(ties, { ...pivot, valueDisplay: 'rankAscending', additionalMeasures: undefined });
  expect(ranked.slice(1, 5).map(row => row[1])).toEqual([1, 1, 2, null]);
  const zeroTotal = buildPivot([['Group', 'Period', 'Net'], ['A', 'Q1', -5], ['B', 'Q1', 5]], { ...pivot, additionalMeasures: undefined });
  expect(zeroTotal.slice(1, 3).map(row => row[1])).toEqual(['#DIV/0!', '#DIV/0!']);
});

it('compares PivotTable items by fixed, previous, and next references in display order', async () => {
  const { book, pivot, grid } = fixture();
  pivot.aggregate = 'sum';
  pivot.rowTotals = true;
  pivot.valueDisplay = 'difference';
  pivot.valueBaseField = 1;
  pivot.valueBaseItem = { value: 'Q1' };
  pivot.axisItemOrder = [{ field: 1, items: ['Q2', 'Q1'] }];
  pivot.additionalMeasures = [
    { field: 2, aggregate: 'sum', display: 'percentDiff', baseField: 1, baseItem: 'previous' },
    { field: 2, aggregate: 'sum', display: 'difference', baseField: 1, baseItem: 'next' },
    { field: 2, aggregate: 'sum', display: 'percent', baseField: 1, baseItem: { value: 'Q2' } },
  ];
  const output = buildPivot(grid, pivot);
  expect(output.slice(1)).toEqual([
    ['Hardware', 0, null, 0, 1, null, 0, null, 1, null, null, null, null],
    ['Services', -80, null, -80, 1, null, 4, null, 5, null, null, null, null],
    ['Grand total', -80, null, -80, 1, null, 1.6, null, 2.6, null, null, null, null],
  ]);
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const xml = await (await JSZip.loadAsync(bytes)).file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(xml).toContain('showDataAs="difference" baseField="1" baseItem="1"');
  expect(xml).toContain('showDataAs="percentDiff" numFmtId="10" baseField="1" baseItem="1048828"');
  expect(xml).toContain('showDataAs="difference" baseField="1" baseItem="1048829"');
  const copy = await importXlsx(bytes, 'item-comparisons.xlsx');
  if (!copy.ok) throw new Error(copy.error);
  const imported = copy.value.pivots![0];
  expect(imported).toMatchObject({ valueBaseItem: pivot.valueBaseItem, additionalMeasures: pivot.additionalMeasures });
  expect(buildPivot(grid, imported)).toEqual(output);
});

it('distinguishes a missing previous baseline from a missing current value in percentage comparisons', async () => {
  const { pivot } = fixture();
  const rows = [['Group', 'Period', 'Net'], ['A', 'Q1', 5], ['A', 'Q3', 10], ['B', 'Q2', 20]];
  const layout = { ...pivot, valueDisplay: 'percentDiff' as const, valueBaseField: 1, valueBaseItem: 'previous' as const,
    axisItemOrder: [{ field: 1, items: ['Q1', 'Q2', 'Q3'] }] };
  expect(buildPivot(rows, layout).slice(1, 3)).toEqual([['A', null, '#NULL!', null], ['B', null, null, '#NULL!']]);
  expect(buildPivot(rows, { ...layout, errorCaption: '' }).slice(1, 3)).toEqual([['A', null, null, null], ['B', null, null, null]]);

  const { book, pivot: xlsx } = fixture();
  xlsx.valueDisplay = 'difference';
  xlsx.valueBaseField = 0;
  xlsx.valueBaseItem = { value: 'Removed from source' };
  const raw = new ExcelJS.Workbook();
  await raw.xlsx.load(await exportXlsx(book, undefined, [xlsx]));
  expect(raw.getWorksheet(xlsx.title)!.getCell('B3').value).toEqual({ error: '#N/A' });
  xlsx.errorCaption = '#N/A';
  const bytes = await exportXlsx(book, undefined, [xlsx]);
  const replaced = new ExcelJS.Workbook();
  await replaced.xlsx.load(bytes);
  expect(replaced.getWorksheet(xlsx.title)!.getCell('B3').value).toBe('#N/A');
  const copy = await importXlsx(bytes, 'pivot-error-caption.xlsx');
  if (!copy.ok) throw new Error(copy.error);
  expect(copy.value.pivots![0]).toMatchObject({ errorCaption: '#N/A', valueBaseItem: { value: 'Removed from source' } });
});

it('uses underlying sibling records for PivotTable parent percentages with hidden subtotals', async () => {
  const { pivot } = fixture();
  const grid = [
    ['Category', 'Product', 'Year', 'Month', 'Sales'],
    ['A', 'X', 2025, 'Jan', 10], ['A', 'X', 2025, 'Jan', 30], ['A', 'X', 2025, 'Feb', 60],
    ['A', 'Y', 2025, 'Jan', 30], ['B', 'Z', 2025, 'Jan', 40], ['B', 'Z', 2026, 'Jan', 50],
  ];
  const book = blankWorkbook('Parent percentages');
  const sheetId = book.sheetOrder[0];
  const sheet = book.sheets[sheetId];
  grid.forEach((row, r) => row.forEach((v, c) => { (sheet.cellData![r] ??= {})[c] = { v }; }));
  const layout: PivotSpec = {
    ...pivot, sheetId, rowField: 0, additionalRowFields: [1], columnField: 2, additionalColumnFields: [3],
    range: { startRow: 0, endRow: 6, startColumn: 0, endColumn: 4 },
    valueField: 4, valueDisplay: 'percentOfParentRow', rowTotals: true,
    additionalMeasures: [
      { field: 4, aggregate: 'average', display: 'percentOfParentCol' },
      { field: 4, aggregate: 'average', display: 'percentOfParent', baseField: 1 },
    ],
  };
  const { output } = summarizePivot(grid, layout);
  expect(output[1]).toEqual(['A', 'X', 20 / (70 / 3), 20 / (100 / 3), 1, 1, 60 / (100 / 3), 1,
    null, null, null, (100 / 3) / (130 / 4), 1, 1]);
  expect(output[2]).toEqual(['A', 'Y', 30 / (70 / 3), 1, 1, 0, 0, null, null, null, null, 30 / (130 / 4), 1, 1]);
  expect(output.at(-1)?.slice(-3)).toEqual([1, 1, null]);
  const bytes = await exportXlsx(book, undefined, [layout]);
  const xml = await (await JSZip.loadAsync(bytes)).file('xl/pivotTables/pivotTable1.xml')!.async('string');
  for (const mode of ['percentOfParentRow', 'percentOfParentCol', 'percentOfParent']) expect(xml).toContain(`pivotShowAs="${mode}"`);
  const copy = await importXlsx(bytes, 'parent-displays.xlsx');
  if (!copy.ok) throw new Error(copy.error);
  expect(copy.value.pivots![0]).toMatchObject({ valueDisplay: layout.valueDisplay, additionalMeasures: layout.additionalMeasures });
  expect(buildPivot(grid, copy.value.pivots![0])).toEqual(output);
});

it('places monthly measures before their column field in the preview and native Excel layout', async () => {
  const { book, pivot, grid } = fixture();
  pivot.aggregate = 'sum';
  pivot.valueName = 'Revenue';
  pivot.rowTotals = true;
  pivot.columnMeasurePosition = 0;
  pivot.additionalMeasures = [{ field: 2, aggregate: 'sum', name: 'Year to date', display: 'runTotal', baseField: 1 }];
  const { output } = summarizePivot(grid, pivot);
  expect(output[0]).toEqual(['Group', 'Revenue / Q1', 'Revenue / Q2', 'Year to date / Q1', 'Year to date / Q2',
    'Grand total / Revenue', 'Grand total / Year to date']);
  expect(output[1]).toEqual(['Hardware', 30, 30, 30, 60, 60, null]);
  expect(output[2]).toEqual(['Services', 100, 20, 100, 120, 120, null]);
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const xml = await (await JSZip.loadAsync(bytes)).file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(xml).toContain('<colFields count="2"><field x="-2"/><field x="1"/></colFields>');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const sheet = excel.getWorksheet(pivot.title)!;
  expect(sheet.getCell('B2').value).toBe('Revenue');
  expect(sheet.getCell('D2').value).toBe('Year to date');
  expect(sheet.getCell('D3').value).toBe('Q1');
  expect(sheet.getCell('E4').value).toBe(60);
  const copy = await importXlsx(bytes, 'column-measure-position.xlsx');
  if (!copy.ok) throw new Error(copy.error);
  expect(copy.value.pivots![0].columnMeasurePosition).toBe(0);
  expect(buildPivot(grid, copy.value.pivots![0])).toEqual(output);

  const outline: PivotSpec = { ...pivot, additionalRowFields: [2], rowSubtotals: [{ field: 0, position: 'before' }] };
  const zip = await JSZip.loadAsync(await exportXlsx(book, undefined, [outline]));
  const path = 'xl/pivotTables/pivotTable1.xml';
  const definition = await zip.file(path)!.async('string');
  zip.file(path, definition.replace(' defaultSubtotal="1"', '').replace(/<rowItems\b[^>]*>[\s\S]*?<\/rowItems>/,
    items => items.replaceAll(' t="default"', '')));
  const outlineCopy = await importXlsx(await zip.generateAsync({ type: 'arraybuffer' }), 'column-measure-outline.xlsx');
  if (!outlineCopy.ok) throw new Error(outlineCopy.error);
  expect(outlineCopy.value.pivots![0].rowSubtotals).toEqual(outline.rowSubtotals);
  expect(buildPivot(grid, outlineCopy.value.pivots![0])).toEqual(buildPivot(grid, outline));
});

it('retains the source date format for unfiltered row and column categories', async () => {
  const { book, pivot } = fixture();
  book.dateSystem = DateSystem.Date1904;
  const pattern = 'yyyy-mm-dd hh:mm:ss';
  const grid = [['Ordered', 'Category', 'Sales'], [43889.75, 'East', 10], [43890, 'West', 20]];
  book.styles['source-date'] = { n: { pattern } };
  const sheet = book.sheets[pivot.sheetId];
  grid.forEach((row, r) => row.forEach((v, c) => {
    (sheet.cellData![r] ??= {})[c] = { v, ...(r > 0 && c === 0 ? { s: 'source-date' } : {}) };
  }));
  const range = { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 };
  const dates = { ...pivot, range, title: 'Dates down', columnField: null };
  const across = { ...dates, id: 'dates-across', title: 'Dates across', rowField: 1, columnField: 0 };
  const bytes = await exportXlsx(book, undefined, [dates, across]);
  const zip = await JSZip.loadAsync(bytes);
  for (const index of [1, 2]) {
    const cache = await zip.file(`xl/pivotCache/pivotCacheDefinition${index}.xml`)!.async('string');
    expect(cache).toContain('<d v="2024-02-29T18:00:00"/>');
  }
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const vertical = excel.getWorksheet(dates.title)!.getCell('A2');
  const horizontal = excel.getWorksheet(across.title)!.getCell('B2');
  for (const cell of [vertical, horizontal]) {
    expect(cell.value).toEqual(new Date('2024-02-29T18:00:00Z'));
    expect(cell.numFmt).toBe(pattern);
  }
  const reopened = await importXlsx(bytes, 'unfiltered-dates.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  expect(reopened.value.pivots).toHaveLength(2);
  expect(reopened.value.workbook.dateSystem).toBe(DateSystem.Date1904);
  const mixed = pivotDateFieldFormats([...grid, [42, 'Central', 5]], (row, column) => row < 3 && column === 0 ? pattern : undefined);
  expect(mixed.dateFields.has(0)).toBe(true);
  expect(mixed.displayed.has(0)).toBe(false);
});

it('evaluates calculated PivotTable fields against group sums and exchanges their native formulas', async () => {
  const { book, pivot, grid } = fixture();
  pivot.columnField = null;
  pivot.aggregate = 'sum';
  pivot.valueField = 3;
  pivot.calculatedFields = [
    { name: 'Squared net', formula: '=Net^2' },
    { name: 'Adjusted net', formula: "='Squared net'+Net*5%" },
  ];
  pivot.additionalMeasures = [{ field: 4, aggregate: 'sum' }];
  const output = buildPivot(grid, pivot);
  expect(output.slice(1)).toEqual([
    ['Hardware', 3600, 3603], ['Services', 14400, 14406], ['Grand total', 32400, 32409],
  ]);
  const filtered = buildPivot(grid, { ...pivot, valueFilters: [{ field: 0, measure: 0, operator: 'valueGreaterThan', value: 4000 }] });
  expect(filtered.slice(1)).toEqual([['Services', 14400, 14406], ['Grand total', 14400, 14406]]);
  const sorted = buildPivot(grid, { ...pivot, measureSorts: [{ field: 0, measure: 1, direction: 'descending' }] });
  expect(sorted.map(row => row[0]).slice(1)).toEqual(['Services', 'Hardware', 'Grand total']);
  const circular = { ...pivot, calculatedFields: [{ name: 'Squared net', formula: "'Adjusted net'" }, pivot.calculatedFields[1]] };
  expect(() => buildPivot(grid, circular)).toThrow('circular reference');

  const bytes = await exportXlsx(book, undefined, [pivot]);
  const zip = await JSZip.loadAsync(bytes);
  const definition = await zip.file('xl/pivotCache/pivotCacheDefinition1.xml')!.async('string');
  expect(definition).toContain('name="Squared net" numFmtId="0" databaseField="0" formula="Net^2"');
  expect(definition).toContain('formula="&apos;Squared net&apos;+Net*5%"');
  const records = await zip.file('xl/pivotCache/pivotCacheRecords1.xml')!.async('string');
  expect(records.match(/<r>(.*?)<\/r>/)?.[1].match(/<[a-z]+ /g)).toHaveLength(3);
  const reopened = await importXlsx(bytes, 'calculated-fields.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  expect(reopened.value.pivots![0].calculatedFields).toEqual([
    { name: 'Squared net', formula: 'Net^2' }, { name: 'Adjusted net', formula: "'Squared net'+Net*5%" },
  ]);
  expect(buildPivot(grid, reopened.value.pivots![0])).toEqual(output);
});

it('uses Excel scalar functions, comparisons, and typed errors in native calculated PivotTable fields', async () => {
  const { book, pivot, grid } = fixture();
  pivot.columnField = null;
  pivot.aggregate = 'sum';
  pivot.valueField = 3;
  const fields = [
    { name: 'Conditional bonus', formula: '=IF(AND(Net>=100,Net<>180),ROUND(Net*3.5%,2),IFERROR(1/(Net-Net),7))' },
    { name: 'Projection', formula: '=MROUND(Net*1.025,5)' },
    { name: 'Guarded error', formula: '=IFERROR(#NAME?/2,IFNA(#N/A,TRUE()))' },
    { name: 'Signed round', formula: '=ROUND(-1.5,0)' },
  ];
  pivot.calculatedFields = fields;
  pivot.additionalMeasures = [4, 5, 6].map(field => ({ field, aggregate: 'sum' }));
  const output = buildPivot(grid, pivot);
  expect(output.slice(1)).toEqual([
    ['Hardware', 7, 60, 1, -2], ['Services', 4.2, 125, 1, -2], ['Grand total', 7, 185, 1, -2],
  ]);
  for (const [formula, failure] of [['=ROUND(Net)', 'Incorrect number of arguments for ROUND'],
    ['=SUMIF(Net,1)', 'Unsupported PivotTable function'], ['=IF(Net>,1,0)', 'Expected a function argument']]) {
    expect(() => buildPivot(grid, { ...pivot, calculatedFields: [{ name: 'Conditional bonus', formula }, ...fields.slice(1)] }))
      .toThrow(failure);
  }
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const zip = await JSZip.loadAsync(bytes);
  const definitions = await zip.file('xl/pivotCache/pivotCacheDefinition1.xml')!.async('string');
  expect(definitions).toContain('formula="IF(AND(Net&gt;=100,Net&lt;&gt;180),ROUND(Net*3.5%,2),IFERROR(1/(Net-Net),7))"');
  expect(definitions).toContain('formula="IFERROR(#NAME?/2,_xlfn.IFNA(#N/A,TRUE()))"');
  const imported = await importXlsx(bytes, 'pivot-functions.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  const copy = imported.value.pivots![0];
  expect(copy.calculatedFields).toEqual(fields.map(field => ({ ...field, formula: field.formula.slice(1) })));
  expect(buildPivot(grid, copy)).toEqual(output);
});

it('evaluates every supported PivotTable scalar function and retains unhandled errors', () => {
  const { pivot, grid } = fixture();
  const report = { ...pivot, columnField: null, aggregate: 'sum' as const, valueField: 3 };
  const cases: [string, number | string][] = [
    ['IF(1<2,12,1/0)', 12], ['IFERROR(1/0,3)', 3], ['IFNA(#N/A,9)', 9], ['IFNA(#DIV/0!,9)', '#DIV/0!'],
    ['AND(2,0)', 0], ['OR(0,2)', 1], ['NOT(2)', 0], ['TRUE()', 1], ['FALSE()', 0],
    ['ABS(-3)', 3], ['INT(-1.2)', -2], ['MOD(-3,2)', 1], ['MROUND(12,5)', 10], ['POWER(3,2)', 9],
    ['ROUND(-2.5,0)', -3], ['ROUNDDOWN(-2.9,0)', -2], ['ROUNDUP(-2.1,0)', -3], ['SIGN(-6)', -1],
    ['SQRT(25)', 5], ['SQRT(-1)', '#NUM!'], ['TRUNC(-1.9)', -1], ['SUM(2,3)', 5], ['PRODUCT(2,3)', 6],
    ['AVERAGE(2,3)', 2.5], ['MIN(2,3)', 2], ['MAX(2,3)', 3],
  ];
  for (const [formula, expected] of cases) {
    const rows = buildPivot(grid, { ...report, calculatedFields: [{ name: 'Result', formula }] });
    expect(rows.at(-1)?.[1], formula).toBe(expected);
  }
});

it('preserves true source errors beside matching text and applies Excel count rules to PivotTable totals', async () => {
  const book = blankWorkbook('Pivot source errors');
  const [sheetId] = book.sheetOrder;
  const rows = [
    ['Group', 'Units', 'Price'],
    ['East', '#VALUE!', 10], ['East', '#VALUE!', '#DIV/0!'], ['East', 5, 20],
    ['West', '#DIV/0!', 4], ['West', 4, 8], ['Plain text', '#VALUE!', 7],
  ];
  for (const [row, values] of rows.entries()) {
    const cells = book.sheets[sheetId].cellData![row] ??= {};
    for (const [column, v] of values.entries()) {
      const isLiteral = column === 1 && (row === 2 || row === 6);
      cells[column] = { v, t: typeof v === 'number' ? CellValueType.NUMBER : isLiteral ? CellValueType.FORCE_STRING : CellValueType.STRING };
    }
  }
  const pivot: PivotSpec = {
    id: 'pivot-errors', title: 'Error values', sheetId, rowField: 0, columnField: null, valueField: 1,
    aggregate: 'countNums', totals: true,
    range: { startRow: 0, endRow: rows.length - 1, startColumn: 0, endColumn: 2 },
    additionalMeasures: [{ field: 1, aggregate: 'count' }, { field: 2, aggregate: 'average' }, { field: 1, aggregate: 'sum' }],
  };
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const cache = await (await JSZip.loadAsync(bytes)).file('xl/pivotCache/pivotCacheDefinition1.xml')!.async('string');
  expect(cache).toContain('<e v="#VALUE!"/><s v="#VALUE!"/>');
  expect(cache).toContain('<e v="#DIV/0!"/>');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  const results = workbook.getWorksheet(pivot.title)!;
  const values = (row: number) => Array.from({ length: 5 }, (_, column) => results.getRow(row).getCell(column + 1).value);
  expect(values(3)).toEqual(['East', 1, 3, { error: '#DIV/0!' }, { error: '#VALUE!' }]);
  expect(values(4)).toEqual(['West', 1, 2, 6, { error: '#DIV/0!' }]);
  expect(values(5)).toEqual(['Plain text', 0, 1, 7, 0]);
  expect(values(6)).toEqual(['Grand total', { error: '#VALUE!' }, { error: '#VALUE!' }, { error: '#DIV/0!' }, { error: '#VALUE!' }]);
  const reopened = await importXlsx(bytes, 'pivot-source-errors.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const relaunch = new ExcelJS.Workbook();
  await relaunch.xlsx.load(await exportXlsx(reopened.value.workbook, undefined, reopened.value.pivots));
  expect(relaunch.getWorksheet(pivot.title)!.getRow(6).values).toEqual(results.getRow(6).values);

  const countsOnly = new ExcelJS.Workbook();
  await countsOnly.xlsx.load(await exportXlsx(book, undefined, [{ ...pivot, additionalMeasures: [{ field: 1, aggregate: 'count' }] }]));
  expect(countsOnly.getWorksheet(pivot.title)!.getRow(6).values).toEqual([, 'Grand total', 2, 6]);

  const hierarchy = [['Region', 'City', 'Quantity'], ['East', 'A', 2], ['East', 'B', '#DIV/0!'], ['East', 'A', '#VALUE!']];
  const errors = new Map([[hierarchy[2], new Map([[2, '#DIV/0!']])], [hierarchy[3], new Map([[2, '#VALUE!']])]]);
  const subtotal = buildPivot(hierarchy, { ...pivot, valueField: 2, aggregate: 'sum', additionalMeasures: undefined,
    additionalRowFields: [1], rowSubtotals: [{ field: 0, position: 'after' }] }, undefined, undefined, { errors });
  expect(subtotal.find(([caption]) => caption === 'East Total')).toEqual(['East Total', null, '#DIV/0!']);
});

it('moves a growing pivot to a new export sheet without overwriting adjacent workbook data', async () => {
  const { book, pivot } = fixture();
  const result = await importXlsx(await exportXlsx(book, undefined, [pivot]), 'existing.xlsx');
  if (!result.ok) throw new Error(result.error);
  const { workbook, pivots } = result.value;
  const incoming = pivots![0];
  const destination = incoming.destination!;
  workbook.sheets[destination.sheetId].cellData![4][3] = { v: 'Keep me' };
  incoming.rowTotals = true;
  const output = await importXlsx(await exportXlsx(workbook, undefined, pivots), 'moved.xlsx');
  if (!output.ok) throw new Error(output.error);
  expect(output.value.workbook.sheetOrder).toHaveLength(3);
  const [_source, oldSheet, newSheet] = output.value.workbook.sheetOrder;
  expect(output.value.workbook.sheets[oldSheet].cellData?.[4]?.[3]?.v).toBe('Keep me');
  expect(output.value.pivots?.[0].destination?.sheetId).toBe(newSheet);
});

it('writes multiple report filters and restores both single and multiple item selections', async () => {
  const { book, pivot } = fixture();
  const sheet = book.sheets[pivot.sheetId];
  for (const [r, region] of ['Region', 'East', 'West', 'East', 'East', 'West', 'West'].entries()) {
    sheet.cellData![r + 2][5] = { v: region };
  }
  const filtered: PivotSpec = {
    ...pivot, columnField: null, aggregate: 'sum', range: { ...pivot.range, endColumn: 5 },
    reportFilters: [
      { field: 1, selection: { mode: 'one', value: 'Q1' } },
      { field: 3, selection: { mode: 'many', hidden: ['West'] } },
    ],
  };
  const bytes = await exportXlsx(book, undefined, [filtered]);
  const archive = await JSZip.loadAsync(bytes);
  const part = 'xl/pivotTables/pivotTable1.xml';
  const xml = await archive.file(part)!.async('string');
  expect(xml).toContain('<location ref="A4:B7" firstHeaderRow="1" firstDataRow="1" firstDataCol="1" rowPageCount="2" colPageCount="1"/>');
  expect(xml).toContain('<pageField fld="1" hier="-1" item="0"/>');
  expect(xml).toContain('<pageField fld="3" hier="-1"/>');
  expect(xml).toContain('axis="axisPage" multipleItemSelectionAllowed="1"');
  const result = await importXlsx(bytes, 'filters.xlsx');
  if (!result.ok) throw new Error(result.error);
  expect(result.value.pivots?.[0].reportFilters).toEqual(filtered.reportFilters);
  const output = result.value.workbook.sheets[result.value.workbook.sheetOrder[1]];
  expect(output.cellData?.[0]?.[1]?.v).toBe('Q1');
  expect(output.cellData?.[1]?.[1]?.v).toBe('(Multiple Items)');
  expect(output.cellData?.[6]?.[1]?.v).toBe(109);

  // A selected item indexes the pivot field order, which can differ from cache order.
  const reordered = xml.replace(/(<pivotField axis="axisPage"[^>]*><items[^>]*>)<item x="0"\/><item x="1"\/>/, '$1<item x="1"/><item x="0"/>');
  expect(reordered).not.toBe(xml);
  archive.file(part, reordered);
  const next = await importXlsx(await archive.generateAsync({ type: 'arraybuffer' }), 'reordered.xlsx');
  if (!next.ok) throw new Error(next.error);
  expect(next.value.pivots?.[0].reportFilters?.[0].selection).toEqual({ mode: 'one', value: 'Q2' });
});

it('restores filter locations and retains the Excel number format for a selected date', async () => {
  const { book, pivot } = fixture();
  const data = book.sheets[pivot.sheetId].cellData!;
  for (let row = 3; row <= 8; row++) data[row][3] = { v: 44562 + row, s: { n: { pattern: 'dd-mmm-yyyy' } } };
  const filter: PivotSpec = {
    ...pivot, columnField: null, aggregate: 'sum', reportFilters: [{ field: 1, selection: { mode: 'one', value: 44565 } }],
  };
  const bytes = await exportXlsx(book, undefined, [filter]);
  const zip = await JSZip.loadAsync(bytes);
  const cache = await zip.file('xl/pivotCache/pivotCacheDefinition1.xml')!.async('string');
  expect(cache).toMatch(/<cacheField name="Period" numFmtId="[1-9]\d*"/);
  const result = await importXlsx(bytes, 'dates.xlsx');
  if (!result.ok) throw new Error(result.error);
  const model = result.value.pivots?.[0];
  const sheet = result.value.workbook.sheets[model!.destination!.sheetId];
  expect(model?.destination?.filterRange).toEqual({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 });
  expect(sheet.cellData?.[0]?.[1]).toMatchObject({ v: 44565, s: { n: { pattern: 'dd-mmm-yyyy' } } });
  expect(parseDocument(JSON.stringify(result.value))).toMatchObject({ ok: true });
});


it('round-trips hierarchical rows and independently filtered row levels in an editable Tabular PivotTable', async () => {
  const book = blankWorkbook('Regional sales');
  const [sheetId] = book.sheetOrder;
  const sheet = book.sheets[sheetId];
  sheet.name = 'Sales';
  const values = [
    ['Region', 'City', 'Category', 'Quarter', 'Amount'],
    ['East', 'Metro', 'A', 'Q1', 10],
    ['West', 'Coast', 'B', 'Q1', 5],
    ['East', 'River', 'B', 'Q2', 12],
    ['East', 'Metro', 'A', 'Q1', 30],
    ['East', 'Hidden', 'A', 'Q2', 99],
  ];
  values.forEach((row, r) => row.forEach((v, c) => { (sheet.cellData![r] ??= {})[c] = { v }; }));
  const pivot: PivotSpec = { id: 'levels', title: 'Sales by location', sheetId,
    range: { startRow: 0, endRow: 5, startColumn: 0, endColumn: 4 },
    rowField: 0, additionalRowFields: [1, 2], columnField: 3, valueField: 4, aggregate: 'sum', totals: true,
    hiddenRowItems: [{ field: 1, items: ['Hidden'] }] };
  expect(buildPivot(values, pivot)).toEqual([
    ['Region', 'City', 'Category', 'Q1', 'Q2', 'Grand total'],
    ['East', 'Metro', 'A', 40, null, 40],
    ['East', 'River', 'B', null, 12, 12],
    ['West', 'Coast', 'B', 5, null, 5],
    ['Grand total', null, null, 45, 12, 57],
  ]);
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const zip = await JSZip.loadAsync(bytes);
  const definition = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(definition).toContain('firstDataCol="3"');
  expect(definition).toContain('<rowFields count="3"><field x="0"/><field x="1"/><field x="2"/></rowFields>');
  expect(definition).toContain('<rowItems count="4">');
  expect(definition).toContain('<i><x v="0"/><x v="0"/><x v="0"/></i>');
  const reopened = await importXlsx(bytes, 'regional-sales.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  expect(reopened.value.pivots).toMatchObject([{ additionalRowFields: [1, 2], hiddenRowItems: pivot.hiddenRowItems }]);
  const { workbook } = reopened.value;
  const output = workbook.sheets[reopened.value.pivots![0].destination!.sheetId];
  expect(output.cellData?.[2]?.[3]?.v).toBe(40);
  expect(output.cellData?.[5]?.[5]?.v).toBe(57);
  expect(parseDocument(JSON.stringify(reopened.value)).ok).toBe(true);
});

it('exports nested column groups with their own headers, cache vectors, and item filters', async () => {
  const book = blankWorkbook('Channel sales');
  const [sheetId] = book.sheetOrder;
  const values = [
    ['Region', 'Division', 'Period', 'Amount'],
    ['East', 'Retail', 'Q1', 10], ['West', 'Trade', 'Q1', 20], ['East', 'Retail', 'Q2', 30],
    ['West', 'Retail', 'Q1', 14], ['East', 'Trade', 'Q1', 40], ['East', 'Retail', 'Archived', 99],
    ['East', 'Online', 'Q1', 12], ['East', 'Trade', 'Q1', 50],
  ];
  const data = book.sheets[sheetId].cellData!;
  values.forEach((row, r) => row.forEach((v, c) => { (data[r] ??= {})[c] = { v }; }));
  const pivot: PivotSpec = {
    id: 'channels', title: 'Sales by division', sheetId,
    range: { startRow: 0, endRow: 8, startColumn: 0, endColumn: 3 },
    rowField: 0, columnField: 1, additionalColumnFields: [2], valueField: 3, aggregate: 'sum', totals: true,
    hiddenColumnItems: [{ field: 2, items: ['Archived'] }],
  };
  expect(buildPivot(values, pivot)).toEqual([
    ['Region', 'Retail / Q1', 'Retail / Q2', 'Trade / Q1', 'Online / Q1', 'Grand total'],
    ['East', 10, 30, 90, 12, 142], ['West', 14, null, 20, null, 34], ['Grand total', 24, 30, 110, 12, 176],
  ]);
  const bytes = await exportXlsx(book, undefined, [pivot]);
  const zip = await JSZip.loadAsync(bytes);
  const definition = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(definition).toContain('<location ref="A1:F6" firstHeaderRow="1" firstDataRow="3" firstDataCol="1"/>');
  expect(definition).toContain('<colFields count="2"><field x="1"/><field x="2"/></colFields>');
  expect(definition).toContain('<colItems count="5"><i><x v="0"/><x v="0"/></i><i><x v="0"/><x v="1"/></i>');
  const reopened = await importXlsx(bytes, 'channels.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  expect(reopened.value.pivots).toMatchObject([{ columnField: 1, additionalColumnFields: [2], hiddenColumnItems: pivot.hiddenColumnItems }]);
  expect(parseDocument(JSON.stringify(reopened.value)).ok).toBe(true);
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const output = excel.getWorksheet(pivot.title)!;
  expect(['B2', 'C2', 'D2', 'E2', 'D4', 'F6'].map(address => output.getCell(address).value))
    .toEqual(['Retail', null, 'Trade', 'Online', 90, 176]);
});

it('uses independent aggregations for repeated value fields inside each column group and grand total', async () => {
  const { book, pivot } = fixture();
  const spec: PivotSpec = {
    ...pivot, aggregate: 'sum', rowTotals: true, valueName: 'Revenue', additionalMeasures: [
      { field: 2, aggregate: 'count', name: 'Entries' },
      { field: 2, aggregate: 'average', name: 'Mean sale' },
    ],
  };
  const bytes = await exportXlsx(book, undefined, [spec]);
  const zip = await JSZip.loadAsync(bytes);
  const definition = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(definition).toContain('<location ref="A1:J6" firstHeaderRow="1" firstDataRow="3" firstDataCol="1"/>');
  expect(definition).toContain('<colFields count="2"><field x="1"/><field x="-2"/></colFields>');
  expect(definition).toContain('<colItems count="9">');
  expect(definition).toContain('<i i="2"><x v="0"/><x v="2"/></i>');
  expect(definition).toContain('<i t="grand" i="2"><x/></i>');
  expect(definition).toContain('<dataFields count="3">');
  expect(definition).toContain('name="Entries" fld="2" subtotal="count"');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const output = excel.getWorksheet(spec.title)!;
  expect(['B2', 'E2', 'H2', 'B3', 'C3', 'D3'].map(address => output.getCell(address).value))
    .toEqual(['Q1', 'Q2', 'Total Revenue', 'Revenue', 'Entries', 'Mean sale']);
  expect(['B4', 'C4', 'D4', 'H4', 'I4', 'J4', 'H6', 'I6', 'J6'].map(address => output.getCell(address).value))
    .toEqual([30, 2, 15, 60, 3, 20, 180, 5, 36]);
  const reopened = await importXlsx(bytes, 'multiple-measures.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  expect(reopened.value.pivots).toMatchObject([{ columnField: 1, valueName: spec.valueName, additionalMeasures: spec.additionalMeasures }]);
  expect(parseDocument(JSON.stringify(reopened.value)).ok).toBe(true);
});

it.each([0, 1])('round-trips the Values field at position %i on the row axis', async rowMeasurePosition => {
  const { book, pivot } = fixture();
  const spec: PivotSpec = {
    ...pivot, aggregate: 'sum', rowTotals: true, valueName: 'Revenue', rowMeasurePosition,
    additionalMeasures: [{ field: 2, aggregate: 'average', name: 'Mean sale' }],
  };
  const bytes = await exportXlsx(book, undefined, [spec]);
  const archive = await JSZip.loadAsync(bytes);
  const definition = await archive.file('xl/pivotTables/pivotTable1.xml')!.async('string');
  const fields = rowMeasurePosition === 0 ? '<field x="-2"/><field x="0"/>' : '<field x="0"/><field x="-2"/>';
  expect(definition).toContain(`dataOnRows="1" dataPosition="${rowMeasurePosition}"`);
  expect(definition).toContain(`<rowFields count="2">${fields}</rowFields>`);
  expect(definition).toContain('<rowItems count="6">');
  expect(definition).toContain('firstDataRow="2" firstDataCol="2"');
  const reopened = await importXlsx(bytes, 'vertical-measures.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  expect(reopened.value.pivots).toMatchObject([{ rowMeasurePosition, additionalMeasures: spec.additionalMeasures }]);
  expect(parseDocument(JSON.stringify(reopened.value)).ok).toBe(true);
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const output = excel.getWorksheet(spec.title)!;
  const row = (index: number) => [1, 2, 3, 4, 5].map(column => output.getCell(index, column).value);
  expect(row(3)).toEqual(rowMeasurePosition === 0 ? ['Revenue', 'Hardware', 30, 30, 60] : ['Hardware', 'Revenue', 30, 30, 60]);
  expect(row(4)).toEqual(rowMeasurePosition === 0 ? ['Revenue', 'Services', 100, 20, 120] : ['Hardware', 'Mean sale', 15, 30, 20]);
  expect(row(8)).toEqual(rowMeasurePosition === 0 ? ['Mean sale', 'Grand total', 130 / 3, 25, 36] : ['Grand total', 'Mean sale', 130 / 3, 25, 36]);
});

it('uses only the measures as row labels when there are no category row fields', async () => {
  const { book, pivot } = fixture();
  const spec: PivotSpec = {
    ...pivot, rowField: null, hiddenRows: undefined, rowMeasurePosition: 0, aggregate: 'sum',
    valueName: 'Revenue', additionalMeasures: [{ field: 2, aggregate: 'count', name: 'Sales count' }],
  };
  const bytes = await exportXlsx(book, undefined, [spec]);
  const roundTrip = await importXlsx(bytes, 'only-measures.xlsx');
  if (!roundTrip.ok) throw new Error(roundTrip.error);
  expect(roundTrip.value.pivots).toMatchObject([{ rowField: null, rowMeasurePosition: 0 }]);
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const output = excel.getWorksheet(spec.title)!;
  expect(['A3', 'B3', 'C3', 'A4', 'B4', 'C4'].map(address => output.getCell(address).value))
    .toEqual(['Revenue', 630, 50, 'Sales count', 4, 2]);
  expect(output.getCell('A5').value).toBeNull();
});

it('combines row and column subtotals from source records and retains their positions in Excel', async () => {
  const workbook = blankWorkbook('Subtotal checks');
  const [sheetId] = workbook.sheetOrder;
  const rows = [
    ['Region', 'City', 'Category', 'Quarter', 'Amount'],
    ['East', 'Metro', 'Hardware', 'Q1', 10],
    ['East', 'Metro', 'Hardware', 'Q1', 30],
    ['East', 'River', 'Hardware', 'Q2', 50],
    ['East', 'River', 'Services', 'Q1', 90],
    ['West', 'Coast', 'Hardware', 'Q1', 100],
    ['East', 'Hidden', 'Hardware', 'Q1', 2000],
  ];
  rows.forEach((row, r) => row.forEach((v, c) => { (workbook.sheets[sheetId].cellData![r] ??= {})[c] = { v }; }));
  const spec: PivotSpec = {
    id: 'subtotals', title: 'Average sales', sheetId,
    range: { startRow: 0, endRow: 6, startColumn: 0, endColumn: 4 },
    rowField: 0, additionalRowFields: [1], columnField: 2, additionalColumnFields: [3],
    valueField: 4, aggregate: 'average', totals: true, hiddenRowItems: [{ field: 1, items: ['Hidden'] }],
    rowSubtotals: [{ field: 0, position: 'before' }], columnSubtotals: [{ field: 2, position: 'after' }],
  };
  expect(buildPivot(rows, spec)).toEqual([
    ['Region', 'City', 'Hardware / Q1', 'Hardware / Q2', 'Hardware Total', 'Services / Q1', 'Services Total', 'Grand total'],
    ['East Total', null, 20, 50, 30, 90, 90, 45],
    ['East', 'Metro', 20, null, 20, null, null, 20],
    ['East', 'River', null, 50, 50, 90, 90, 70],
    ['West Total', null, 100, null, 100, null, null, 100],
    ['West', 'Coast', 100, null, 100, null, null, 100],
    ['Grand total', null, 140 / 3, 50, 47.5, 90, 90, 56],
  ]);
  const bytes = await exportXlsx(workbook, undefined, [spec]);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(xml).toContain('outline="1" defaultSubtotal="1" subtotalTop="1"');
  expect(xml).toContain('outline="0" defaultSubtotal="1" subtotalTop="0"');
  expect(xml).toContain('<rowItems count="6"><i t="default"><x v="0"/></i>');
  expect(xml).toContain('<colItems count="6">');
  const reopened = await importXlsx(bytes, 'subtotals.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  expect(reopened.value.pivots).toMatchObject([{ rowSubtotals: spec.rowSubtotals, columnSubtotals: spec.columnSubtotals }]);
  expect(parseDocument(JSON.stringify(reopened.value)).ok).toBe(true);
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(bytes);
  const output = excel.getWorksheet(spec.title)!;
  expect(['A4', 'E2', 'E4', 'E9', 'H9'].map(address => output.getCell(address).value))
    .toEqual(['East Total', 'Hardware Total', 30, 47.5, 56]);
});

it('places multiple measures on the Values axis when the layout has no column fields', async () => {
  const { book, pivot } = fixture();
  const spec: PivotSpec = { ...pivot, columnField: null, valueName: 'Typical sale', additionalMeasures: [{ field: 2, aggregate: 'max' }] };
  const bytes = await exportXlsx(book, undefined, [spec]);
  const zip = await JSZip.loadAsync(bytes);
  const definition = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
  expect(definition).toContain('<location ref="A1:C5" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/>');
  expect(definition).toContain('<colFields count="1"><field x="-2"/></colFields><colItems count="2">');
  const result = await importXlsx(bytes, 'values-axis.xlsx');
  if (!result.ok) throw new Error(result.error);
  const imported = result.value.pivots?.[0];
  expect(imported).toMatchObject({ columnField: null, valueName: 'Typical sale', additionalMeasures: [{ field: 2, aggregate: 'max' }] });
  const grid = result.value.workbook.sheets[imported!.destination!.sheetId].cellData!;
  expect([grid[0][1].v, grid[1][1].v, grid[1][2].v, grid[4][1].v, grid[4][2].v]).toEqual(['Values', 'Typical sale', 'Maximum of Net', 36, 100]);
});
