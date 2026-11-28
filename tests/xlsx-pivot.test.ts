import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import { blankWorkbook, parseDocument } from '../src/model';
import type { PivotSpec } from '../src/pivot';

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
  return { book, pivot, second };
}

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
  zip.file(part, xml.replace('<dataFields', '<pageFields count="1"><pageField fld="1" hier="-1"/></pageFields><dataFields'));
  const result = await importXlsx(await zip.generateAsync({ type: 'arraybuffer' }), 'unsupported.xlsx');
  if (!result.ok) throw new Error(result.error);
  expect(result.value.pivots).toBeUndefined();
  expect(result.value.warnings).toContain('1 PivotTable(s) use an unsupported layout or source. Their saved results remain in the worksheet cells.');
  const [_, output] = result.value.workbook.sheetOrder;
  expect(result.value.workbook.sheets[output].cellData?.[4]?.[1]?.v).toBe(130 / 3);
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
