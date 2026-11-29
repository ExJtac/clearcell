import { CellValueType } from '@univerjs/core';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { chartSheetKey, type ChartReference, type ChartSpec } from '../src/charts';
import { exportXlsx, importXlsx } from '../src/exchange';
import { blankWorkbook, parseDocument } from '../src/model';

function reference(sheetId: string, startRow: number, endRow: number, column: number): ChartReference {
  return { sheetId, range: { startRow, endRow, startColumn: column, endColumn: column } };
}

it('exports editable linked charts for all seven families and restores their worksheet sources', async () => {
  const workbook = blankWorkbook('Workbook charts');
  const [source] = workbook.sheetOrder;
  workbook.sheets[source].name = "North & O'Brien";
  workbook.sheets[source].cellData = {
    0: { 1: { v: 'Revenue' }, 2: { v: 'Forecast' } },
    1: { 0: { v: 10 }, 1: { f: '=2*15', v: 30, t: CellValueType.NUMBER }, 2: { v: 22 } },
    2: { 0: { v: 20 }, 1: { v: 40 }, 2: { v: 34 } },
  };
  const range = { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 };
  const types = ['bar', 'horizontalBar', 'line', 'area', 'pie', 'doughnut', 'scatter'] as const;
  const charts: ChartSpec[] = types.map((type, index) => ({
    id: String(index), title: 'Actuals & forecast', sheetId: source, type, range, legend: index === 0 ? 'none' : 'right',
    ...(index === 1 ? { grouping: 'stacked' } : {}),
  }));
  const bytes = await exportXlsx(workbook, undefined, [], charts);
  const zip = await JSZip.loadAsync(bytes);
  expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('<drawing');
  expect(await zip.file('xl/drawings/drawing1.xml')!.async('string')).toContain('<xdr:twoCellAnchor');
  const columnXml = await zip.file('xl/charts/chart1.xml')!.async('string');
  expect(columnXml).toContain('&apos;North &amp; O&apos;&apos;Brien&apos;!$B$2:$B$3');
  expect(columnXml).toContain('<c:pt idx="0"><c:v>30</c:v></c:pt>');
  expect(columnXml).toContain('Actuals &amp; forecast');
  expect(columnXml).not.toContain('<c:legend>');
  expect(await zip.file('xl/charts/chart2.xml')!.async('string')).toContain('<c:grouping val="stacked"/>');
  const scatter = await zip.file('xl/charts/chart7.xml')!.async('string');
  expect(scatter).toContain('<c:xVal><c:numRef>');
  expect(scatter).toContain('<c:yVal><c:numRef>');

  const reopened = await importXlsx(bytes, 'charts.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const [sheet] = reopened.value.workbook.sheetOrder;
  expect(reopened.value.charts.map(chart => chart.type)).toEqual(types);
  expect(reopened.value.charts[0]).toMatchObject({
    title: 'Actuals & forecast', legend: 'none',
    series: [
      { titleRef: reference(sheet, 0, 0, 1), categories: reference(sheet, 1, 2, 0), values: reference(sheet, 1, 2, 1) },
      { titleRef: reference(sheet, 0, 0, 2), categories: reference(sheet, 1, 2, 0), values: reference(sheet, 1, 2, 2) },
    ],
  });
  expect(reopened.value.charts[4].series).toHaveLength(1);
  expect(parseDocument(JSON.stringify(reopened.value))).toEqual(reopened);
});

it('round-trips a dedicated Excel chart sheet and a live title sourced from another tab', async () => {
  const workbook = blankWorkbook('Scatter report');
  const [data] = workbook.sheetOrder;
  workbook.sheets[data].cellData = { 0: { 0: { v: 'Velocity' } }, 1: { 0: { v: 2 }, 1: { v: 4 } }, 2: { 0: { v: 3 }, 1: { v: 9 } } };
  const report = 'report';
  workbook.sheetOrder = [report, data];
  workbook.sheets[report] = { id: report, name: 'Report', rowCount: 1000, columnCount: 52, cellData: {}, custom: { [chartSheetKey]: true } };
  const chart: ChartSpec = {
    id: 'velocity', title: 'Velocity', titleRef: reference(data, 0, 0, 0), sheetId: report, type: 'scatter', scatterStyle: 'lineMarker',
    series: [{ title: 'Data', categories: reference(data, 1, 2, 0), values: reference(data, 1, 2, 1) }],
  };
  const bytes = await exportXlsx(workbook, undefined, [], [chart]);
  const zip = await JSZip.loadAsync(bytes);
  const sheetXml = await zip.file('xl/chartsheets/sheet1.xml')!.async('string');
  expect(sheetXml).toContain('<chartsheet');
  const relation = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
  expect(relation).toContain('/chartsheet" Target="chartsheets/sheet1.xml"');
  const drawing = await zip.file('xl/drawings/drawing1.xml')!.async('string');
  expect(drawing).toContain('<xdr:absoluteAnchor>');
  expect(zip.file('xl/worksheets/sheet1.xml')).toBeNull();

  const reopened = await importXlsx(bytes, 'scatter.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const [reportId, dataId] = reopened.value.workbook.sheetOrder;
  expect(reopened.value.workbook.sheets[reportId]).toMatchObject({ name: 'Report', custom: { [chartSheetKey]: true } });
  expect(reopened.value.charts[0]).toMatchObject({
    title: chart.title, titleRef: reference(dataId, 0, 0, 0), sheetId: reportId, type: 'scatter', scatterStyle: chart.scatterStyle,
    series: [{ title: 'Data', categories: reference(dataId, 1, 2, 0), values: reference(dataId, 1, 2, 1) }],
  });
});
