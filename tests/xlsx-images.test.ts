import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import type { ChartSpec } from '../src/charts';
import { exportXlsx, importXlsx } from '../src/exchange';
import { workbookImages } from '../src/xlsx-images';

const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a41sAAAAASUVORK5CYII=';

it('round-trips editable worksheet pictures and a chart sharing one Excel drawing', async () => {
  const excel = new ExcelJS.Workbook();
  const input = excel.addWorksheet('Report');
  input.getCell('A1').value = 12;
  input.getColumn(2).width = 17;
  input.getRow(3).height = 30;
  const image = excel.addImage({ extension: 'png', base64: png });
  input.addImage(image, { tl: { col: 1, row: 2, nativeCol: 1, nativeRow: 2, nativeColOff: 95250, nativeRowOff: 19050 }, ext: { width: 60, height: 45 } });
  input.addImage(image, { tl: { col: 4, row: 4 }, br: { col: 6, row: 7 }, editAs: 'twoCell' } as ExcelJS.ImageRange & { editAs: string });
  const bytes = await excel.xlsx.writeBuffer() as unknown as ArrayBuffer;
  const imported = await importXlsx(bytes, 'report.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  const { workbook } = imported.value;
  const [sheetId] = workbook.sheetOrder;
  const pictures = workbookImages(workbook).get(sheetId)!;
  expect(pictures).toHaveLength(2);
  expect(pictures[0]).toMatchObject({ source: png, subUnitId: sheetId, anchorType: '0', transform: { width: 60, height: 45 },
    axisAlignSheetTransform: { from: { column: 1, row: 2, columnOffset: 10, rowOffset: 2 } } });
  expect(pictures[1]).toMatchObject({ anchorType: '1', axisAlignSheetTransform: { from: { column: 4, row: 4 }, to: { column: 6, row: 7 } } });

  const pictureResource = workbook.resources!.find(item => item.name === 'SHEET_DRAWING_PLUGIN')!;
  const objects = JSON.parse(pictureResource.data!);
  const first = objects[sheetId].data[pictures[0].drawingId];
  first.name = "Q1 logo's mark";
  first.description = 'Quarterly report & branding';
  first.transform.angle = 30;
  first.transform.flipX = true;
  first.srcRect = { left: 15 };
  pictureResource.data = JSON.stringify(objects);
  const chart: ChartSpec = { id: 'bars', sheetId, title: 'Data', type: 'bar', series: [
    { values: { sheetId, range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } } },
  ] };
  const exported = await exportXlsx(workbook, undefined, [], [chart]);
  const archive = await JSZip.loadAsync(exported);
  const sheetXml = await archive.file('xl/worksheets/sheet1.xml')!.async('string');
  expect(sheetXml.match(/<drawing /g)).toHaveLength(1);
  const drawing = await archive.file('xl/drawings/drawing1.xml')!.async('string');
  expect(drawing).toContain('xdr:graphicFrame');
  expect(drawing.match(/<xdr:pic>/g)).toHaveLength(2);
  expect(drawing).toContain('l="20000"');
  expect(Object.keys(archive.files).filter(path => /^xl\/media\/.+\.png$/.test(path))).toHaveLength(1);
  const reopened = await importXlsx(exported, 'edited-report.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  expect(reopened.value.charts.map(item => item.title)).toEqual(['Data']);
  expect(workbookImages(reopened.value.workbook).get(reopened.value.workbook.sheetOrder[0])?.[0])
    .toMatchObject({ source: png, name: first.name, description: first.description, srcRect: { left: 15 }, transform: { angle: 30, flipX: true } });
});

it('does not fetch externally linked pictures when reading Excel files', async () => {
  const excel = new ExcelJS.Workbook();
  const sheet = excel.addWorksheet('Report');
  sheet.addImage(excel.addImage({ extension: 'png', base64: png }), 'A1:C8');
  const zip = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  const path = 'xl/drawings/_rels/drawing1.xml.rels';
  const xml = await zip.file(path)!.async('string');
  zip.file(path, xml.replace('Target="../media/image1.png"', 'Target="https://example.invalid/image.png" TargetMode="External"'));
  const imported = await importXlsx(await zip.generateAsync({ type: 'arraybuffer' }), 'linked.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  expect(workbookImages(imported.value.workbook).size).toBe(0);
  expect(imported.value.warnings).toContain('1 embedded image(s) use unsupported media or placement.');
});
