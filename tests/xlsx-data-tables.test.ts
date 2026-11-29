import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import { parseDocument } from '../src/model';
import { analyzeWorkbook } from '../src/what-if/analysis';
import { workbookDataTables } from '../src/what-if/tables';

const worksheetPart = 'xl/worksheets/sheet1.xml';

async function excelFixture() {
  const excel = new ExcelJS.Workbook();
  const sheet = excel.addWorksheet('Sensitivity');
  const values = {
    A1: 2, B1: 3, B3: { formula: 'A1*100+B1', result: 203 }, C3: 4, D3: 6,
    B4: 5, C4: 405, D4: 605, B5: 7, C5: 407, D5: 607,
    G3: { formula: 'A1*B1', result: 6 }, F4: 10, G4: 30, F5: 20, G5: 60,
    J3: 8, K3: 9, I4: { formula: 'A1*B1', result: 6 }, J4: 16, K4: 18,
    N3: { formula: 'A1*B1', result: 6 }, M4: 3, N4: 9,
  };
  for (const [address, value] of Object.entries(values)) sheet.getCell(address).value = value;
  const zip = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  let xml = await zip.file(worksheetPart)!.async('string');
  for (const [address, attributes] of [
    ['C4', 'ref="C4:D5" dt2D="1" dtr="1" r1="A1" r2="B1"'],
    ['G4', 'ref="G4:G5" dtr="0" r1="A1"'],
    ['J4', 'ref="J4:K4" dtr="1" r1="B1"'],
    ['N4', 'ref="N4" del1="1" r1="A1"'],
  ]) xml = xml.replace(`<c r="${address}"><v>`, `<c r="${address}"><f t="dataTable" ${attributes}/><v>`);
  zip.file(worksheetPart, xml);
  return zip.generateAsync({ type: 'arraybuffer' });
}

it('imports, recalculates, and round-trips Excel data tables in all three orientations', async () => {
  const reopened = await importXlsx(await excelFixture(), 'sensitivity.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const { workbook, warnings } = reopened.value;
  const sheetId = workbook.sheetOrder[0];
  const sheet = workbook.sheets[sheetId];
  const [two, column, row] = workbookDataTables(workbook);
  expect(two.request).toMatchObject({ rowInput: { column: 0 }, columnInput: { column: 1 } });
  expect(column.request).toMatchObject({ rowInput: undefined, columnInput: { column: 0 } });
  expect(row.request).toMatchObject({ rowInput: { column: 1 }, columnInput: undefined });
  expect(warnings).toContain('1 what-if data table(s) have unsupported inputs or layouts. Their saved results remain in the worksheet cells.');
  expect(sheet.cellData?.[3][2]?.v).toBe(405);
  expect(sheet.cellData?.[3][13]?.v).toBe(9);
  expect(parseDocument(JSON.stringify(reopened.value))).toEqual(reopened);

  // Header trials keep the table-specific input distinct from the workbook's actual input value.
  sheet.cellData![0][1]!.v = 4;
  expect(await analyzeWorkbook(workbook, two.request)).toMatchObject({ values: [[405, 605], [407, 607]] });
  expect(await analyzeWorkbook(workbook, column.request)).toMatchObject({ values: [[40], [80]] });
  expect(await analyzeWorkbook(workbook, row.request)).toMatchObject({ values: [[16, 18]] });
  expect(sheet.cellData?.[0][1]?.v).toBe(4);

  const exported = await exportXlsx(workbook);
  const zip = await JSZip.loadAsync(exported);
  const xml = await zip.file(worksheetPart)!.async('string');
  expect(xml.match(/<f t="dataTable"/g)).toHaveLength(3);
  expect(xml).toContain('<f t="dataTable" ref="C4:D5" dtr="1" dt2D="1" r1="A1" r2="B1"/><v>405</v>');
  expect(xml).toContain('<f t="dataTable" ref="G4:G5" dtr="0" dt2D="0" r1="A1"/><v>30</v>');
  expect(xml).toContain('<f t="dataTable" ref="J4:K4" dtr="1" dt2D="0" r1="B1"/><v>16</v>');
  const again = await importXlsx(exported, 'export.xlsx');
  if (!again.ok) throw new Error(again.error);
  expect(workbookDataTables(again.value.workbook)).toHaveLength(3);
  expect(again.value.workbook.sheets[again.value.workbook.sheetOrder[0]].cellData?.[3][13]?.v).toBe(9);
});

it('does not recalculate a table when a structural edit displaces its input or any output', async () => {
  const reopened = await importXlsx(await excelFixture(), 'sensitivity.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const { workbook } = reopened.value;
  const sheet = workbook.sheets[workbook.sheetOrder[0]];
  const values = sheet.cellData!;
  values[0][2] = values[0][0];
  values[0][0] = { v: 300 };
  expect(workbookDataTables(workbook).map(table => table.request.range.startColumn)).toEqual([8]);
  delete values[3][9];
  expect(workbookDataTables(workbook)).toEqual([]);
});
