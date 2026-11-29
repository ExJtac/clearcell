import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import { workbookFilters } from '../src/xlsx-filters';

const part = 'xl/worksheets/sheet1.xml';

it('keeps AutoFilter offsets, selected values and numeric conditions editable across Excel exports', async () => {
  const excel = new ExcelJS.Workbook();
  const sheet = excel.addWorksheet('Orders');
  sheet.getCell('B2').value = 'Region';
  sheet.getCell('C2').value = 'Quantity';
  sheet.getCell('B3').value = 'West';
  sheet.getCell('C3').value = 20;
  sheet.getCell('B4').value = 'East';
  sheet.getCell('C4').value = 25;
  sheet.getCell('B5').value = 'West';
  sheet.getCell('C5').value = 3;
  sheet.getCell('C6').value = 40;
  sheet.getCell('B7').value = 'West';
  sheet.getCell('C7').value = 35;
  for (const row of [4, 5, 7]) sheet.getRow(row).hidden = true;
  sheet.autoFilter = 'B2:C7';
  const zip = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  const xml = await zip.file(part)!.async('string');
  zip.file(part, xml.replace('<autoFilter ref="B2:C7"/>', `<autoFilter ref="B2:C7">
    <filterColumn colId="0"><filters blank="1"><filter val="West"/></filters></filterColumn>
    <filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="10"/><customFilter operator="lessThan" val="50"/></customFilters></filterColumn>
  </autoFilter>`));
  const input = await importXlsx(await zip.generateAsync({ type: 'arraybuffer' }), 'orders.xlsx');
  if (!input.ok) throw new Error(input.error);
  const { workbook } = input.value;
  const [id] = workbook.sheetOrder;
  const filter = workbookFilters(workbook)[id];
  expect(filter).toEqual({
    ref: { startRow: 1, endRow: 6, startColumn: 1, endColumn: 2 },
    filterColumns: [
      { colId: 1, filters: { blank: true, filters: ['West'] } },
      { colId: 2, customFilters: { and: 1, customFilters: [{ operator: 'greaterThanOrEqual', val: 10 }, { operator: 'lessThan', val: 50 }] } },
    ],
    cachedFilteredOut: [3, 4],
  });
  expect(workbook.sheets[id].rowData?.[3]?.hd).toBe(0);
  expect(workbook.sheets[id].rowData?.[4]?.hd).toBe(0);
  expect(workbook.sheets[id].rowData?.[6]?.hd).toBe(1);
  expect(workbook.sheets[id].cellData?.[5]?.[2]?.v).toBe(40);

  const bytes = await exportXlsx(workbook);
  const resultZip = await JSZip.loadAsync(bytes);
  const output = await resultZip.file(part)!.async('string');
  expect(output).toContain('<autoFilter ref="B2:C7">');
  expect(output).toContain('<filterColumn colId="1"><customFilters and="1">');
  expect(output).toMatch(/<row r="4"[^>]*hidden="1"/);
  const copy = await importXlsx(bytes, 'filtered.xlsx');
  if (!copy.ok) throw new Error(copy.error);
  const next = copy.value.workbook;
  expect(workbookFilters(next)[next.sheetOrder[0]]).toEqual(filter);
  expect(next.sheets[next.sheetOrder[0]].rowData?.[6]?.hd).toBe(1);
});
