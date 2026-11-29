import { DateSystem } from '@univerjs/core';
import { utils, write, type CellObject } from 'xlsx';
import { expect, it } from 'vitest';
import { importBinaryExcel } from '../src/binary-excel';
import { exportXlsx, importXlsx } from '../src/exchange';
import { definedNames } from '../src/xlsx-names';

it('reads an XLS cell formula and carries its cached value and expression into XLSX', async () => {
  const sheet = utils.aoa_to_sheet([[2, 3, 5]]);
  // BIFF8 formula tokens for two integer operands followed by addition.
  (sheet.C1 as CellObject & { bf: number[] }).bf = [7, 0, 0x1e, 2, 0, 0x1e, 3, 0, 0x03];
  const binary = write(utils.book_new(sheet, 'Arithmetic'), { type: 'array', bookType: 'biff8' }) as ArrayBuffer;
  const parsed = await importBinaryExcel(binary, 'arithmetic.xls');
  if (!parsed.ok) throw new Error(parsed.error);
  const { workbook } = parsed.value;
  expect(workbook.sheets[workbook.sheetOrder[0]].cellData?.[0]?.[2]).toMatchObject({ f: '=2+3', v: 5 });
  const upgraded = await importXlsx(await exportXlsx(workbook), 'arithmetic.xlsx');
  if (!upgraded.ok) throw new Error(upgraded.error);
  const copy = upgraded.value.workbook;
  expect(copy.sheets[copy.sheetOrder[0]].cellData?.[0]?.[2]).toMatchObject({ f: '=2+3', v: 5 });
});

it('imports XLSB sheets, number formats, ranges and hidden worksheets', async () => {
  const sheet = utils.aoa_to_sheet([['Year end', 1461], ['Ready', true]]);
  sheet.B1.z = 'yyyy-mm-dd';
  sheet['!merges'] = [{ s: { r: 2, c: 0 }, e: { r: 2, c: 1 } }];
  sheet['!cols'] = [{ wpx: 200 }, { hidden: true }];
  const file = utils.book_new(sheet, 'Summary');
  utils.book_append_sheet(file, utils.aoa_to_sheet([['Source']]), 'Archive');
  file.Workbook = { WBProps: { date1904: true }, Sheets: [{ Hidden: 0 }, { Hidden: 2 }],
    Names: [{ Name: 'YearEnd', Ref: 'Summary!$B$1' }] };
  const binary = write(file, { type: 'array', bookType: 'xlsb' }) as ArrayBuffer;
  const parsed = await importBinaryExcel(binary, 'report.xlsb');
  if (!parsed.ok) throw new Error(parsed.error);
  const { workbook } = parsed.value;
  const [first, second] = workbook.sheetOrder;
  expect(workbook.dateSystem).toBe(DateSystem.Date1904);
  expect(workbook.sheets[first]).toMatchObject({
    name: 'Summary', cellData: { 0: { 1: { v: 1461, s: { n: { pattern: 'yyyy-mm-dd' } } } }, 1: { 1: { v: true } } },
    mergeData: [{ startRow: 2, endRow: 2, startColumn: 0, endColumn: 1 }],
    columnData: { 1: { hd: 1 } },
  });
  expect(workbook.sheets[second]).toMatchObject({ name: 'Archive', hidden: 2 });
  expect(definedNames(workbook)[0]).toMatchObject({ name: 'YearEnd', formulaOrRefString: 'Summary!$B$1' });
});

it('rejects a text file renamed as XLS', async () => {
  const bytes = new TextEncoder().encode('id,total\n001,2').buffer;
  const result = await importBinaryExcel(bytes, 'list.xls');
  expect(result).toMatchObject({ ok: false, error: expect.stringContaining('XLS workbook header') });
});
