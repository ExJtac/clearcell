import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import {
  cellProtection, newProtectionPassword, sheetProtected, structureLocked, verifyProtectionPassword,
  workbookProtection, worksheetProtection,
} from '../src/xlsx-protection';

it('retains Excel workbook structure restrictions, sheet passwords, and locked and unlocked cells', async () => {
  const excel = new ExcelJS.Workbook();
  const sheet = excel.addWorksheet('Review');
  sheet.getCell('A1').value = 'Protected value';
  sheet.getCell('A1').protection = { locked: true, hidden: true };
  sheet.getCell('B1').value = 'Editable value';
  sheet.getCell('B1').protection = { locked: false };
  await sheet.protect('report', { spinCount: 23, formatCells: true, insertRows: true });

  const original = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  const path = 'xl/workbook.xml';
  const xml = await original.file(path)!.async('string');
  original.file(path, xml.replace('<bookViews>', '<workbookProtection workbookPassword="D855" lockStructure="1"/><bookViews>'));
  if (!(await original.file(path)!.async('string')).includes('workbookProtection')) {
    original.file(path, xml.replace('<sheets>', '<workbookProtection workbookPassword="D855" lockStructure="1"/><sheets>'));
  }

  const imported = await importXlsx(await original.generateAsync({ type: 'arraybuffer' }), 'protected.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  const { workbook } = imported.value;
  const row = workbook.sheets[workbook.sheetOrder[0]].cellData![0];
  const current = workbook.sheets[workbook.sheetOrder[0]];
  expect(structureLocked(workbook)).toBe(true);
  expect(sheetProtected(current)).toBe(true);
  expect(cellProtection(row[0])).toEqual({ locked: true, hidden: true });
  expect(cellProtection(row[1])).toEqual({ locked: false, hidden: false });
  const workbookRules = workbookProtection(workbook);
  const sheetRules = worksheetProtection(current);
  expect(sheetRules).toMatchObject({ algorithmName: 'SHA-512', sheet: '1', spinCount: '23', formatCells: '0', insertRows: '0' });
  expect(await verifyProtectionPassword(workbookRules, true, 'structure')).toBe(true);
  expect(await verifyProtectionPassword(workbookRules, true, 'incorrect')).toBe(false);
  expect(await verifyProtectionPassword(sheetRules, false, 'report')).toBe(true);
  expect(await verifyProtectionPassword(sheetRules, false, 'incorrect')).toBe(false);

  const exported = await exportXlsx(workbook);
  const reopen = await importXlsx(exported, 'reopened.xlsx');
  if (!reopen.ok) throw new Error(reopen.error);
  const copy = reopen.value.workbook;
  const target = copy.sheets[copy.sheetOrder[0]];
  expect(workbookProtection(copy)).toEqual(workbookRules);
  expect(worksheetProtection(target)).toEqual(sheetRules);
  expect(cellProtection(target.cellData![0][1])).toEqual({ locked: false, hidden: false });
});

it('creates a salted password verifier interoperable with Excel worksheet protection', async () => {
  const excel = new ExcelJS.Workbook();
  const source = excel.addWorksheet('Protected');
  const password = 'with unicode key ✓';
  const verifier = await newProtectionPassword(password, false);
  expect(verifier).toMatchObject({ algorithmName: 'SHA-512', spinCount: '100000' });

  await source.protect(password, { spinCount: 25 });
  const zip = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = await zip.file(path)!.async('string');
  zip.file(path, xml.replace(/<sheetProtection[^>]*\/>/, `<sheetProtection sheet="1" ${Object.entries(verifier).map(([name, value]) => `${name}="${value}"`).join(' ')}/>`));
  const opened = await importXlsx(await zip.generateAsync({ type: 'arraybuffer' }), 'unicode-password.xlsx');
  if (!opened.ok) throw new Error(opened.error);
  const { workbook } = opened.value;
  const protection = worksheetProtection(workbook.sheets[workbook.sheetOrder[0]]);
  expect(protection).toMatchObject(verifier);
  expect(await verifyProtectionPassword(protection, false, password)).toBe(true);
}, 20_000);
