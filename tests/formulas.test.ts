import { afterEach, expect, it } from 'vitest';
import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import SheetsEn from '@univerjs/sheets/locale/en-US';
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula';
import { UniverSheetsNumfmtPlugin } from '@univerjs/sheets-numfmt';
import '@univerjs/engine-formula/facade';
import '@univerjs/sheets/facade';
import '@univerjs/sheets-formula/facade';
import '@univerjs/sheets-numfmt/facade';
import { blankWorkbook } from '../src/model';
import { exportSnapshot } from '../src/export-snapshot';

let univer: Univer | undefined;
afterEach(() => { univer?.dispose(); univer = undefined; });

it('calculates representative Excel formulas and propagates dependent edits through the real engine', async () => {
  univer = new Univer({ locale: LocaleType.EN_US, locales: { [LocaleType.EN_US]: SheetsEn } });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsFormulaPlugin);
  univer.registerPlugin(UniverSheetsNumfmtPlugin);
  const api = FUniver.newAPI(univer);
  const initial = blankWorkbook();
  initial.sheets[initial.sheetOrder[0]].cellData = { 0: { 5: { f: '=B2*2', si: 'shared-test' } }, 1: { 5: { si: 'shared-test' } }, 2: { 5: { si: 'shared-test' } } };
  const book = api.createWorkbook(initial);
  const sheet = book.getActiveSheet();
  sheet.getRange('A1:B4').setValues([['Item', 'Amount'], ['a', 10], ['b', 20], ['c', 30]]);
  const cases: [string, string | number][] = [
    ['=SUM(B2:B4)', 60], ['=AVERAGE(B2:B4)', 20], ['=MIN(B2:B4)', 10], ['=MAX(B2:B4)', 30],
    ['=COUNT(B2:B4)', 3], ['=COUNTA(A1:A4)', 4], ['=COUNTIF(B2:B4,">15")', 2],
    ['=SUMIF(A2:A4,"b",B2:B4)', 20], ['=IF(B2=10,"yes","no")', 'yes'], ['=IFERROR(1/0,99)', 99],
    ['=ROUND(2.345,2)', 2.35], ['=ABS(-10)', 10], ['=POWER(2,8)', 256], ['=SQRT(81)', 9],
    ['=LEN("Clearcell")', 9], ['=LEFT("Clearcell",5)', 'Clear'], ['=RIGHT("Clearcell",4)', 'cell'],
    ['=CONCATENATE("clear","cell")', 'clearcell'], ['=UPPER("abc")', 'ABC'], ['=TRIM("  a  ")', 'a'],
    ['=VLOOKUP("b",A2:B4,2,FALSE)', 20], ['=INDEX(B2:B4,MATCH("c",A2:A4,0))', 30],
    ['=YEAR(DATE(2024,2,29))', 2024], ['=DAY(DATE(2024,2,29))', 29], ['=MONTH(DATE(2024,2,29))', 2],
    ['=SUMPRODUCT(B2:B4,B2:B4)', 1400], ['=B2*B3+B4', 230], ['=1/0', '#DIV/0!'],
  ];
  sheet.getRange(0, 3, cases.length, 1).setValues(cases.map(([formula]) => [formula]));
  api.getFormula().executeCalculation();
  await expect.poll(() => sheet.getRange('D1').getValue(), { timeout: 5000 }).toBe(60);
  expect(sheet.getRange(0, 3, cases.length, 1).getValues().map(row => row[0])).toEqual(cases.map(([, expected]) => expected));
  sheet.getRange('B2').setValue(40);
  await expect.poll(() => sheet.getRange('D1').getValue(), { timeout: 5000 }).toBe(90);
  expect(sheet.getRange('D2').getValue()).toBe(30);
  expect(sheet.getRange('D9').getValue()).toBe('no');
  await expect.poll(() => sheet.getRange('F3').getValue(), { timeout: 5000 }).toBe(60);
  const exported = exportSnapshot(book).sheets[sheet.getSheetId()].cellData!;
  expect(exported[0][5].f).toBe('=B2*2');
  expect(exported[1][5].f).toBe('=B3*2');
  expect(exported[2][5].f).toBe('=B4*2');
  expect(exported[2][5].si).toBeUndefined();
});
