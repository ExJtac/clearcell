import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { afterEach, expect, it, vi } from 'vitest';
import { CellValueType, LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { FormulaDataModel, UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { SheetInterceptorService, UniverSheetsPlugin } from '@univerjs/sheets';
import SheetsEn from '@univerjs/sheets/locale/en-US';
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula';
import { UniverSheetsNumfmtPlugin } from '@univerjs/sheets-numfmt';
import '@univerjs/engine-formula/facade';
import '@univerjs/sheets/facade';
import '@univerjs/sheets-formula/facade';
import '@univerjs/sheets-numfmt/facade';
import { blankWorkbook } from '../src/model';
import { exportSnapshot } from '../src/export-snapshot';
import { runWorksheetMacro } from '../src/vba/apply';
import { importXlsx, exportXlsx } from '../src/exchange';
import { applyScenario, saveScenarioCatalog, setupChangingCells } from '../src/what-if/scenario-edit';
import { resolveScenario, scenarioCatalog, scenarioPositions } from '../src/what-if/scenarios';
import { defaultSolver, readSolverSetup, saveSolverSetup } from '../src/what-if/solver/model';
import { watchDataTables } from '../src/what-if/live';
import { analyzeWorkbook } from '../src/what-if/analysis';
import { tableMarker, tableInputMarker, workbookDataTables, type DataTable } from '../src/what-if/tables';
import { applyWorksheetWrites } from '../src/worksheet-writes';
import { queryOutputMetadata, refreshQueryOutput } from '../src/queries/load';
import { ClearcellTablesPlugin, WorkbookTableService } from '../src/workbook-tables';
import { ClearcellSpillPlugin } from '../src/formulas/spill';
import { ClearcellWorksheetFunctionsPlugin } from '../src/formulas/worksheet-functions';
import { decodeExcelFormula, encodeExcelFormula } from '../src/formulas/excel-syntax';
import { excelArrayMarker } from '../src/xlsx-arrays';

vi.mock('../src/what-if/client', async () => {
  const { analyzeWorkbook } = await import('../src/what-if/analysis');
  return { runAnalysis: analyzeWorkbook };
});

let univer: Univer | undefined;
afterEach(() => { univer?.dispose(); univer = undefined; });

function startEngine() {
  univer = new Univer({ locale: LocaleType.EN_US, locales: { [LocaleType.EN_US]: SheetsEn } });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverFormulaEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverSheetsPlugin);
  univer.registerPlugin(UniverSheetsFormulaPlugin);
  univer.registerPlugin(UniverSheetsNumfmtPlugin);
  univer.registerPlugin(ClearcellTablesPlugin);
  univer.registerPlugin(ClearcellSpillPlugin);
  univer.registerPlugin(ClearcellWorksheetFunctionsPlugin);
  return FUniver.newAPI(univer);
}

it('normalizes Excel function prefixes and spill references without rewriting quoted text or table headers', () => {
  const formula = `=IF(A1="_xlfn.SEQUENCE(2)",_xlfn._xlws.SORT('Sales Q1'!$B$2#),Table1[Unique(x)])`;
  const decoded = `=IF(A1="_xlfn.SEQUENCE(2)",SORT(ANCHORARRAY('Sales Q1'!$B$2)),Table1[Unique(x)])`;
  expect(decodeExcelFormula(formula)).toBe(decoded);
  expect(encodeExcelFormula(decoded)).toBe(`=IF(A1="_xlfn.SEQUENCE(2)",_xlfn._xlws.SORT(_xlfn.ANCHORARRAY('Sales Q1'!$B$2)),Table1[Unique(x)])`);
});

it('normalizes trim references for Excel exchange and preserves similarly spelled text', () => {
  const source = `=IF(A1="A1.:.B5",_xlfn.TRIMRANGE('O''Brien Q1'!$B$2.:.$C$9),SUM($D:.$D,$2.:$9,Table1[A1:.B5]))`;
  const decoded = `=IF(A1="A1.:.B5",TRIMRANGE(_TRO_ALL('O''Brien Q1'!$B$2:$C$9)),SUM(_TRO_TRAILING($D:$D),_TRO_LEADING($2:$9),Table1[A1:.B5]))`;
  expect(decodeExcelFormula(source)).toBe(decoded);
  expect(encodeExcelFormula(decoded)).toBe(`=IF(A1="A1.:.B5",_xlfn.TRIMRANGE(_xlfn._TRO_ALL('O''Brien Q1'!$B$2:$C$9)),SUM(_xlfn._TRO_TRAILING($D:$D),_xlfn._TRO_LEADING($2:$9),Table1[A1:.B5]))`);
  expect(decodeExcelFormula('=_xlfn.ISOMITTED(argument)+_xlfn._TRO_TRAILING(B:B)')).toBe('=ISOMITTED(argument)+_TRO_TRAILING(B:B)');
});

it('writes Excel aggregation tokens only in PIVOTBY reducer positions', () => {
  const source = '=IF(A1="PIVOTBY(A,B,C,SUM)",SUM(D1),PIVOTBY({1,2},T[Data, Plan],C1,VSTACK(SUM,AVERAGE),0))';
  const encoded = '=IF(A1="PIVOTBY(A,B,C,SUM)",SUM(D1),_xlfn.PIVOTBY({1,2},T[Data, Plan],C1,_xlfn.VSTACK(_xleta.SUM,_xleta.AVERAGE),0))';
  expect(encodeExcelFormula(source)).toBe(encoded);
  expect(encodeExcelFormula(encoded)).toBe(encoded);
  expect(encodeExcelFormula('=PIVOTBY(A:A,B:B,C:C,LAMBDA(vals,SUM(vals)))')).toBe('=_xlfn.PIVOTBY(A:A,B:B,C:C,_xlfn.LAMBDA(vals,SUM(vals)))');
});

it('trims worksheet edges and distinguishes omitted LAMBDA arguments from supplied values', async () => {
  const api = startEngine();
  const workbook = api.createWorkbook(blankWorkbook());
  const sheet = workbook.getActiveSheet();
  sheet.getRange('B2').setValue('North');
  sheet.getRange('B4').setValue('South');
  sheet.getRange('D4').setValue(9);
  sheet.getRange('D5').setFormula('=""');
  const cases: [string, string | number][] = [
    ['=ROWS(TRIMRANGE(A:D))', 4],
    ['=COLUMNS(TRIMRANGE(A1:D9))', 3],
    ['=ROWS(B1:.B9)', 4],
    ['=ROWS(B1.:B9)', 8],
    ['=ROWS(B1.:.B9)', 3],
    ['=ISREF(TRIMRANGE(A1:D9))', 1],
    ['=ROWS(TRIMRANGE(A1:D9,0,3))', 9],
    ['=ROWS(TRIMRANGE({0;FALSE;""}))', 3],
    ['=TRIMRANGE(H1:H9)', '#REF!'],
    ['=TRIMRANGE(B2:B4,4)', '#VALUE!'],
    ['=LAMBDA(x,y,IF(ISOMITTED(y),"missing",x+y))(1,)', 'missing'],
    ['=LAMBDA(x,y,IF(ISOMITTED(y),"missing",x+y))(1,0)', 1],
    ['=LAMBDA(x,y,ISOMITTED(y))(1,H1)', 0],
    ['=LAMBDA(x,y,ISOMITTED(y))(1,"")', 0],
  ];
  sheet.getRange(0, 4, cases.length, 1).setValues(cases.map(([formula]) => [formula]));
  api.getFormula().executeCalculation();
  await expect.poll(() => sheet.getRange('E1').getValue()).toBe(4);
  expect(sheet.getRange(0, 4, cases.length, 1).getValues().map(row => row[0])).toEqual(cases.map(([, expected]) => expected));
  for (const row of [5, 12, 13]) expect(workbook.save().sheets[sheet.getSheetId()].cellData?.[row]?.[4]?.t).toBe(CellValueType.BOOLEAN);
  sheet.getRange('J1').setFormula('=TRIMRANGE(B1:B6)');
  sheet.getRange('K1').setFormula('=COUNTBLANK(TRIMRANGE(B1:B6))');
  await expect.poll(() => sheet.getRange('J1:J3').getValues()).toEqual([['North'], [0], ['South']]);
  expect(sheet.getRange('K1').getValue()).toBe(1);
  sheet.getRange('B7').setValue('East');
  await expect.poll(() => sheet.getRange('E5').getValue()).toBe(6);
});

it('tracks live spill ranges and preserves dynamic array formulas and results through Excel exchange', async () => {
  const api = startEngine();
  const workbook = api.createWorkbook(blankWorkbook());
  const sheet = workbook.getActiveSheet();
  sheet.getRange('D1').setValue(3);
  sheet.getRange('A1').setFormula('=SEQUENCE(D1,2,10,2)');
  sheet.getRange('E1').setFormula('=SUM(A1#)');
  await expect.poll(() => sheet.getRange('E1').getValue()).toBe(90);
  sheet.getRange('D1').setValue(2);
  await expect.poll(() => sheet.getRange('E1').getValue()).toBe(52);
  await expect.poll(() => sheet.getRange('A3:B3').getValues()).toEqual([[null, null]]);
  sheet.getRange('A3').setValue(99);
  sheet.getRange('D1').setValue(3);
  await expect.poll(() => sheet.getRange('A1').getValue()).toBe('#SPILL!');
  await expect.poll(() => sheet.getRange('E1').getValue()).toBe('#REF!');
  applyWorksheetWrites(api, sheet, [{ row: 2, column: 0, kind: 'value', value: null }]);
  await expect.poll(() => sheet.getRange('E1').getValue()).toBe(90);

  const snapshot = exportSnapshot(workbook, univer!.__getInjector().get(FormulaDataModel));
  const bytes = await exportXlsx(snapshot);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
  expect(xml).toMatch(/<c r="A1"[^>]* cm="1"><f t="array" ref="A1:B3">_xlfn\.SEQUENCE\(D1,2,10,2\)<\/f>/);
  expect(xml).toContain('<f>SUM(_xlfn.ANCHORARRAY(A1))</f>');
  expect(await zip.file('xl/metadata.xml')!.async('string')).toContain('dynamicArrayProperties fDynamic="1"');
  const external = new ExcelJS.Workbook();
  await external.xlsx.load(bytes);
  expect(external.worksheets[0].getCell('B3').value).toBe(20);

  const imported = await importXlsx(bytes, 'Spill return.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  const raw = imported.value.workbook.sheets[imported.value.workbook.sheetOrder[0]].cellData;
  expect(raw?.[2]?.[1]?.v).toBeUndefined();
  expect(excelArrayMarker(raw?.[0]?.[0])).toMatchObject({ dynamic: true, range: { endRow: 2, endColumn: 1 } });
  const reopened = api.createWorkbook(imported.value.workbook);
  const restored = reopened.getActiveSheet();
  api.getFormula().executeCalculation();
  await expect.poll(() => restored.getRange('A3:B3').getValues()).toEqual([[18, 20]]);
  await expect.poll(() => restored.getRange('E1').getValue()).toBe(90);
  restored.getRange('D1').setValue(2);
  await expect.poll(() => restored.getRange('E1').getValue()).toBe(52);
  restored.getRange('A3').setValue(99);
  restored.getRange('D1').setValue(3);
  await expect.poll(() => restored.getRange('A1').getValue()).toBe('#SPILL!');
  const blocked = exportSnapshot(reopened, univer!.__getInjector().get(FormulaDataModel));
  const blockedBytes = await exportXlsx(blocked);
  await external.xlsx.load(blockedBytes);
  expect(external.worksheets[0].getCell('A3').value).toBe(99);
  expect(external.worksheets[0].getCell('B3').value).toBeNull();
}, 10000);

it('spills PIVOTBY summaries, recalculates edited values, and applies Japanese full-width conversion', async () => {
  const api = startEngine();
  const workbook = api.createWorkbook(blankWorkbook());
  const sheet = workbook.getActiveSheet();
  sheet.getRange('A1:C5').setValues([
    ['Region', 'Quarter', 'Sales'], ['East', 'Q1', 2], ['West', 'Q2', 9], ['East', 'Q2', 3], ['East', 'Q2', 5],
  ]);
  sheet.getRange('E1').setFormula('=PIVOTBY(A2:A5,B2:B5,C2:C5,SUM)');
  sheet.getRange('J1').setFormula('=PIVOTBY(A2:A5,B2:B5,C2:C5,_xleta.PERCENTOF,0,0,,0,,,2)');
  sheet.getRange('N1').setFormula('=PIVOTBY(A2:A5,,C2:C5,HSTACK(SUM,AVERAGE))');
  sheet.getRange('R1').setFormula('=PIVOTBY(A2:A5,B2:B5,C2:C5,LAMBDA(vals,SUM(vals)*2),0,0,,0)');
  sheet.getRange('V1:V3').setValues([['=JIS("ABC ﾊﾟﾝ ｶﾞｰﾃﾞﾝ ①")'], ['=DBCS("ｶﾀｶﾅ")'], ['=JIS(NA())']]);
  await expect.poll(() => sheet.getRange('E1:H4').getValues()).toEqual([
    ['', 'Q1', 'Q2', 'Total'], ['East', 2, 8, 10], ['West', '', 9, 9], ['Total', 2, 17, 19],
  ]);
  expect(sheet.getRange('K2').getValue()).toBeCloseTo(2 / 19);
  expect(sheet.getRange('N1:O4').getValues()).toEqual([['', 'SUM'], ['East', 10], ['West', 9], ['Total', 19]]);
  expect(sheet.getRange('P1').getValue()).toBe('AVERAGE');
  expect(sheet.getRange('P2').getValue()).toBeCloseTo(10 / 3, 10);
  expect(sheet.getRange('P3:P4').getValues()).toEqual([[9], [4.75]]);
  expect(sheet.getRange('R1:T3').getValues()).toEqual([['', 'Q1', 'Q2'], ['East', 4, 16], ['West', '', 18]]);
  expect(sheet.getRange('V1:V3').getValues()).toEqual([['ＡＢＣ　パン　ガーデン　①'], ['カタカナ'], ['#N/A']]);
  sheet.getRange('C2').setValue(12);
  await expect.poll(() => sheet.getRange('H4').getValue()).toBe(29);
  sheet.getRange('Y1').setFormula('=PIVOTBY(A2:B5,,C2:C5,SUM,0,-2,3)');
  await expect.poll(() => sheet.getRange('Y1:AA6').getValues()).toEqual([
    ['Grand Total', '', 29], ['West', '', 9], ['West', 'Q2', 9], ['East', '', 20], ['East', 'Q1', 12], ['East', 'Q2', 8],
  ]);
  sheet.getRange('AB1').setFormula('=INDEX(E1#,4,4)');
  await expect.poll(() => sheet.getRange('AB1').getValue()).toBe(29);
  const sheetId = sheet.getSheetId();
  await expect(analyzeWorkbook(workbook.save(), {
    kind: 'scenario-summary',
    scenarios: [[{ cell: { sheetId, row: 1, column: 2 }, value: 22 }]],
    results: [{ sheetId, row: 0, column: 27 }],
  })).resolves.toMatchObject({ results: [[29], [39]] });
  const exported = new ExcelJS.Workbook();
  await exported.xlsx.load(await exportXlsx(exportSnapshot(workbook, univer!.__getInjector().get(FormulaDataModel))));
  expect(exported.worksheets[0].getCell('E1').value).toMatchObject({
    formula: '_xlfn.PIVOTBY(A2:A5,B2:B5,C2:C5,_xleta.SUM)', shareType: 'array', ref: 'E1:H4',
  });
  expect(exported.worksheets[0].getCell('H4').value).toBe(29);
  expect(exported.worksheets[0].getCell('V1').value).toMatchObject({ formula: 'DBCS("ABC ﾊﾟﾝ ｶﾞｰﾃﾞﾝ ①")', result: 'ＡＢＣ　パン　ガーデン　①' });
}, 10000);

it('calculates representative Excel formulas and propagates dependent edits through the real engine', async () => {
  const api = startEngine();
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

it('imports, calculates, and exports scoped XLSX names with constants, formulas, and an escaped sheet name', async () => {
  const excel = new ExcelJS.Workbook();
  const data = excel.addWorksheet('Data & Q1');
  const other = excel.addWorksheet('Other');
  data.getCell('A1').value = 60;
  data.getCell('A2').value = 40;
  data.getCell('B1').value = { formula: 'SUM(Amounts)*TaxRate+Offset' };
  other.getCell('B1').value = { formula: 'Offset' };

  // ExcelJS cannot write scoped constants. Build the workbook part independently of Clearcell.
  const zip = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  const path = 'xl/workbook.xml';
  const xml = await zip.file(path)!.async('string');
  zip.file(path, xml.replace('</sheets>', `</sheets><definedNames>
    <definedName name="Amounts" comment="Net &amp; tax">'Data &amp; Q1'!$A$1:$A$2</definedName>
    <definedName name="TaxRate">0.2</definedName>
    <definedName name="Offset">2</definedName>
    <definedName name="Offset" localSheetId="1" hidden="1">7+4</definedName>
  </definedNames>`));

  const result = await importXlsx(await zip.generateAsync({ type: 'arraybuffer' }), 'names.xlsx');
  if (!result.ok) throw new Error(result.error);
  const api = startEngine();
  const book = api.createWorkbook(result.value.workbook);
  api.getFormula().executeCalculation();
  const [first, second] = book.getSheets();
  await expect.poll(() => first.getRange('B1').getValue(), { timeout: 3000 }).toBe(22);
  expect(second.getRange('B1').getValue()).toBe(11);

  const exported = await JSZip.loadAsync(await exportXlsx(exportSnapshot(book)));
  const part = await exported.file(path)!.async('string');
  expect(part).toContain('<definedName name="Amounts" comment="Net &amp; tax">&apos;Data &amp; Q1&apos;!$A$1:$A$2</definedName>');
  expect(part).toContain('<definedName name="Offset" localSheetId="1" hidden="1">7+4</definedName>');
  const reopened = await importXlsx(await exported.generateAsync({ type: 'arraybuffer' }), 'names-export.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const roundTrip = api.createWorkbook(reopened.value.workbook);
  api.getFormula().executeCalculation();
  await expect.poll(() => roundTrip.getSheets()[0].getRange('B1').getValue(), { timeout: 3000 }).toBe(22);
  expect(roundTrip.getSheets()[1].getRange('B1').getValue()).toBe(11);
}, 10000);

it('applies VBA results as one undoable editor command and leaves the sheet untouched on a macro error', async () => {
  const api = startEngine();
  const book = api.createWorkbook(blankWorkbook());
  const sheet = book.getActiveSheet();
  sheet.getRange('A1:A2').setValues([[10], [20]]);
  const macro = { entry: 'Totals', modules: [
    { name: 'Totals', readSource: () => `Sub AddTotal()
Range("A1").Value2 = 12
Range("B1").Formula = "=SUM(A1:A2)"
Call Output.Labels()
End Sub` },
    { name: 'Output', readSource: () => `Sub Labels()
Range("C1").Value = "=literal"
Range("D1").Value = True
End Sub` },
  ] };
  expect(runWorksheetMacro(api, sheet, macro, 'AddTotal')).toBe(4);
  await expect.poll(() => sheet.getRange('B1').getValue()).toBe(32);
  expect(sheet.getRange('C1').getValue()).toBe('=literal');
  expect(sheet.getRange('C1').getFormula()).toBe('');
  expect(runWorksheetMacro(api, sheet, 'Sub Check()\nIf Range("D1").Value Then Range("E1").Value = "truth"\nEnd Sub', 'Check')).toBe(1);
  expect(sheet.getRange('E1').getValue()).toBe('truth');
  book.undo();
  book.undo();
  await expect.poll(() => sheet.getRange('A1').getValue()).toBe(10);
  expect(sheet.getRange('B1').getFormula()).toBe('');
  expect(sheet.getRange('C1').getValue()).toBeNull();
  const broken = { entry: 'Totals', modules: [
    { name: 'Totals', readSource: () => 'Sub Broken()\nRange("A1").Value = 8\nOutput.Fail\nEnd Sub' },
    { name: 'Output', readSource: () => 'Sub Fail()\nRange("A2").Value = 1 / 0\nEnd Sub' },
  ] };
  expect(() => runWorksheetMacro(api, sheet, broken, 'Broken'))
    .toThrow('Division by zero');
  expect(sheet.getRange('A1:A2').getValues()).toEqual([[10], [20]]);
  await book.getWorkbookPermission().setReadOnly();
  expect(() => runWorksheetMacro(api, sheet, macro, 'AddTotal')).toThrow();
  expect(sheet.getRange('A1:A2').getValues()).toEqual([[10], [20]]);

});

it('refreshes a linked query range in one undoable edit without overwriting adjacent worksheet data', async () => {
  const api = startEngine();
  const workbook = api.createWorkbook(blankWorkbook());
  const sheet = workbook.getActiveSheet();
  const load = { sheetId: sheet.getSheetId(), row: 0, column: 0 };
  const source = [['Item', 'Amount'], ['Pear', 45]];
  expect(applyWorksheetWrites(api, sheet, [
    { row: 0, column: 0, kind: 'value', value: 'Item', custom: queryOutputMetadata('produce', source) },
    { row: 0, column: 1, kind: 'value', value: 'Amount' },
    { row: 1, column: 0, kind: 'value', value: 'Pear' },
    { row: 1, column: 1, kind: 'value', value: 45 },
    { row: 2, column: 1, kind: 'value', value: 'Keep' },
  ])).toBe(true);

  expect(() => refreshQueryOutput(api, sheet, load, 'produce', [['Item', 'Amount'], ['Pear', 70], ['Plum', 8]]))
    .toThrow('overwrite cells next to the query output');
  expect(sheet.getRange('A1:B3').getValues()).toEqual([['Item', 'Amount'], ['Pear', 45], [null, 'Keep']]);
  expect(() => refreshQueryOutput(api, sheet, load, 'other', [['Item']])).toThrow('its anchor was cleared');

  refreshQueryOutput(api, sheet, load, 'produce', [['Name'], ['Plum'], ['Pear']]);
  expect(sheet.getRange('A1:B3').getValues()).toEqual([['Name', null], ['Plum', null], ['Pear', 'Keep']]);
  expect(sheet.getRange('A1').getCellData()?.custom).toEqual(queryOutputMetadata('produce', [['Name'], ['Plum'], ['Pear']]));
  workbook.undo();
  await expect.poll(() => sheet.getRange('A1:B3').getValues()).toEqual([['Item', 'Amount'], ['Pear', 45], [null, 'Keep']]);
  expect(sheet.getRange('A1').getCellData()?.custom).toEqual(queryOutputMetadata('produce', source));
});

it('preserves typed query dates in worksheet formulas, XLSX export, and refresh undo', async () => {
  const api = startEngine();
  const workbook = api.createWorkbook(blankWorkbook());
  const sheet = workbook.getActiveSheet();
  const load = { sheetId: sheet.getSheetId(), row: 0, column: 0 };
  const initial = [['Due', 'Other'], [45351, 22]];
  applyWorksheetWrites(api, sheet, [
    { row: 0, column: 0, kind: 'value', value: 'Due', custom: queryOutputMetadata('dates', initial) },
    { row: 0, column: 1, kind: 'value', value: 'Other' },
    { row: 1, column: 0, kind: 'value', value: 45351 },
    { row: 1, column: 1, kind: 'value', value: 22, numberFormat: '0.00' },
    { row: 0, column: 3, kind: 'formula', formula: '=DAY(A2)' },
  ]);
  refreshQueryOutput(api, sheet, load, 'dates', initial, undefined, (row, col) => row === 1 && col === 0 ? 'yyyy-mm-dd' : undefined);
  await expect.poll(() => sheet.getRange('D1').getValue()).toBe(29);
  expect(sheet.getRange('A2').getNumberFormat()).toBe('yyyy-mm-dd');
  expect(sheet.getRange('B2').getNumberFormat()).toBe('0.00');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(await exportXlsx(exportSnapshot(workbook)));
  expect(excel.worksheets[0].getCell('A2').value).toEqual(new Date('2024-02-29T00:00:00Z'));
  expect(excel.worksheets[0].getCell('A2').numFmt).toBe('yyyy-mm-dd');
  refreshQueryOutput(api, sheet, load, 'dates', [['Count', 'Other'], [25, 23]]);
  expect(sheet.getRange('A2').getValue()).toBe(25);
  expect(sheet.getRange('A2').getNumberFormat()).not.toBe('yyyy-mm-dd');
  expect(sheet.getRange('B2').getNumberFormat()).toBe('0.00');
  workbook.undo();
  await expect.poll(() => sheet.getRange('A2').getValue()).toBe(45351);
  expect(sheet.getRange('A2').getNumberFormat()).toBe('yyyy-mm-dd');
});

it('resizes an imported query table with its worksheet values and restores both with one Undo', async () => {
  const api = startEngine();
  const workbook = api.createWorkbook(blankWorkbook());
  const sheet = workbook.getActiveSheet();
  const load = { sheetId: sheet.getSheetId(), row: 0, column: 0, tableId: 'table-loaded' };
  const unitId = workbook.getId();
  const injector = univer!.__getInjector();
  const tables = injector.get(WorkbookTableService);
  const oldRange = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 };
  tables.setTables(unitId, [{
    id: load.tableId, sheetId: load.sheetId, name: 'LoadedSales', range: oldRange,
    columns: [{ name: 'Item' }, { name: 'Amount' }], showHeader: true, showTotals: false,
  }]);
  applyWorksheetWrites(api, sheet, [
    { row: 0, column: 0, kind: 'value', value: 'Item', custom: queryOutputMetadata('load', [['Item', 'Amount'], ['Pear', 45]]) },
    { row: 0, column: 1, kind: 'value', value: 'Amount' },
    { row: 1, column: 0, kind: 'value', value: 'Pear' },
    { row: 1, column: 1, kind: 'value', value: 45 },
    { row: 0, column: 3, kind: 'formula', formula: '=SUM(LoadedSales[Amount])' },
  ]);
  await expect.poll(() => sheet.getRange('D1').getValue()).toBe(45);
  refreshQueryOutput(api, sheet, load, 'load', [
    ['Item', 'Amount', 'Region'], ['Pear', 70, 'East'], ['Plum', 8, 'West'],
  ], { tables, interceptors: injector.get(SheetInterceptorService) });
  expect(tables.tables(unitId)[0].range).toMatchObject({ endRow: 2, endColumn: 2 });
  expect(tables.tables(unitId)[0].columns.at(-1)).toEqual({ name: 'Region' });
  await expect.poll(() => sheet.getRange('D1').getValue()).toBe(78);
  workbook.undo();
  await expect.poll(() => sheet.getRange('D1').getValue()).toBe(45);
  expect(tables.tables(unitId)[0].range).toEqual(oldRange);
  expect(sheet.getRange('B3:C3').getValues()).toEqual([[null, null]]);
});


it('refreshes edited data tables and dependent formulas, and undoes edits without losing table ownership', async () => {
  const api = startEngine();
  const initial = blankWorkbook();
  const [sheetId] = initial.sheetOrder;
  const book = api.createWorkbook(initial);
  const sheet = book.getActiveSheet();
  sheet.getRange('A1:C1').setValues([[3, 5, '=B3+1']]);
  sheet.getRange('B2:B2').setValue('=A1*B1');
  sheet.getRange('A3:B3').setValues([[10, 99]]);
  const first = { sheetId, row: 0, column: 0 };
  const table: DataTable = {
    id: 'example', request: { kind: 'data-table', sheetId, columnInput: first,
      range: { startRow: 1, endRow: 2, startColumn: 0, endColumn: 1 } },
  };
  const report = vi.fn();
  const watcher = watchDataTables(api, book, report);
  try {
    expect(applyWorksheetWrites(api, sheet, [
      { row: 2, column: 1, kind: 'value', value: 50, custom: tableMarker(table, undefined, 2, 1) },
      { row: 0, column: 0, kind: 'custom', custom: tableInputMarker(table, undefined, first) },
    ])).toBe(true);
    expect(workbookDataTables(book.save())).toEqual([table]);
    sheet.getRange('A1:B1').setValues([[4, 6]]);
    await watcher.settle();
    expect(sheet.getRange('A1:B1').getValues()).toEqual([[4, 6]]);
    expect(sheet.getRange('B3').getValue()).toBe(60);
    await expect.poll(() => sheet.getRange('C1').getValue()).toBe(61);

    book.undo();
    await watcher.settle();
    expect(sheet.getRange('A1:B1').getValues()).toEqual([[3, 5]]);
    expect(sheet.getRange('B3').getValue()).toBe(50);
    book.undo();
    await watcher.settle();
    expect(workbookDataTables(book.save())).toEqual([]);
    expect(sheet.getRange('B3').getValue()).toBe(99);
    expect(report).not.toHaveBeenCalled();
  } finally {
    watcher.dispose();
  }
});


it('applies a scenario atomically and follows its changing cell through a row insertion', async () => {
  const api = startEngine();
  const book = api.createWorkbook(blankWorkbook());
  const sheet = book.getActiveSheet();
  sheet.getRange('A1:C1').setValues([[3, 5, '=A1*B1']]);
  sheet.getRange('D3').setValue('Preserved');
  const inputs = setupChangingCells(api, sheet, [
    { row: 0, column: 0, value: 8 },
    { row: 0, column: 1, value: 7 },
  ]);
  const scenario = { id: 'growth', name: 'Growth', inputs };
  saveScenarioCatalog(sheet, { scenarios: [scenario] });
  expect(scenarioCatalog(book.save().sheets[sheet.getSheetId()])).toMatchObject({ scenarios: [scenario] });
  applyScenario(api, sheet, scenario);
  await expect.poll(() => sheet.getRange('C1').getValue()).toBe(56);
  expect(sheet.getRange('D3').getValue()).toBe('Preserved');
  book.undo();
  expect(sheet.getRange('A1:B1').getValues()).toEqual([[3, 5]]);
  await expect.poll(() => sheet.getRange('C1').getValue()).toBe(15);
  sheet.insertRowsBefore(0, 1);
  expect(resolveScenario(scenario, scenarioPositions(book.save().sheets[sheet.getSheetId()])).map(input => input.row)).toEqual([1, 1]);
  applyScenario(api, sheet, scenario);
  expect(sheet.getRange('A1:B1').getValues()).toEqual([[null, null]]);
  expect(sheet.getRange('A2:B2').getValues()).toEqual([[8, 7]]);
  await expect.poll(() => sheet.getRange('C2').getValue()).toBe(56);
  await book.getWorkbookPermission().setReadOnly();
  expect(() => applyScenario(api, sheet, scenario)).toThrow();
});


it('persists Solver models as worksheet-scoped Excel names, preserving unrelated names', async () => {
  const api = startEngine();
  const book = api.createWorkbook(blankWorkbook());
  const sheet = book.getActiveSheet();
  sheet.setName('Cost & yield');
  const definedName = book.newDefinedNameBuilder().setName('AssumedCost').setFormula('20').setScopeToWorkbook().build();
  book.insertDefinedNameBuilder(definedName);
  const setup = defaultSolver('C4', 'A1:B1, D3');
  setup.constraints = [
    { left: 'D3', relation: '<=', right: 'SUM(A2,B2)' },
    { left: 'A1:B1', relation: 'integer', right: '' },
  ];
  saveSolverSetup(api, book, sheet, setup);
  const initial = readSolverSetup(book.save(), sheet.getSheetId());
  expect(initial).toMatchObject({
    objective: "'Cost & yield'!$C$4",
    variables: "'Cost & yield'!$A$1:$B$1,'Cost & yield'!$D$3",
    constraints: [{ right: 'SUM(A2,B2)' }, { relation: 'integer' }],
  });
  const other = book.insertSheet('Another model');
  saveSolverSetup(api, book, other, { ...setup, direction: 'min' });
  saveSolverSetup(api, book, sheet, { ...setup, constraints: setup.constraints.slice(1) });
  expect(readSolverSetup(book.save(), other.getSheetId())).toMatchObject({ direction: 'min', constraints: [{ relation: '<=' }, { relation: 'integer' }] });
  expect(book.getDefinedName('AssumedCost')?.getFormulaOrRefString()).toBe('=20');
  const xlsx = await exportXlsx(exportSnapshot(book));
  const reopened = await importXlsx(xlsx, 'solver-model.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const snapshot = reopened.value.workbook;
  expect(readSolverSetup(snapshot, snapshot.sheetOrder[0])).toMatchObject({
    objective: "'Cost & yield'!$C$4", constraints: [{ relation: 'integer', left: "'Cost & yield'!$A$1:$B$1" }],
  });
});
