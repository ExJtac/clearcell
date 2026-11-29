import { DataValidationErrorStyle, DataValidationImeMode, DataValidationOperator, DataValidationRenderMode, DateSystem, RANGE_TYPE, type ISheetDataValidationRule, type IWorkbookData } from '@univerjs/core';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import { blankWorkbook, parseDocument } from '../src/model';

const worksheetPart = 'xl/worksheets/sheet1.xml';
const validationResource = 'SHEET_DATA_VALIDATION_PLUGIN';

function rulesFor(book: IWorkbookData, index = 0): ISheetDataValidationRule[] {
  return JSON.parse(book.resources?.find(resource => resource.name === validationResource)?.data ?? '{}')[book.sheetOrder[index]] ?? [];
}

async function excelInput() {
  const excel = new ExcelJS.Workbook();
  const sheet = excel.addWorksheet('Orders');
  sheet.getCell('A1').value = 'Plan';
  sheet.getCell('F2').value = 7;
  const options = excel.addWorksheet('Product options');
  options.getCell('A1').value = 'Basic';
  options.getCell('A2').value = 'Premium';
  excel.definedNames.add("'Product options'!$A$1:$A$2", 'ProductValues');
  const zip = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  const xml = await zip.file(worksheetPart)!.async('string');
  const classic = `<dataValidations count="8">
    <dataValidation type="list" sqref="A2 A4:A6" allowBlank="true" showDropDown="1" showErrorMessage="1" showInputMessage="1" errorStyle="warning" imeMode="off" promptTitle="Plan &amp; quantity" prompt="Pick a plan_x000A_Do not type _x005F_x0031_" errorTitle="Check plan" error="Choose from the options"><formula1>"Basic,Premium"</formula1></dataValidation>
    <dataValidation type="whole" operator="greaterThan" sqref="B2:B1048576" showErrorMessage="1"><formula1>F2</formula1></dataValidation>
    <dataValidation type="custom" sqref="C2:C5" showErrorMessage="1"><formula1>AND(ISNUMBER(C2),C2&gt;0)</formula1></dataValidation>
    <dataValidation type="date" sqref="D2" showErrorMessage="1"><formula1>44927</formula1><formula2>DATE(2023,12,31)</formula2></dataValidation>
    <dataValidation type="time" operator="greaterThanOrEqual" sqref="E2"><formula1>0.5</formula1></dataValidation>
    <dataValidation type="list" sqref="G2"><formula1>ProductValues</formula1></dataValidation>
    <dataValidation sqref="H1:H1048576" showInputMessage="1" prompt="Comments"/>
    <dataValidation type="decimal" sqref="XFE1"><formula1>0</formula1><formula2>1</formula2></dataValidation>
  </dataValidations>`;
  const extension = `<extLst><ext uri="{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
    <x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="1">
      <x14:dataValidation type="list" allowBlank="1" showErrorMessage="1"><x14:formula1><xm:f>'Product options'!$A$1:$A$2</xm:f></x14:formula1><xm:sqref>A3</xm:sqref></x14:dataValidation>
    </x14:dataValidations></ext></extLst>`;
  zip.file(worksheetPart, xml.replace('</sheetData>', `</sheetData>${classic}`).replace('</worksheet>', `${extension}</worksheet>`));
  return zip.generateAsync({ type: 'arraybuffer' });
}

it('maps Excel data validation to editable workbook rules without expanding large ranges', async () => {
  const imported = await importXlsx(await excelInput(), 'orders.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  const { workbook, warnings } = imported.value;
  expect(warnings).toContain('1 incomplete or unsupported data validation rule(s) were omitted.');
  expect(workbook.sheets[workbook.sheetOrder[0]].rowCount).toBe(1000);
  const rules = rulesFor(workbook);
  expect(rules).toMatchObject([
    { type: 'list', formula1: '["Basic","Premium"]', allowBlank: true, showDropDown: false, renderMode: DataValidationRenderMode.TEXT,
      errorStyle: DataValidationErrorStyle.WARNING, imeMode: DataValidationImeMode.OFF, showInputMessage: true, showErrorMessage: true,
      promptTitle: 'Plan & quantity', prompt: 'Pick a plan\nDo not type _x0031_', errorTitle: 'Check plan', error: 'Choose from the options',
      ranges: [{ startRow: 1, endRow: 1 }, { startRow: 3, endRow: 5 }] },
    { type: 'whole', formula1: '=F2', operator: DataValidationOperator.GREATER_THAN, ranges: [{ startRow: 1, endRow: 1_048_575 }] },
    { type: 'custom', formula1: '=AND(ISNUMBER(C2),C2>0)' },
    { type: 'date', formula1: '44927', formula2: '=DATE(2023,12,31)' },
    { type: 'time', formula1: '0.5', showErrorMessage: false },
    { type: 'list', formula1: '=ProductValues' },
    { type: 'any', prompt: 'Comments', ranges: [{ rangeType: RANGE_TYPE.COLUMN }] },
    { type: 'list', formula1: "='Product options'!$A$1:$A$2", renderMode: DataValidationRenderMode.ARROW },
  ]);
  expect(parseDocument(JSON.stringify(imported.value))).toEqual(imported);

  const bytes = await exportXlsx(workbook);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file(worksheetPart)!.async('string');
  expect(xml).toContain('<dataValidations count="7">');
  expect(xml).toContain('<x14:dataValidations');
  expect(xml).toContain('sqref="B2:B1048576"');
  expect(xml).toContain('<xm:sqref>A3</xm:sqref>');
  expect(xml.indexOf('<dataValidations')).toBeLessThan(xml.indexOf('<pageMargins'));
  const reopened = await importXlsx(bytes, 'orders-edited.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const withoutIds = (entries: ISheetDataValidationRule[]) => entries.map(({ uid, ...rule }) => rule);
  expect(withoutIds(rulesFor(reopened.value.workbook))).toEqual(withoutIds(rules));
});

it('exports long and comma-containing lists as Excel ranges and converts dates in the workbook date system', async () => {
  const workbook = blankWorkbook('Literal dropdowns');
  workbook.dateSystem = DateSystem.Date1904;
  const sheet = workbook.sheetOrder[0];
  const items = ['=North', 'Los Angeles, CA', '  West  ', 'a'.repeat(255)];
  const source = [
    { uid: 'source', type: 'list', ranges: [{ startRow: 0, startColumn: 0, endRow: 2, endColumn: 0 }], formula1: JSON.stringify(items) },
    { uid: 'another', type: 'list', ranges: [{ startRow: 0, startColumn: 1, endRow: 0, endColumn: 1 }], formula1: JSON.stringify(items) },
    { uid: 'date', type: 'date', operator: 'greaterThan', ranges: [{ startRow: 0, startColumn: 2, endRow: 0, endColumn: 2 }], formula1: '1904-01-02' },
  ];
  workbook.resources = [{ name: validationResource, data: JSON.stringify({ [sheet]: source }) }];
  const bytes = await exportXlsx(workbook);
  expect(rulesFor(workbook)[0].formula1).toBe(JSON.stringify(items));
  const reopened = await importXlsx(bytes, 'dropdowns.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const result = reopened.value.workbook;
  expect(result.sheetOrder).toHaveLength(2);
  const lists = result.sheets[result.sheetOrder[1]];
  expect(lists.hidden).toBe(2);
  expect(items.map((_, index) => lists.cellData?.[index]?.[0]?.v)).toEqual(items);
  expect(rulesFor(result).sort((a, b) => a.ranges[0].startColumn - b.ranges[0].startColumn).map(rule => rule.formula1)).toEqual([
    "='Validation lists'!$A$1:$A$4", "='Validation lists'!$A$1:$A$4", '1',
  ]);
});
