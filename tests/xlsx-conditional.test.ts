import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import type { IWorkbookData } from '@univerjs/core';
import type { IConditionFormattingRule } from '@univerjs/preset-sheets-conditional-formatting';
import { expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import { parseDocument } from '../src/model';

const resourceName = 'SHEET_CONDITIONAL_FORMATTING_PLUGIN';
const worksheetPart = 'xl/worksheets/sheet1.xml';

function rulesFor(book: IWorkbookData): IConditionFormattingRule[] {
  const resource = book.resources?.find(item => item.name === resourceName);
  return resource ? JSON.parse(resource.data)[book.sheetOrder[0]] : [];
}

async function excelFixture() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Orders');
  sheet.addRows([
    ['Status', 'Quantity', 'Target', 'Score'],
    ['Priority', 16, 10, -1],
    ['Regular', 3, 5, 30],
    ['Priority', 110, 15, 70],
  ]);
  sheet.addConditionalFormatting({ ref: 'B2:B4', rules: [{
    type: 'cellIs', operator: 'greaterThan', formulae: [12], priority: 2,
    style: { font: { bold: true, color: { argb: 'FF9C0006' } }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } } },
  }] });
  sheet.addTable({
    name: 'OrdersTable', ref: 'F1', columns: [{ name: 'Item', filterButton: true }, { name: 'Score' }], rows: [['Sample', 1]],
  });
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const table = await zip.file('xl/tables/table1.xml')!.async('string');
  zip.file('xl/tables/table1.xml', table.replace(/<filterColumn colId="0"[^>]*\/>/,
    '<filterColumn colId="0"><iconFilter iconSet="3TrafficLights1" iconId="1"/></filterColumn>'));
  const xml = await zip.file(worksheetPart)!.async('string');
  const conditional = `
    <conditionalFormatting sqref="B2:B4 D2"><cfRule type="expression" dxfId="0" priority="1" stopIfTrue="1"><formula>$A2="Priority"</formula></cfRule></conditionalFormatting>
    <conditionalFormatting sqref="A2:A4"><cfRule type="duplicateValues" dxfId="0" priority="3"/></conditionalFormatting>
    <conditionalFormatting sqref="C2:C4"><cfRule type="cellIs" operator="greaterThanOrEqual" dxfId="0" priority="4"><formula>B2</formula></cfRule></conditionalFormatting>
    <conditionalFormatting sqref="B2:B4"><cfRule type="aboveAverage" aboveAverage="0" equalAverage="1" priority="5" dxfId="0"/></conditionalFormatting>
    <conditionalFormatting sqref="D2:D4"><cfRule type="colorScale" priority="6"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting>
    <conditionalFormatting sqref="D2:D4"><cfRule type="dataBar" priority="7"><dataBar showValue="0"><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>
    <conditionalFormatting sqref="D2:D4"><cfRule type="iconSet" priority="8"><iconSet iconSet="3Arrows" reverse="1"><cfvo type="percent" val="0"/><cfvo type="percent" val="33" gte="0"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>
  `;
  const extensions = `<extLst><ext uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}"
    xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
    <x14:conditionalFormattings><x14:conditionalFormatting>
      <x14:cfRule type="iconSet" priority="9" id="{09A181F3-081A-491B-B920-6F050601CA86}">
        <x14:iconSet custom="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>30</xm:f></x14:cfvo>
          <x14:cfIcon iconSet="3Signs" iconId="0"/><x14:cfIcon iconSet="3Flags" iconId="1"/><x14:cfIcon iconSet="3Symbols2" iconId="2"/>
        </x14:iconSet>
      </x14:cfRule><xm:sqref>C2:C4</xm:sqref>
    </x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`;
  zip.file(worksheetPart, xml.replace('<pageMargins', conditional + '<pageMargins').replace('</worksheet>', extensions + '</worksheet>'));
  return zip.generateAsync({ type: 'arraybuffer' });
}

it('preserves conditional formatting order, styles, formulas and visual rules across Excel round trips', async () => {
  const imported = await importXlsx(await excelFixture(), 'conditional.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  expect(imported.value.warnings).toContain('1 advanced Excel table filter(s) were omitted.');
  const rules = rulesFor(imported.value.workbook);
  expect(rules).toMatchObject([
    { stopIfTrue: true, ranges: [{ startRow: 1, endRow: 3 }, { startColumn: 3 }], rule: { subType: 'formula', value: '=$A2="Priority"', style: { cl: { rgb: '#9C0006' }, bg: { rgb: '#FFC7CE' }, bl: 1 } } },
    { rule: { subType: 'number', operator: 'greaterThan', value: 12 } },
    { rule: { subType: 'duplicateValues' } },
    { rule: { subType: 'formula', value: '=C2>=(B2)' } },
    { rule: { subType: 'average', operator: 'lessThanOrEqual' } },
    { rule: { type: 'colorScale', config: [{ color: '#F8696B' }, { value: { type: 'percentile', value: 50 } }, { color: '#63BE7B' }] } },
    { rule: { type: 'dataBar', isShowValue: false, config: { positiveColor: '#638EC6' } } },
    { rule: { type: 'iconSet', config: [{}, { operator: 'greaterThan' }, {}] } },
    { rule: { type: 'iconSet', config: [{ iconType: '3Symbols2' }, { iconType: '3Flags' }, { iconType: '3Signs' }] } },
  ]);
  expect(parseDocument(JSON.stringify(imported.value))).toEqual(imported);

  const bytes = await exportXlsx(imported.value.workbook);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file(worksheetPart)!.async('string');
  expect(xml).toContain('priority="1" stopIfTrue="1"');
  expect(xml).toContain('<x14:conditionalFormattings>');
  expect(xml).toContain('iconSet="3Arrows" showValue="1" reverse="1"');
  expect(await zip.file('xl/styles.xml')!.async('string')).toContain('<dxfs count="1">');
  const reopened = await importXlsx(bytes, 'conditional-round-trip.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const content = (entries: IConditionFormattingRule[]) => entries.map(({ cfId, ...entry }) => entry);
  expect(content(rulesFor(reopened.value.workbook))).toEqual(content(rules));
});
