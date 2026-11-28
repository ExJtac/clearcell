import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import { parseDocument } from '../src/model';

const projectBytes = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 3, 7, 0, 8);
const signatureBytes = Uint8Array.of(48, 2, 13, 16);
const workbookRelationships = 'xl/_rels/workbook.xml.rels';
const signatureRelationship = 'http://schemas.microsoft.com/office/2020/07/relationships/vbaProjectSignatureV3';

async function fixture(projectTarget = '/xl/vba/Project.bin') {
  const source = new ExcelJS.Workbook();
  source.addWorksheet('Sales').getCell('A1').value = 35;
  source.addWorksheet('Costs').getCell('A1').value = 20;
  const zip = await JSZip.loadAsync(await source.xlsx.writeBuffer());
  const change = async (part: string, edit: (xml: string) => string) => {
    zip.file(part, edit(await zip.file(part)!.async('string')));
  };
  await change('xl/workbook.xml', xml => xml.replace('<workbookPr ', '<workbookPr codeName="MyBook" '));
  for (const [index, code] of ['SalesMacro', 'CostsMacro'].entries()) {
    await change(`xl/worksheets/sheet${index + 1}.xml`, xml =>
      xml.replace(/(<worksheet\b[^>]*>)/, `$1<sheetPr codeName="${code}"/>`));
  }
  await change(workbookRelationships, xml => xml.replace('</Relationships>',
    `<Relationship Id="rIdMacro" Target="${projectTarget}" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject"/></Relationships>`));
  await change('[Content_Types].xml', xml => xml
    .replace('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
    .replace('</Types>', '<Override PartName="/xl/vba/Project.bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/xl/vba/signatures/Signature.bin" ContentType="application/vnd.ms-office.vbaProjectSignatureV3"/></Types>'));
  // These stand-ins test byte preservation, not executable VBA or signature validity.
  zip.file('xl/vba/Project.bin', projectBytes);
  zip.file('xl/vba/signatures/Signature.bin', signatureBytes);
  zip.file('xl/vba/_rels/Project.bin.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Target="signatures/Signature.bin" Type="${signatureRelationship}"/>
  </Relationships>`);
  return zip.generateAsync({ type: 'arraybuffer' });
}

it('retains VBA and signature bytes, codenames, and worksheet edits in a macro-enabled round-trip', async () => {
  const result = await importXlsx(await fixture(), 'budget.xlsm');
  if (!result.ok) throw new Error(result.error);
  const { workbook, vba } = result.value;
  const [sales, costs] = workbook.sheetOrder;
  expect(workbook.name).toBe('budget');
  expect(vba).toMatchObject({
    workbookCodeName: 'MyBook',
    sheetCodeNames: { [sales]: 'SalesMacro', [costs]: 'CostsMacro' },
  });
  expect(parseDocument(JSON.stringify(result.value))).toEqual(result);

  workbook.sheetOrder.reverse();
  workbook.sheets[sales].name = 'Revenue';
  workbook.sheets[sales].cellData![0][0].v = 45;
  const bytes = await exportXlsx(workbook, vba!);
  const zip = await JSZip.loadAsync(bytes);
  expect(await zip.file('xl/vbaProject.bin')!.async('uint8array')).toEqual(projectBytes);
  expect(await zip.file('xl/vbaProjectSignatureV3.bin')!.async('uint8array')).toEqual(signatureBytes);
  expect(await zip.file('xl/_rels/vbaProject.bin.rels')!.async('string')).toContain(signatureRelationship);
  expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('application/vnd.ms-excel.sheet.macroEnabled.main+xml');
  const reopened = await importXlsx(bytes, 'edited.xlsm');
  if (!reopened.ok) throw new Error(reopened.error);
  const [first, second] = reopened.value.workbook.sheetOrder;
  expect(reopened.value.workbook.sheets[second]).toMatchObject({ name: 'Revenue', cellData: { 0: { 0: { v: 45 } } } });
  expect(reopened.value.vba?.sheetCodeNames).toEqual({ [first]: 'CostsMacro', [second]: 'SalesMacro' });
  expect(reopened.value.vba?.workbookCodeName).toBe('MyBook');

  const xlsx = await JSZip.loadAsync(await exportXlsx(workbook));
  expect(xlsx.file('xl/vbaProject.bin')).toBeNull();
  workbook.sheetOrder = [sales];
  await expect(exportXlsx(workbook, vba)).rejects.toThrow('associated with VBA was removed');
});

it('does not follow an external VBA project target', async () => {
  const result = await importXlsx(await fixture('https://example.invalid/Project.bin'), 'external.xlsm');
  expect(result).toMatchObject({ ok: false, error: expect.stringContaining('invalid internal relationship target') });
});
