import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { importXlsx } from '../src/exchange';
import { parseDocument } from '../src/model';
import { evaluatePowerQuery } from '../src/power-query';
import { workbookTables } from '../src/workbook-tables';

it('reads UTF-16 Excel DataMashup definitions and evaluates linked queries against workbook tables', async () => {
  const excel = new ExcelJS.Workbook();
  const sheet = excel.addWorksheet('Sales');
  sheet.addTable({ name: 'Fruit', ref: 'A1', headerRow: true,
    columns: [{ name: 'Item' }, { name: 'Amount' }], rows: [['Apple', 10], ['Pear', 45]] });
  const queries = new JSZip();
  queries.file('Formulas/Section1.m', `section Section1;
shared #"Workbook rows" = Excel.CurrentWorkbook(){[Name="Fruit"]}[Content];
shared Filtered = Table.SelectRows(#"Workbook rows", each [Amount] > 20);`);
  const packageParts = await queries.generateAsync({ type: 'nodebuffer' });
  const mashup = Buffer.alloc(20 + packageParts.length);
  mashup.writeUInt32LE(packageParts.length, 4);
  packageParts.copy(mashup, 8);
  const xml = `\ufeff<?xml version="1.0" encoding="UTF-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">
    ${mashup.toString('base64')}</DataMashup>`;
  const archive = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  archive.file('customXml/item1.xml', Buffer.from(xml, 'utf16le'));
  const relationship = 'xl/worksheets/_rels/sheet1.xml.rels';
  const rels = await archive.file(relationship)!.async('string');
  archive.file(relationship, rels.replace('../tables/table1.xml', '/xl/tables/table1.xml'));

  const imported = await importXlsx(await archive.generateAsync({ type: 'arraybuffer' }), 'sales.xlsx');
  if (!imported.ok) throw new Error(imported.error);

  const restored = parseDocument(JSON.stringify(imported.value));
  if (!restored.ok) throw new Error(restored.error);
  const { workbook } = restored.value;
  const table = workbookTables(workbook)[0];
  expect(table?.name).toBe('Fruit');
  const m = restored.value.queries?.filter(query => query.language === 'm') ?? [];
  expect(m.map(query => query.title)).toEqual(['Workbook rows', 'Filtered']);
  const data = workbook.sheets[table.sheetId].cellData!;
  const rows = [table.columns.map(column => column.name), [data[1][0]!.v!, data[1][1]!.v!], [data[2][0]!.v!, data[2][1]!.v!]];
  const members = new Map(m.map(query => [query.excelMember!.name, query.source]));
  const result = await evaluatePowerQuery(m[1].source, [[null]], false, new Map([[table.name, () => rows]]), { active: 'Filtered', members });
  expect(result).toEqual([['Item', 'Amount'], ['Pear', 45]]);
});

it('keeps worksheet data when an embedded query package is invalid', async () => {
  const excel = new ExcelJS.Workbook();
  excel.addWorksheet('Sales').getCell('A1').value = 88;
  const archive = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  archive.file('customXml/item2.xml', '<DataMashup xmlns="http://schemas.microsoft.com/DataMashup">AAAA</DataMashup>');
  const imported = await importXlsx(await archive.generateAsync({ type: 'arraybuffer' }), 'bad-query.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  expect(imported.value.queries).toBeUndefined();
  expect(imported.value.warnings).toContain('Some Power Query definitions could not be read.');
  const { workbook } = imported.value;
  expect(workbook.sheets[workbook.sheetOrder[0]].cellData?.[0]?.[0]?.v).toBe(88);
});
