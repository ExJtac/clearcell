import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import type { PowerQuery, Scalar } from '../src/analytics';
import { exportXlsx, importXlsx } from '../src/exchange';
import { blankWorkbook, parseDocument } from '../src/model';
import { evaluatePowerQuery } from '../src/power-query';
import { workbookTables } from '../src/workbook-tables';
import { definedNames } from '../src/xlsx-names';
import { queryOutputMetadata } from '../src/queries/load';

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
  const result = await evaluatePowerQuery(m[1].source, [[null]], false, new Map([[table.name, { hasHeader: true, load: () => rows }]]), { active: 'Filtered', members });
  expect(result.rows).toEqual([['Item', 'Amount'], ['Pear', 45]]);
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

it('exports a local workbook range and retained section members as Power Query connections', async () => {
  const workbook = blankWorkbook('Sales export');
  const [sheetId] = workbook.sheetOrder;
  const sheet = workbook.sheets[sheetId];
  sheet.name = "Trader's data";
  const rows: Scalar[][] = [['Item', 'Amount'], ['Apple', 10], ['Pear', 45]];
  rows.forEach((row, r) => row.forEach((v, c) => { (sheet.cellData![r] ??= {})[c] = { v }; }));
  const base = { language: 'm' as const, sheetId, hasHeader: true, range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 } };
  const queries: PowerQuery[] = [
    { ...base, id: 'sales', title: 'Filtered Sales', source: 'Table.SelectRows(Source, each [Amount] > 20)' },
    { ...base, id: 'helper', title: 'Helper', source: '#table({"Test"}, {{7}})', excelMember: { name: 'Helper', group: 'imported', shared: false } },
    { ...base, id: 'shown', title: 'Public view', source: 'Helper', excelMember: { name: 'Public view', group: 'imported', shared: true } },
  ];
  const bytes = await exportXlsx(workbook, undefined, [], [], queries);
  const archive = await JSZip.loadAsync(bytes);
  const rels = await archive.file('xl/_rels/workbook.xml.rels')!.async('string');
  expect(rels).toContain('/customXml" Target="../customXml/item1.xml"');
  expect(rels).toContain('/connections" Target="connections.xml"');
  const links = await archive.file('xl/connections.xml')!.async('string');
  expect(links).toContain('name="Query - Filtered Sales"');
  expect(links).toContain('name="Query - Public view"');
  expect(links).not.toContain('name="Query - Helper"');
  expect(links).toContain('command="SELECT * FROM [Filtered Sales]"');
  const xml = await archive.file('customXml/item1.xml')!.async('string');
  const binary = Buffer.from(/<DataMashup[^>]*>([^<]+)<\/DataMashup>/.exec(xml)![1], 'base64');
  expect(binary.readUInt32LE(0)).toBe(0);
  const archiveEnd = 8 + binary.readUInt32LE(4);
  const permissionsEnd = archiveEnd + 4 + binary.readUInt32LE(archiveEnd);
  const metadataEnd = permissionsEnd + 4 + binary.readUInt32LE(permissionsEnd);
  expect(binary.subarray(archiveEnd + 4, permissionsEnd).toString()).toContain('<FirewallEnabled>true</FirewallEnabled>');
  expect(binary.subarray(metadataEnd)).toEqual(Buffer.from([1, 0, 0, 0, 0]));

  const reopened = await importXlsx(bytes, 'query-export.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const [name] = definedNames(reopened.value.workbook);
  expect(name).toMatchObject({ name: 'ClearcellQuerySource_1', formulaOrRefString: "'Trader''s data'!$A$1:$B$3" });
  const imported = reopened.value.queries?.filter(query => query.language === 'm') ?? [];
  expect(imported.map(query => [query.title, query.excelMember?.shared])).toEqual([
    ['Filtered Sales', true], ['Helper', false], ['Public view', true],
  ]);
  const members = new Map(imported.map(query => [query.title, query.source]));
  const sources = new Map([[name.name, { hasHeader: false, load: () => rows }]]);
  expect((await evaluatePowerQuery(imported[0].source, [[null]], false, sources, { active: 'Filtered Sales', members })).rows)
    .toEqual([['Item', 'Amount'], ['Pear', 45]]);
  expect((await evaluatePowerQuery(imported[2].source, [[null]], false, sources, { active: 'Public view', members })).rows)
    .toEqual([['Test'], [7]]);
});

it('round-trips a Power Query worksheet load through Excel connection and table parts', async () => {
  const workbook = blankWorkbook('Loaded query');
  const [sheetId] = workbook.sheetOrder;
  const sheet = workbook.sheets[sheetId];
  const source: Scalar[][] = [['Item', 'Amount'], ['Apple', 10], ['Pear', 45]];
  source.forEach((row, r) => row.forEach((v, c) => { (sheet.cellData![r] ??= {})[c] = { v }; }));
  const result: Scalar[][] = [source[0], source[2]];
  result.forEach((row, r) => row.forEach((v, c) => { sheet.cellData![r][c + 3] = { v }; }));
  sheet.cellData![0][3].custom = queryOutputMetadata('filtered', result);
  const query: PowerQuery = {
    id: 'filtered', title: 'Filtered; "Sales"', sheetId, language: 'm', hasHeader: true,
    range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 },
    source: 'Table.SelectRows(Source, each [Amount] > 20)',
    load: { sheetId, row: 0, column: 3 },
  };
  const bytes = await exportXlsx(workbook, undefined, [], [], [query]);
  const zip = await JSZip.loadAsync(bytes);
  expect(await zip.file('xl/connections.xml')!.async('string')).toContain('saveData="1"');
  expect(await zip.file('xl/tables/table1.xml')!.async('string')).toContain('ref="D1:E2" tableType="queryTable"');
  expect(await zip.file('xl/tables/_rels/table1.xml.rels')!.async('string')).toContain('Target="../queryTables/queryTable1.xml"');
  expect(await zip.file('xl/queryTables/queryTable1.xml')!.async('string')).toContain('name="ExternalData_1" connectionId="1"');
  const imported = await importXlsx(bytes, 'query-result.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  const [table] = workbookTables(imported.value.workbook);
  const reopened = imported.value.queries?.[0];
  expect(reopened).toMatchObject({ title: query.title, load: { sheetId: table.sheetId, row: 0, column: 3, tableId: table.id } });
  expect(imported.value.workbook.sheets[table.sheetId].cellData?.[0]?.[3]?.custom)
    .toEqual(queryOutputMetadata(reopened!.id, result));
  expect(imported.value.workbook.sheets[table.sheetId].cellData?.[1]?.[4]?.v).toBe(45);
  expect(parseDocument(JSON.stringify(imported.value)).ok).toBe(true);
});
