import type { IWorkbookData } from '@univerjs/core';
import JSZip from 'jszip';
import type { PowerQuery } from './analytics';
import { readPowerQuerySection } from './power-query';
import { queryOutputRange } from './queries/load';
import { workbookTables, type WorkbookTable } from './workbook-tables';
import type { ExcelQueryTableBinding } from './xlsx-tables';
import { definedNames, type ExcelName } from './xlsx-names';
import {
  addRelationship, addRootChildren, contentTypesPart, contentTypeNamespace, maxColumns, maxRows, readPart, reference,
  spreadsheetNamespace, workbookPart, xmlDeclaration, xmlText,
} from './xlsx-package';
import { mashupNamespace } from './xlsx-queries';

const escapeM = { '"': '""', '#(': '#(#)(', '\r': '#(cr)', '\n': '#(lf)', '\t': '#(tab)' };
const mString = (text: string) => `"${text.replace(/#\(|["\r\n\t]/g, match => escapeM[match as keyof typeof escapeM])}"`;

type ExportedQuery = { name: string; shared: boolean; source: string; table?: WorkbookTable };
type QueryExport = {
  names: ExcelName[]; members: ExportedQuery[]; section: string;
  tables: WorkbookTable[]; tableBindings: ReadonlyMap<string, ExcelQueryTableBinding>;
};

export async function prepareExcelQueries(book: IWorkbookData, queries: readonly PowerQuery[]): Promise<QueryExport> {
  const originalTables = workbookTables(book);
  const tables = [...originalTables];
  const reserved = new Set([
    ...definedNames(book).map(name => name.name.toLowerCase()),
    ...tables.flatMap(table => [table.name, table.matchName ?? table.name].map(name => name.toLowerCase())),
  ]);
  const names: ExcelName[] = [];
  const claimedQueries = new Set<string>();
  for (const query of queries) {
    const member = query.excelMember;
    if (!member) continue;
    const key = member.name.toLowerCase();
    if (claimedQueries.has(key)) throw new Error(`Two imported Power Queries are named "${member.name}".`);
    claimedQueries.add(key);
  }

  let nextRange = 1;
  let nextTable = 1;
  const tableFor = (query: PowerQuery): WorkbookTable | undefined => {
    if (!query.load || query.excelMember?.shared === false) return undefined;
    const load = query.load;
    const sheet = book.sheets[load.sheetId];
    const range = queryOutputRange(sheet?.cellData?.[load.row]?.[load.column], load, query.id);
    if (!sheet || !range) return undefined;
    if (range.endRow >= (sheet.rowCount ?? maxRows) || range.endColumn >= (sheet.columnCount ?? maxColumns)
      || range.endRow >= maxRows || range.endColumn >= maxColumns) {
      throw new Error(`The worksheet output of "${query.title}" is outside Excel’s worksheet dimensions.`);
    }
    const columns = Array.from({ length: range.endColumn - range.startColumn + 1 }, (_, index) => {
      const header = sheet.cellData?.[range.startRow]?.[range.startColumn + index]?.v;
      return { name: typeof header === 'string' ? header : '' };
    });
    if (columns.some(column => !column.name.trim() || column.name.length > 255)
      || new Set(columns.map(column => column.name.toLowerCase())).size !== columns.length) {
      throw new Error(`"${query.title}" needs unique, nonempty output headers of at most 255 characters for Excel export. Refresh its worksheet output first.`);
    }
    const overlaps = tables.filter(table => table.sheetId === load.sheetId
      && table.range.startRow <= range.endRow && table.range.endRow >= range.startRow
      && table.range.startColumn <= range.endColumn && table.range.endColumn >= range.startColumn);
    if (overlaps.length) {
      const [existing] = overlaps;
      if (overlaps.length === 1 && originalTables.includes(existing) && existing.showHeader && !existing.showTotals
        && existing.range.startRow === range.startRow && existing.range.endRow === range.endRow
        && existing.range.startColumn === range.startColumn && existing.range.endColumn === range.endColumn
        && existing.columns.every((column, index) => column.name === columns[index]?.name && !column.calculatedFormula)) {
        return existing;
      }
      throw new Error(`The worksheet output of "${query.title}" overlaps another Excel table.`);
    }
    let name: string;
    do { name = `ClearcellQueryResult_${nextTable++}`; } while (reserved.has(name.toLowerCase()));
    reserved.add(name.toLowerCase());
    const table = { id: crypto.randomUUID(), name, sheetId: load.sheetId, range, columns,
      showHeader: true, showTotals: false, style: { name: 'TableStyleMedium2', rowStripes: true }, filter: { ref: range } };
    tables.push(table);
    return table;
  };
  const members = queries.map((query): ExportedQuery => {
    const table = tableFor(query);
    if (query.excelMember) {
      return { name: query.excelMember.name, shared: query.excelMember.shared !== false, source: query.source, table };
    }
    const base = query.title.trim() || 'Query';
    let name = base;
    for (let suffix = 2; claimedQueries.has(name.toLowerCase()); suffix++) name = `${base} ${suffix}`;
    claimedQueries.add(name.toLowerCase());

    const sheet = book.sheets[query.sheetId];
    const range = query.range;
    if (!sheet || range.endRow >= (sheet.rowCount ?? maxRows) || range.endColumn >= (sheet.columnCount ?? maxColumns)) {
      throw new Error(`The source range of "${query.title}" is unavailable.`);
    }
    let rangeName: string;
    do { rangeName = `ClearcellQuerySource_${nextRange++}`; } while (reserved.has(rangeName.toLowerCase()));
    const sheetName = (sheet.name ?? 'Sheet').replaceAll("'", "''");
    const coordinates = reference(range).replace(/([A-Z]+)(\d+)/g, (_address, column, row) => `$${column}$${row}`);
    names.push({ name: rangeName, definition: `'${sheetName}'!${coordinates}` });

    const selection = `Excel.CurrentWorkbook(){[Name=${mString(rangeName)}]}[Content]`;
    const source = query.hasHeader ? `Table.PromoteHeaders(${selection}, [PromoteAllScalars = true])` : selection;
    return { name, shared: true, source: `let Source = ${source} in (\n${query.source}\n)`, table };
  });

  const section = 'section Section1;\n\n' + members.map(member =>
    `${member.shared ? 'shared ' : ''}#${mString(member.name)} = (\n${member.source}\n);`,
  ).join('\n\n') + '\n';
  await readPowerQuerySection(section);
  const tableBindings = new Map<string, ExcelQueryTableBinding>();
  members.filter(member => member.shared).forEach(({ table }, index) => {
    if (!table) return;
    if (tableBindings.has(table.id)) throw new Error(`Multiple Power Queries use the "${table.name}" worksheet table.`);
    tableBindings.set(table.id, { connectionId: index + 1, name: `ExternalData_${index + 1}` });
  });
  return { names, members, section, tables, tableBindings };
}

function versionedRecords(records: Uint8Array[]) {
  const bytes = new Uint8Array(4 + records.reduce((size, record) => size + 4 + record.length, 0));
  const view = new DataView(bytes.buffer);
  let position = 4;
  for (const record of records) {
    view.setUint32(position, record.length, true);
    bytes.set(record, position + 4);
    position += 4 + record.length;
  }
  return bytes;
}

function encodeBase64(bytes: Uint8Array) {
  const segments: string[] = [];
  // Each non-final chunk uses a multiple of three bytes to avoid intermediate padding.
  for (let offset = 0; offset < bytes.length; offset += 24_576) {
    segments.push(btoa(String.fromCharCode(...bytes.subarray(offset, offset + 24_576))));
  }
  return segments.join('');
}

function formulaMetadata(members: ExportedQuery[]) {
  const annotations = members.map(member => {
    const path = xmlText('Section1/' + encodeURIComponent(member.name));
    const table = member.table;
    const destination = table ? `<Entry Type="FillTarget" Value="s${xmlText(table.name)}"/>`
      + `<Entry Type="FillColumnNames" Value="s${xmlText(JSON.stringify(table.columns.map(column => column.name)))}"/>`
      + '<Entry Type="FillStatus" Value="sComplete"/><Entry Type="FilledCompleteResultToWorksheet" Value="l1"/>' : '';
    return `<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>${path}</ItemPath></ItemLocation><StableEntries>`
      + `<Entry Type="IsPrivate" Value="l${Number(!member.shared)}"/><Entry Type="QueryID" Value="s${crypto.randomUUID()}"/>`
      + `<Entry Type="FillEnabled" Value="l${Number(Boolean(table))}"/><Entry Type="FillToDataModelEnabled" Value="l0"/>`
      + `<Entry Type="FillObjectType" Value="s${table ? 'Table' : 'ConnectionOnly'}"/>${destination}</StableEntries></Item>`;
  }).join('');
  return xmlDeclaration + '<LocalPackageMetadataFile><Items><Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath/></ItemLocation>'
    + '<StableEntries><Entry Type="Relationships" Value="sAAAAAA=="/></StableEntries></Item>' + annotations + '</Items></LocalPackageMetadataFile>';
}

async function queryMashup(plan: QueryExport) {
  const archive = new JSZip();
  archive.file(contentTypesPart, xmlDeclaration + `<Types xmlns="${contentTypeNamespace}">`
    + '<Default Extension="xml" ContentType="text/xml"/><Default Extension="m" ContentType="text/plain"/></Types>');
  archive.file('Config/Package.xml', xmlDeclaration + '<Package><Version>2.21.0.0</Version><MinVersion>2.21.0.0</MinVersion><Culture>en-US</Culture></Package>');
  archive.file('Formulas/Section1.m', plan.section);
  const packageParts = await archive.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  const encode = new TextEncoder();
  const permissions = encode.encode(xmlDeclaration
    + '<PermissionList xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    + '<CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>true</FirewallEnabled>'
    + '<WorkbookGroupType xsi:nil="true"/></PermissionList>');
  const metadata = versionedRecords([encode.encode(formulaMetadata(plan.members)), new Uint8Array()]);
  // MS-QDEFF permits a single zero byte when the workbook has no user-bound permissions checksum.
  const stream = versionedRecords([packageParts, permissions, metadata, Uint8Array.of(0)]);
  return xmlDeclaration + `<DataMashup xmlns="${mashupNamespace}">${encodeBase64(stream)}</DataMashup>`;
}

export async function writeExcelQueries(bytes: ArrayBuffer, plan: QueryExport) {
  const zip = await JSZip.loadAsync(bytes);
  let index = 1;
  while (zip.file(`customXml/item${index}.xml`) || zip.file(`customXml/itemProps${index}.xml`)) index++;
  const queryPath = `customXml/item${index}.xml`;
  const props = `itemProps${index}.xml`;
  zip.file(queryPath, await queryMashup(plan));
  zip.file(`customXml/${props}`, xmlDeclaration
    + `<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{${crypto.randomUUID()}}">`
    + `<ds:schemaRefs><ds:schemaRef ds:uri="${mashupNamespace}"/></ds:schemaRefs></ds:datastoreItem>`);
  await addRelationship(zip, workbookPart, 'customXml', `../${queryPath}`);
  await addRelationship(zip, queryPath, 'customXmlProps', props);
  const types = [`<Override PartName="/customXml/${props}" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>`];
  const exposed = plan.members.filter(member => member.shared);
  if (exposed.length) {
    if (zip.file('xl/connections.xml')) throw new Error('The workbook already has an Excel connections part.');
    const connections = exposed.map(({ name, table }, index) => {
      const connection = `Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location="${name.replaceAll('"', '""')}";Extended Properties=""`;
      const command = `SELECT * FROM [${name.replaceAll(']', ']]')}]`;
      return `<connection id="${index + 1}" name="${xmlText(`Query - ${name}`)}" type="5" refreshedVersion="6" background="1" keepAlive="1"${table ? ' saveData="1"' : ''}>`
        + `<dbPr connection="${xmlText(connection)}" command="${xmlText(command)}"/></connection>`;
    }).join('');
    zip.file('xl/connections.xml', xmlDeclaration + `<connections xmlns="${spreadsheetNamespace}">${connections}</connections>`);
    await addRelationship(zip, workbookPart, 'connections', 'connections.xml');
    types.push('<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/>');
  }
  zip.file(contentTypesPart, addRootChildren(await readPart(zip, contentTypesPart), 'Types', types.join('')));
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
