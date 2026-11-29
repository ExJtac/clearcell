import type { IWorkbookData } from '@univerjs/core';
import type JSZip from 'jszip';
import type { PowerQuery } from './analytics';
import { importedQueryOutputMetadata } from './queries/load';
import { children, elements, sub } from './xlsx-elements';
import { readPart, relationships, relationType, spreadsheetNamespaces, target, workbookPart } from './xlsx-package';
import type { ExcelQueryTableSource } from './xlsx-tables';

function queryLocation(connection: string | undefined) {
  const properties = new Map<string, string>();
  for (const [, name, quoted, unquoted] of (connection ?? '').matchAll(/(?:^|;)\s*([^;=]+?)\s*=\s*(?:"((?:""|[^"])*)"|([^;]*))(?=;|$)/g)) {
    properties.set(name.toLowerCase(), quoted !== undefined ? quoted.replaceAll('""', '"') : unquoted.trim());
  }
  if (properties.get('provider')?.toLowerCase() !== 'microsoft.mashup.oledb.1'
    || properties.get('data source')?.toLowerCase() !== '$workbook$') return undefined;
  return properties.get('location');
}

async function queryConnections(zip: JSZip) {
  const paths = (await relationships(zip, workbookPart)).filter(relation => relationType(relation, 'connections'));
  const result = new Map<string, string>();
  if (paths.length !== 1) return result;
  const connections = elements(await readPart(zip, target(workbookPart, paths[0])));
  if (connections?.name !== 'connections' || !spreadsheetNamespaces.has(connections.namespace)) return result;
  const seen = new Set<string>();
  for (const connection of children(connections, 'connection')) {
    const id = connection.attributes.id;
    if (!/^\d+$/.test(id ?? '')) continue;
    if (seen.has(id)) {
      result.delete(id);
      continue;
    }
    seen.add(id);
    const location = queryLocation(sub(connection, 'dbPr')?.attributes.connection);
    if (location) result.set(id, location);
  }
  return result;
}

export async function loadExcelQueryOutputs(zip: JSZip, book: IWorkbookData, queries: PowerQuery[], sources: ExcelQueryTableSource[]) {
  if (!queries.length || !sources.length) return 0;
  let connections: Map<string, string>;
  try {
    connections = await queryConnections(zip);
  } catch {
    return sources.length;
  }
  const destinations = new Map<PowerQuery, ExcelQueryTableSource[]>();
  const byName = new Map<string, PowerQuery[]>();
  for (const query of queries) {
    const member = query.excelMember;
    if (!member || member.shared === false) continue;
    const members = byName.get(member.name) ?? [];
    members.push(query);
    byName.set(member.name, members);
  }
  let omitted = 0;
  for (const source of sources) {
    try {
      const relations = (await relationships(zip, source.path)).filter(relation => relationType(relation, 'queryTable'));
      if (relations.length !== 1) { omitted++; continue; }
      const definition = elements(await readPart(zip, target(source.path, relations[0])));
      if (definition?.name !== 'queryTable' || !spreadsheetNamespaces.has(definition.namespace)) { omitted++; continue; }
      const name = connections.get(definition.attributes.connectionId);
      if (!name) continue;
      const candidates = byName.get(name);
      if (candidates?.length !== 1 || !source.table.showHeader || source.table.showTotals
        || source.table.columns.some(column => column.calculatedFormula)) { omitted++; continue; }
      const [query] = candidates;
      const attached = destinations.get(query) ?? [];
      attached.push(source);
      destinations.set(query, attached);
    } catch {
      omitted++;
    }
  }
  for (const [query, sources] of destinations) {
    if (sources.length !== 1) { omitted += sources.length; continue; }
    const { table } = sources[0];
    const metadata = importedQueryOutputMetadata(query.id, table.range);
    const sheet = book.sheets[table.sheetId];
    if (!metadata || !sheet) { omitted++; continue; }
    const { startRow: row, startColumn: column } = table.range;
    const rowData = ((sheet.cellData ??= {})[row] ??= {});
    const anchor = rowData[column];
    if (anchor?.custom?.clearcellQueryOutput) { omitted++; continue; }
    rowData[column] = { ...anchor, custom: { ...anchor?.custom, ...metadata } };
    query.load = { sheetId: table.sheetId, row, column, tableId: table.id };
  }
  return omitted;
}
