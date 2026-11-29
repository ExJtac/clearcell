import type { IWorkbookData } from '@univerjs/core';
import JSZip from 'jszip';
import { tableResource, type TableColumn, type WorkbookTable } from './workbook-tables';
import { children, elements, sub } from './xlsx-elements';
import { filterXml, readAutoFilter } from './xlsx-filters';
import { addRelationship, addRootChildren, contentTypesPart, decodeXstring, isPartTag, officeRelationshipNamespace, parseRange, readPart, relationshipId, relationships, relationType, scanXml, spreadsheetNamespace, spreadsheetNamespaces, sqrefRange, target, worksheetParts, xmlDeclaration, xmlText, xstring } from './xlsx-package';

const on = (value: string | undefined) => value === '1' || value === 'true';
export type ExcelQueryTableSource = { path: string; table: WorkbookTable };

export async function loadExcelTables(zip: JSZip, book: IWorkbookData) {
  const tables: WorkbookTable[] = [];
  const queryTables: ExcelQueryTableSource[] = [];
  let omitted = 0;
  let omittedFilters = 0;
  const sheets = new Map(book.sheetOrder.map(id => [book.sheets[id].name ?? 'Sheet', id]));
  const names = new Set<string>();
  for (const { name, path } of await worksheetParts(zip)) {
    const sheetId = sheets.get(name);
    if (!sheetId) continue;
    const related = (await relationships(zip, path)).filter(relation => relationType(relation, 'table'));
    if (!related.length) continue;
    const attached = new Set<string>();
    scanXml(await readPart(zip, path), entry => {
      if (entry.depth === 2 && entry.tag.local === 'tablePart' && isPartTag(entry)) {
        const id = relationshipId(entry);
        if (id) attached.add(id);
      }
    });
    for (const relation of related.filter(item => attached.has(item.id))) {
      try {
        const tablePath = target(path, relation);
        const table = elements(await readPart(zip, tablePath));
        if (!table || table.name !== 'table' || !spreadsheetNamespaces.has(table.namespace)) { omitted++; continue; }
        const { ref, name, displayName, headerRowCount, totalsRowCount, totalsRowShown } = table.attributes;
        const range = parseRange(ref);
        const source = sub(table, 'tableColumns');
        const tableName = decodeXstring(displayName || name || '');
        const alias = name ? decodeXstring(name) : undefined;
        if (!tableName || names.has(tableName.toUpperCase()) || !range || !source
          || Number(headerRowCount ?? 1) > 1 || Number(totalsRowCount ?? 0) > 1) { omitted++; continue; }
        const columns: TableColumn[] = children(source, 'tableColumn').map(column => {
          const rowFormula = sub(column, 'calculatedColumnFormula')?.text.trim();
          const formula = sub(column, 'totalsRowFormula')?.text.trim();
          return {
            name: decodeXstring(column.attributes.name ?? ''),
            ...(rowFormula ? { calculatedFormula: rowFormula } : {}),
            ...(column.attributes.totalsRowLabel !== undefined ? { totalsLabel: decodeXstring(column.attributes.totalsRowLabel) } : {}),
            ...(column.attributes.totalsRowFunction ? { totalsFunction: column.attributes.totalsRowFunction } : {}),
            ...(formula ? { totalsFormula: formula } : {}),
          };
        });
        if (columns.length !== range.endColumn - range.startColumn + 1 || columns.some(item => !item.name)
          || new Set(columns.map(item => item.name.toUpperCase())).size !== columns.length) { omitted++; continue; }
        const style = sub(table, 'tableStyleInfo')?.attributes;
        const { options: filter, omitted: filters } = readAutoFilter(sub(table, 'autoFilter'));
        omittedFilters += filters;
        const spec: WorkbookTable = {
          id: crypto.randomUUID(), name: tableName, ...(alias && alias !== tableName ? { matchName: alias } : {}),
          sheetId, range, columns, showHeader: headerRowCount !== '0', showTotals: Number(totalsRowCount ?? 0) === 1,
          ...(on(totalsRowShown) ? { totalsRowShown: true } : {}),
          ...(style ? { style: { name: style.name, firstColumn: on(style.showFirstColumn), lastColumn: on(style.showLastColumn),
            rowStripes: on(style.showRowStripes), columnStripes: on(style.showColumnStripes) } } : {}),
          ...(filter ? { filter } : {}),
        };
        tables.push(spec);
        if (table.attributes.tableType === 'queryTable') queryTables.push({ path: tablePath, table: spec });
        names.add(tableName.toUpperCase());
      } catch {
        omitted++;
      }
    }
  }
  if (tables.length) (book.resources ??= []).push({ name: tableResource, data: JSON.stringify(tables) });
  return { tables, queryTables, omitted, omittedFilters };
}

const attr = (name: string, value: string | undefined) => value === undefined ? '' : ` ${name}="${xstring(value)}"`;
const bit = (value: boolean | undefined) => value ? 1 : 0;
const formula = (name: string, source: string | undefined) => source === undefined ? '' : `<${name}>${xmlText(source.replace(/^=/, ''))}</${name}>`;

export type ExcelQueryTableBinding = { connectionId: number; name: string };

function tableXml(table: WorkbookTable, id: number, query?: ExcelQueryTableBinding) {
  const { name, matchName, showHeader, showTotals, style, filter } = table;
  const columns = table.columns.map((column, index) => `<tableColumn id="${index + 1}" name="${xstring(column.name)}"
    ${query ? ` queryTableFieldId="${index + 1}"` : ''}${attr('totalsRowLabel', column.totalsLabel)}${attr('totalsRowFunction', column.totalsFunction)}>${formula('calculatedColumnFormula', column.calculatedFormula)}${formula('totalsRowFormula', column.totalsFormula)}</tableColumn>`).join('');
  const look = style ? `<tableStyleInfo${attr('name', style.name)} showFirstColumn="${bit(style.firstColumn)}" showLastColumn="${bit(style.lastColumn)}"
    showRowStripes="${bit(style.rowStripes)}" showColumnStripes="${bit(style.columnStripes)}"/>` : '';
  return xmlDeclaration + `<table xmlns="${spreadsheetNamespace}" id="${id}" name="${xstring(matchName ?? name)}" displayName="${xstring(name)}"
    ref="${sqrefRange(table.range)}"${query ? ' tableType="queryTable"' : ''} headerRowCount="${bit(showHeader)}" totalsRowCount="${bit(showTotals)}" totalsRowShown="${bit(showTotals || table.totalsRowShown)}">
    ${showHeader && filter ? filterXml(filter, true) : ''}<tableColumns count="${table.columns.length}">${columns}</tableColumns>${look}</table>`;
}

function queryTableXml(table: WorkbookTable, binding: ExcelQueryTableBinding) {
  const fields = table.columns.map((column, index) =>
    `<queryTableField id="${index + 1}" name="${xstring(column.name)}" tableColumnId="${index + 1}"/>`).join('');
  return xmlDeclaration + `<queryTable xmlns="${spreadsheetNamespace}" name="${xstring(binding.name)}" connectionId="${binding.connectionId}" autoFormatId="16">
    <queryTableRefresh nextId="${table.columns.length + 1}"><queryTableFields count="${table.columns.length}">${fields}</queryTableFields></queryTableRefresh></queryTable>`;
}

function attachTables(xml: string, ids: string[]) {
  let block: { start: number; opening: number; close?: number; end?: number } | undefined;
  let extension: number | undefined;
  let existingCount = 0;
  scanXml(xml, entry => {
    if (!isPartTag(entry)) return;
    if (entry.depth === 1 && entry.tag.local === 'tableParts') block = { start: entry.start, opening: entry.end };
    if (entry.depth === 2 && block && entry.tag.local === 'tablePart') existingCount++;
    if (entry.depth === 1 && entry.tag.local === 'extLst') extension = entry.start;
  }, (entry, end) => {
    if (entry.start === block?.start) {
      block.end = end;
      if (!entry.tag.isSelfClosing) block.close = xml.lastIndexOf('</', end - 1);
    }
  });
  const previous = block?.close !== undefined ? xml.slice(block.opening, block.close) : '';
  const parts = previous + ids.map(id => `<tablePart xmlns:r="${officeRelationshipNamespace}" r:id="${id}"/>`).join('');
  const root = `<tableParts count="${ids.length + existingCount}">${parts}</tableParts>`;
  if (block?.end !== undefined) return xml.slice(0, block.start) + root + xml.slice(block.end);
  if (extension !== undefined) return xml.slice(0, extension) + root + xml.slice(extension);
  return addRootChildren(xml, 'worksheet', root);
}

export async function writeExcelTables(bytes: ArrayBuffer, book: IWorkbookData, tables: WorkbookTable[], queries?: ReadonlyMap<string, ExcelQueryTableBinding>) {
  if (!tables.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const bySheet = new Map<string, WorkbookTable[]>();
  for (const table of tables) {
    const name = book.sheets[table.sheetId]?.name;
    if (!name) continue;
    const sheet = bySheet.get(name) ?? [];
    sheet.push(table);
    bySheet.set(name, sheet);
  }
  let id = 0;
  const overrides: string[] = [];
  for (const sheet of await worksheetParts(zip)) {
    const tables = bySheet.get(sheet.name);
    if (!tables?.length) continue;
    const ids: string[] = [];
    for (const table of tables) {
      while (zip.file(`xl/tables/table${++id}.xml`)) { /* Find a free table part. */ }
      const path = `xl/tables/table${id}.xml`;
      const query = queries?.get(table.id);
      zip.file(path, tableXml(table, id, query));
      ids.push(await addRelationship(zip, sheet.path, 'table', `../tables/table${id}.xml`));
      overrides.push(`<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`);
      if (query) {
        const filename = `queryTable${id}.xml`;
        zip.file(`xl/queryTables/${filename}`, queryTableXml(table, query));
        await addRelationship(zip, path, 'queryTable', `../queryTables/${filename}`);
        overrides.push(`<Override PartName="/xl/queryTables/${filename}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/>`);
      }
    }
    zip.file(sheet.path, attachTables(await readPart(zip, sheet.path), ids));
  }
  if (!overrides.length) return bytes;
  zip.file(contentTypesPart, addRootChildren(await readPart(zip, contentTypesPart), 'Types', overrides.join('')));
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
