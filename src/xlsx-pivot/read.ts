import type { WorkbookTable } from '../workbook-tables';
import { DateSystem, type IRange, type IWorkbookData } from '@univerjs/core';
import type JSZip from 'jszip';
import type { Scalar } from '../analytics';
import { uid } from '../model';
import { aggregates, isPivotLayout, maxPivotMeasures, pivotCategory, type Aggregate, type PivotMeasure, type PivotReportFilter, type PivotSpec } from '../pivot';
import { readPart, scanXml, workbookPart, type XmlTag } from '../xlsx-package';
import { cellCount, isPartTag, parseRange, relationshipId, relationships, relationType, target, workbookStructure } from '../xlsx-package';
import { maxPivotCells } from './package';

type Source = { sheetId: string; range: IRange; fields: Scalar[][] };
type PivotItem = { cacheIndex: number; hidden: boolean };
type PivotField = { items: PivotItem[]; multiple: boolean };
type PageField = { field: number; selected?: number };
type LayoutPart = {
  name: string; cacheId: string; ref?: string; rowTotals: boolean; columnTotals: boolean;
  dataOnRows?: boolean; dataPosition?: number;
  rows: number[]; columns: number[]; data: PivotMeasure[];
  fields: PivotField[]; pages: PageField[]; pageRows: number; pageColumns: number; supported: boolean;
};
const enabled = (value: string | undefined) => value === '1' || value === 'true';
const disabled = (value: string | undefined) => value === '0' || value === 'false';
function supported(expression: unknown): asserts expression {
  if (!expression) throw new Error('Unsupported Excel PivotTable layout or source.');
}

function pivotLayout(xml: string): LayoutPart {
  const result: LayoutPart = { name: '', cacheId: '', rowTotals: true, columnTotals: true, rows: [], columns: [], data: [], fields: [], pages: [], pageRows: 0, pageColumns: 1, supported: true };
  let lastSection = '';
  scanXml(xml, entry => {
    if (!isPartTag(entry)) return;
    const { tag, depth } = entry;
    const attr = (name: string) => tag.attributes[name]?.value;
    const index = (name: string) => Number(attr(name) ?? NaN);
    if (depth === 0 && tag.local === 'pivotTableDefinition') {
      result.name = attr('name') ?? '';
      result.cacheId = attr('cacheId') ?? '';
      result.rowTotals = !disabled(attr('rowGrandTotals'));
      result.columnTotals = !disabled(attr('colGrandTotals'));
      if (attr('dataOnRows') !== undefined) result.dataOnRows = enabled(attr('dataOnRows'));
      if (attr('dataPosition') !== undefined) result.dataPosition = index('dataPosition');
    }
    if (depth === 1) {
      lastSection = tag.local;
      if (tag.local === 'location') {
        result.ref = attr('ref');
        result.pageRows = Number(attr('rowPageCount') ?? 0);
        result.pageColumns = Number(attr('colPageCount') ?? 1);
      }
    }
    if (depth === 2 && tag.local === 'field') {
      if (lastSection === 'rowFields') result.rows.push(index('x'));
      if (lastSection === 'colFields') result.columns.push(index('x'));
    }
    if (depth === 2 && lastSection === 'pivotFields' && tag.local === 'pivotField') {
      result.fields.push({ items: [], multiple: enabled(attr('multipleItemSelectionAllowed')) });
    }
    if (depth === 4 && lastSection === 'pivotFields' && tag.local === 'item') {
      result.fields.at(-1)?.items.push({ cacheIndex: index('x'), hidden: enabled(attr('h')) });
    }
    if (depth === 2 && lastSection === 'pageFields' && tag.local === 'pageField') {
      result.pages.push({ field: index('fld'), ...(attr('item') !== undefined ? { selected: index('item') } : {}) });
    }
    if (depth === 2 && ['filters', 'calculatedItems'].includes(lastSection)) result.supported = false;
    if (depth === 2 && lastSection === 'dataFields' && tag.local === 'dataField') {
      const aggregate = attr('subtotal') ?? 'sum';
      if (!Object.hasOwn(aggregates, aggregate) || attr('showDataAs') && attr('showDataAs') !== 'normal') {
        result.supported = false;
      }
      result.data.push({ field: index('fld'), aggregate: aggregate as Aggregate, name: attr('name') });
    }
  });
  return result;
}

function sharedValue(entry: XmlTag, epoch: number): Scalar {
  const { tag } = entry;
  const value = tag.attributes.v?.value;
  if (tag.local === 'm') return null;
  if (value === undefined) throw new Error('An Excel pivot cache item is missing its value.');
  switch (tag.local) {
    case 's': case 'e': return pivotCategory(value);
    case 'b': return enabled(value);
    case 'n': {
      const number = Number(value);
      if (Number.isFinite(number)) return number;
      break;
    }
    case 'd': {
      const serial = Date.parse(/(?:Z|[+-]\d\d:\d\d)$/i.test(value) ? value : value + 'Z') / 86_400_000 + epoch;
      if (Number.isFinite(serial)) return serial;
      break;
    }
  }
  throw new Error('An Excel pivot cache item has an unsupported value.');
}

async function cacheSource(
  zip: JSZip, path: string, sheetIds: Map<string, string>, tableSource: (name: string) => Promise<{ sheetId: string; range: IRange } | undefined>, epoch: number,
): Promise<Source> {
  let worksheet: { name?: string; ref?: string; sheet?: string } | undefined;
  let type: string | undefined;
  let section = '';
  let fieldSection = '';
  let unsupported = false;
  const fields: Scalar[][] = [];
  scanXml(await readPart(zip, path), entry => {
    if (!isPartTag(entry)) return;
    const { tag, depth } = entry;
    const attr = (name: string) => tag.attributes[name]?.value;
    if (depth === 1) {
      section = tag.local;
      if (tag.local === 'cacheSource') type = attr('type');
    }
    if (depth === 2 && section === 'cacheSource' && tag.local === 'worksheetSource') {
      if (relationshipId(entry)) unsupported = true;
      worksheet = { name: attr('name'), ref: attr('ref'), sheet: attr('sheet') };
    }
    if (depth === 2 && section === 'cacheFields' && tag.local === 'cacheField') {
      if (attr('formula') || disabled(attr('databaseField'))) unsupported = true;
      fields.push([]);
    }
    if (depth === 3 && section === 'cacheFields') {
      fieldSection = tag.local;
      if (tag.local === 'fieldGroup') unsupported = true;
    }
    if (depth === 4 && section === 'cacheFields' && fieldSection === 'sharedItems') fields.at(-1)?.push(sharedValue(entry, epoch));
  });
  supported(type === 'worksheet' && worksheet && !unsupported);
  const directSheet = worksheet.sheet ? sheetIds.get(worksheet.sheet) : undefined;
  const directRange = parseRange(worksheet.ref);
  const source = directSheet && directRange ? { sheetId: directSheet, range: directRange }
    : worksheet.name ? await tableSource(worksheet.name) : undefined;
  supported(source && source.range.endColumn - source.range.startColumn + 1 === fields.length && cellCount(source.range) <= maxPivotCells);
  return { ...source, fields };
}

function cacheValue(source: Source, field: number, index: number): Scalar {
  const items = source.fields[field];
  supported(items && Number.isSafeInteger(index) && index >= 0 && index < items.length);
  return items[index];
}

function hiddenValues(layout: LayoutPart, source: Source, field: number) {
  const hidden = layout.fields[field]?.items.filter(item => item.hidden).map(item => cacheValue(source, field, item.cacheIndex));
  return hidden?.length ? hidden : undefined;
}

function reportFilters(layout: LayoutPart, source: Source): PivotReportFilter[] | undefined {
  if (!layout.pages.length) return undefined;
  return layout.pages.map(({ field, selected }) => {
    const definition = layout.fields[field];
    supported(definition && source.fields[field]);
    const hidden = hiddenValues(layout, source, field);
    if (definition.multiple && hidden) return { field, selection: { mode: 'many', hidden } };
    if (selected !== undefined) {
      // Excel indexes the pivotField's items here, which in turn index the cache's shared items.
      const item = definition.items[selected];
      supported(item);
      return { field, selection: { mode: 'one', value: cacheValue(source, field, item.cacheIndex) } };
    }
    return hidden ? { field, selection: { mode: 'many', hidden } } : { field };
  });
}

function filterRange(layout: LayoutPart, range: IRange) {
  if (!layout.pages.length || layout.pageColumns > 1) return undefined;
  const startRow = range.startRow - (layout.pageRows || layout.pages.length) - 1;
  if (startRow < 0) return undefined;
  return { startRow, endRow: range.startRow - 2, startColumn: range.startColumn, endColumn: range.startColumn + 1 };
}

export async function readExcelPivots(zip: JSZip, book: IWorkbookData, tables: WorkbookTable[]): Promise<{ pivots: PivotSpec[]; omitted: number }> {
  const parts = await workbookStructure(zip);
  if (!parts.caches.size) return { pivots: [], omitted: 0 };
  const sheetIds = new Map(book.sheetOrder.map(id => [book.sheets[id].name ?? '', id]));
  const sources = new Map<string, Promise<Source>>();
  const lookups = [...parts.sheets].flatMap(([name, id]) => {
    const relation = parts.relations.find(item => item.id === id && relationType(item, 'worksheet'));
    const sheetId = sheetIds.get(name);
    return relation && sheetId ? [{ sheetId, path: target(workbookPart, relation) }] : [];
  });
  const namedTables = new Map<string, { sheetId: string; range: IRange }>();
  for (const table of tables) {
    if (!table.showHeader || table.showTotals) continue;
    const location = { sheetId: table.sheetId, range: table.range };
    namedTables.set(table.name.toLowerCase(), location);
    if (table.matchName) namedTables.set(table.matchName.toLowerCase(), location);
  }
  const tableSource = async (name: string) => namedTables.get(name.toLowerCase());

  const epoch = book.dateSystem === DateSystem.Date1904 ? 24107 : 25569;
  const pivots: PivotSpec[] = [];
  let omitted = 0;
  for (const sheet of lookups) for (const relation of await relationships(zip, sheet.path)) {
    if (!relationType(relation, 'pivotTable')) continue;
    try {
      const path = target(sheet.path, relation);
      const layout = pivotLayout(await readPart(zip, path));
      const outputRange = parseRange(layout.ref);
      const cacheLink = parts.relations.find(item => item.id === parts.caches.get(layout.cacheId) && relationType(item, 'pivotCacheDefinition'));
      const valuesOnColumns = layout.columns.at(-1) === -2;
      const columns = valuesOnColumns ? layout.columns.slice(0, -1) : layout.columns;
      const rowMarker = layout.rows.indexOf(-2);
      const rows = layout.rows.filter(field => field !== -2);
      const valuesOnRows = rowMarker !== -1 || layout.dataOnRows && layout.data.length > 1;
      const rowMeasurePosition = valuesOnRows ? rowMarker === -1 ? layout.dataPosition ?? rows.length : rowMarker : undefined;
      supported(layout.supported && layout.name && cacheLink && outputRange
        && layout.rows.length - rows.length <= 1
        && layout.data.length >= 1 && layout.data.length <= maxPivotMeasures
        && !(valuesOnRows && valuesOnColumns) && (layout.data.length === 1 || valuesOnColumns || valuesOnRows)
        && !columns.some(field => rows.includes(field)));
      const cachePath = target(workbookPart, cacheLink);
      const linkedCache = (await relationships(zip, path)).find(item => relationType(item, 'pivotCacheDefinition'));
      supported(!linkedCache || target(path, linkedCache) === cachePath);
      if (!sources.has(cachePath)) sources.set(cachePath, cacheSource(zip, cachePath, sheetIds, tableSource, epoch));
      const source = await sources.get(cachePath)!;
      const pivot: PivotSpec = {
        id: uid(), title: layout.name, sheetId: source.sheetId, range: source.range,
        destination: layout.pages.length && !filterRange(layout, outputRange) ? undefined
          : { sheetId: sheet.sheetId, range: outputRange, filterRange: filterRange(layout, outputRange) },
        rowField: rows[0] ?? null, additionalRowFields: rows.length > 1 ? rows.slice(1) : undefined,
        columnField: columns[0] ?? null, additionalColumnFields: columns.length > 1 ? columns.slice(1) : undefined,
        valueField: layout.data[0].field, aggregate: layout.data[0].aggregate, valueName: layout.data[0].name,
        additionalMeasures: layout.data.length > 1 ? layout.data.slice(1) : undefined,
        rowMeasurePosition,
        totals: layout.columnTotals && layout.rowTotals,
        rowTotals: layout.rowTotals, columnTotals: layout.columnTotals,
      };
      pivot.reportFilters = reportFilters(layout, source);
      supported(isPivotLayout(pivot, source.fields.length));
      if (pivot.rowField !== null) pivot.hiddenRows = hiddenValues(layout, source, pivot.rowField);
      pivot.hiddenRowItems = pivot.additionalRowFields?.flatMap(field => {
        const items = hiddenValues(layout, source, field);
        return items?.length ? [{ field, items }] : [];
      });
      if (pivot.columnField !== null) pivot.hiddenColumns = hiddenValues(layout, source, pivot.columnField);
      pivot.hiddenColumnItems = pivot.additionalColumnFields?.flatMap(field => {
        const items = hiddenValues(layout, source, field);
        return items?.length ? [{ field, items }] : [];
      });
      pivots.push(pivot);
    } catch {
      omitted++;
    }
  }
  return { pivots, omitted };
}
