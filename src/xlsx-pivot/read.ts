import { DateSystem, type IRange, type IWorkbookData } from '@univerjs/core';
import type JSZip from 'jszip';
import type { Scalar } from '../analytics';
import { uid } from '../model';
import { isPivotLayout, pivotCategory, type Aggregate, type PivotSpec } from '../pivot';
import { readPart, scanXml, workbookPart, type XmlTag } from '../xlsx-package';
import { cellCount, isPartTag, maxPivotCells, parseRange, relationshipId, relationships, relationType, target, workbookStructure } from './package';

type Source = { sheetId: string; range: IRange; fields: Scalar[][] };
type LayoutPart = {
  name: string; cacheId: string; ref?: string; rowTotals: boolean; columnTotals: boolean;
  rows: number[]; columns: number[]; data: { index: number; aggregate: Aggregate }[]; items: number[][]; supported: boolean;
};
const enabled = (value: string | undefined) => value === '1' || value === 'true';
const disabled = (value: string | undefined) => value === '0' || value === 'false';
function supported(expression: unknown): asserts expression {
  if (!expression) throw new Error('Unsupported Excel PivotTable layout or source.');
}

function pivotLayout(xml: string): LayoutPart {
  const result: LayoutPart = { name: '', cacheId: '', rowTotals: true, columnTotals: true, rows: [], columns: [], data: [], items: [], supported: true };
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
      if (enabled(attr('dataOnRows'))) result.supported = false;
    }
    if (depth === 1) {
      lastSection = tag.local;
      if (tag.local === 'location') result.ref = attr('ref');
    }
    if (depth === 2 && tag.local === 'field') {
      if (lastSection === 'rowFields') result.rows.push(index('x'));
      if (lastSection === 'colFields') result.columns.push(index('x'));
    }
    if (depth === 2 && lastSection === 'pivotFields' && tag.local === 'pivotField') result.items.push([]);
    if (depth === 4 && lastSection === 'pivotFields' && tag.local === 'item' && enabled(attr('h'))) result.items.at(-1)?.push(index('x'));
    if (depth === 2 && ['pageFields', 'filters', 'calculatedItems'].includes(lastSection)) result.supported = false;
    if (depth === 2 && lastSection === 'dataFields' && tag.local === 'dataField') {
      const aggregate = attr('subtotal') ?? 'sum';
      if (!['sum', 'count', 'average', 'min', 'max'].includes(aggregate) || (attr('showDataAs') && attr('showDataAs') !== 'normal')) {
        result.supported = false;
      }
      result.data.push({ index: index('fld'), aggregate: aggregate as Aggregate });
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

function hiddenValues(layout: LayoutPart, source: Source, field: number) {
  const hidden = layout.items[field] ?? [];
  const items = source.fields[field];
  supported(hidden.every(index => Number.isSafeInteger(index) && index >= 0 && index < items.length));
  return hidden.length ? hidden.map(index => items[index]) : undefined;
}

export async function readExcelPivots(zip: JSZip, book: IWorkbookData): Promise<{ pivots: PivotSpec[]; omitted: number }> {
  const parts = await workbookStructure(zip);
  if (!parts.caches.size) return { pivots: [], omitted: 0 };
  const sheetIds = new Map(book.sheetOrder.map(id => [book.sheets[id].name ?? '', id]));
  const sources = new Map<string, Promise<Source>>();
  const lookups = [...parts.sheets].flatMap(([name, id]) => {
    const relation = parts.relations.find(item => item.id === id && relationType(item, 'worksheet'));
    const sheetId = sheetIds.get(name);
    return relation && sheetId ? [{ sheetId, path: target(workbookPart, relation) }] : [];
  });
  let namedTables: Promise<Map<string, { sheetId: string; range: IRange }>> | undefined;
  const tableSource = async (name: string) => {
    namedTables ??= (async () => {
      const tables = new Map<string, { sheetId: string; range: IRange }>();
      for (const sheet of lookups) for (const relation of await relationships(zip, sheet.path)) {
        if (!relationType(relation, 'table')) continue;
        scanXml(await readPart(zip, target(sheet.path, relation)), entry => {
          if (!isPartTag(entry) || entry.depth || entry.tag.local !== 'table') return;
          const range = parseRange(entry.tag.attributes.ref?.value);
          if (!range || enabled(entry.tag.attributes.totalsRowShown?.value) || Number(entry.tag.attributes.totalsRowCount?.value ?? 0) > 0) return;
          for (const name of [entry.tag.attributes.name?.value, entry.tag.attributes.displayName?.value]) {
            if (name) tables.set(name.toLowerCase(), { sheetId: sheet.sheetId, range });
          }
        });
      }
      return tables;
    })();
    return (await namedTables).get(name.toLowerCase());
  };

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
      supported(layout.supported && layout.name && cacheLink && outputRange
        && layout.rows.length === 1 && layout.columns.length <= 1 && layout.data.length === 1
        && layout.rows[0] !== layout.columns[0]);
      const cachePath = target(workbookPart, cacheLink);
      const linkedCache = (await relationships(zip, path)).find(item => relationType(item, 'pivotCacheDefinition'));
      supported(!linkedCache || target(path, linkedCache) === cachePath);
      if (!sources.has(cachePath)) sources.set(cachePath, cacheSource(zip, cachePath, sheetIds, tableSource, epoch));
      const source = await sources.get(cachePath)!;
      const pivot: PivotSpec = {
        id: uid(), title: layout.name, sheetId: source.sheetId, range: source.range,
        destination: { sheetId: sheet.sheetId, range: outputRange },
        rowField: layout.rows[0], columnField: layout.columns[0] ?? null, valueField: layout.data[0].index,
        aggregate: layout.data[0].aggregate, totals: layout.columnTotals && layout.rowTotals,
        rowTotals: layout.rowTotals, columnTotals: layout.columnTotals,
      };
      supported(isPivotLayout(pivot, source.fields.length));
      pivot.hiddenRows = hiddenValues(layout, source, pivot.rowField);
      if (pivot.columnField !== null) pivot.hiddenColumns = hiddenValues(layout, source, pivot.columnField);
      pivots.push(pivot);
    } catch {
      omitted++;
    }
  }
  return { pivots, omitted };
}
