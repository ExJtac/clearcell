import type { WorkbookTable } from '../workbook-tables';
import { DateSystem, type IRange, type IWorkbookData } from '@univerjs/core';
import { compilePivotCalculations, type PivotCalculatedField } from '../pivot-calculations';
import type { PivotDateFilter } from '../pivot-dates';
import type JSZip from 'jszip';
import type { Scalar } from '../analytics';
import type { PivotLabelFilter } from '../pivot-labels';
import { hasPivotDisplayBaseField, isExtendedPivotValueDisplay, isPivotComparisonDisplay, isPivotValueDisplay, pivotDisplayNumberFormat, pivotPercentFormat, type PivotMeasureSort, type PivotValueFilter } from '../pivot-values';
import { uid } from '../model';
import { aggregates, isPivotLayout, maxPivotMeasures, pivotCategory, pivotSubtotalFunctions, type Aggregate, type PivotMeasure, type PivotReportFilter, type PivotSpec, type PivotSubtotal } from '../pivot';
import { decodeXstring, readPart, scanXml, workbookPart, type XmlTag } from '../xlsx-package';
import { cellCount, isPartTag, parseRange, relationshipId, relationships, relationType, target, workbookStructure } from '../xlsx-package';
import { maxPivotCells, pivotDataFieldExtension, pivotRelativeBaseItems } from './package';
import { readPivotFilters } from './advanced-filters';
import { excelPivotSubtotals } from './subtotals';

type Source = { sheetId: string; range: IRange; fields: Scalar[][]; calculatedFields?: PivotCalculatedField[] };
type PivotItem = { cacheIndex: number; hidden: boolean; customCaption: boolean };
type PivotField = { items: PivotItem[]; multiple: boolean; outline?: boolean; subtotalTop: boolean; defaultSubtotal?: boolean; subtotals: Aggregate[] };
type PageField = { field: number; selected?: number };
type DataField = { field: number; name?: string; aggregate: string; baseField: number; baseItemIndex: number; numFmtId: number;
  calculation?: string; extendedCalculation?: string };
type AxisItems = { count: number; grand: boolean; subtotalDepths: Set<number>; outlineDepths: Set<number> };
type LayoutPart = {
  name: string; cacheId: string; ref?: string; rowTotals: boolean; columnTotals: boolean; outline: boolean;
  dataOnRows?: boolean; dataPosition?: number; errorCaption?: string;
  rows: number[]; columns: number[]; data: (PivotMeasure & { baseItemIndex?: number })[];
  rowItems: AxisItems; colItems: AxisItems;
  fields: PivotField[]; pages: PageField[]; pageRows: number; pageColumns: number; supported: boolean;
  labelFilters?: PivotLabelFilter[];
  dateFilters?: PivotDateFilter[];
  valueFilters?: PivotValueFilter[];
  measureSorts: PivotMeasureSort[];
};
const enabled = (value: string | undefined) => value === '1' || value === 'true';
const disabled = (value: string | undefined) => value === '0' || value === 'false';
const axisItems = (): AxisItems => ({ count: 0, grand: false, subtotalDepths: new Set(), outlineDepths: new Set() });
function supported(expression: unknown): asserts expression {
  if (!expression) throw new Error('Unsupported Excel PivotTable layout or source.');
}

function pivotLayout(xml: string): LayoutPart {
  const result: LayoutPart = {
    name: '', cacheId: '', rowTotals: true, columnTotals: true, outline: false, rows: [], columns: [], data: [],
    rowItems: axisItems(), colItems: axisItems(), fields: [], pages: [], pageRows: 0, pageColumns: 1, supported: true, measureSorts: [],
  };
  let lastSection = '';
  let axisItem: { depth: number; subtotal: boolean } | undefined;
  let hasFilters = false;
  let sortDirection: PivotMeasureSort['direction'] | undefined;
  let sortScope: { refs: number; measures: number[]; supported: boolean } | undefined;
  let dataField: DataField | undefined;
  let dataFieldExtension = false;
  scanXml(xml, entry => {
    const { tag, depth } = entry;
    const attr = (name: string) => tag.attributes[name]?.value;
    if (dataField && dataFieldExtension && depth === 5 && tag.uri === pivotDataFieldExtension.namespace && tag.local === 'dataField') {
      dataField.extendedCalculation = attr('pivotShowAs');
    }
    if (!isPartTag(entry)) return;
    const index = (name: string) => Number(attr(name) ?? NaN);
    if (depth === 0 && tag.local === 'pivotTableDefinition') {
      result.name = attr('name') ?? '';
      result.cacheId = attr('cacheId') ?? '';
      result.rowTotals = !disabled(attr('colGrandTotals'));
      result.columnTotals = !disabled(attr('rowGrandTotals'));
      result.outline = enabled(attr('outline'));
      if (enabled(attr('showError'))) result.errorCaption = attr('errorCaption') ?? '';
      if (attr('dataOnRows') !== undefined) result.dataOnRows = enabled(attr('dataOnRows'));
      if (attr('dataPosition') !== undefined) result.dataPosition = index('dataPosition');
    }
    if (depth === 1) {
      lastSection = tag.local;
      if (tag.local === 'filters') hasFilters = true;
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
      const outline = attr('outline');
      const defaultSubtotal = attr('defaultSubtotal');
      const sort = attr('sortType');
      sortDirection = sort === 'ascending' || sort === 'descending' ? sort : undefined;
      result.fields.push({
        items: [], multiple: enabled(attr('multipleItemSelectionAllowed')),
        outline: outline === undefined ? undefined : enabled(outline),
        subtotalTop: !disabled(attr('subtotalTop')),
        defaultSubtotal: defaultSubtotal === undefined ? undefined : enabled(defaultSubtotal),
        subtotals: pivotSubtotalFunctions.filter(aggregate => enabled(attr(excelPivotSubtotals[aggregate].flag))),
      });
    }
    if (lastSection === 'pivotFields' && sortDirection) {
      if (depth === 3 && tag.local === 'autoSortScope') sortScope = { refs: 0, measures: [], supported: true };
      if (sortScope && depth === 4 && tag.local === 'pivotArea' && attr('offset') !== undefined) sortScope.supported = false;
      if (sortScope && depth === 6 && tag.local === 'reference') {
        sortScope.refs++;
        if (!['4294967294', '-2'].includes(attr('field') ?? '') || ![undefined, '1'].includes(attr('count'))) sortScope.supported = false;
      }
      if (sortScope && depth === 7 && tag.local === 'x') sortScope.measures.push(Number(attr('v') ?? 0));
    }
    if (lastSection === 'rowItems' || lastSection === 'colItems') {
      const axis = result[lastSection];
      if (depth === 2 && tag.local === 'i') {
        axis.count++;
        const kind = attr('t') ?? 'data';
        if (kind === 'grand') axis.grand = true;
        if (kind === 'default' || kind === 'data') axisItem = { depth: Number(attr('r') ?? 0), subtotal: kind === 'default' };
      }
      if (depth === 3 && tag.local === 'x' && axisItem) axisItem.depth++;
    }
    if (depth === 4 && lastSection === 'pivotFields' && tag.local === 'item') {
      result.fields.at(-1)?.items.push({ cacheIndex: index('x'), hidden: enabled(attr('h')), customCaption: attr('n') !== undefined });
    }
    if (depth === 2 && lastSection === 'pageFields' && tag.local === 'pageField') {
      result.pages.push({ field: index('fld'), ...(attr('item') !== undefined ? { selected: index('item') } : {}) });
    }
    if (depth === 2 && lastSection === 'calculatedItems') result.supported = false;
    if (depth === 2 && lastSection === 'dataFields' && tag.local === 'dataField') {
      dataField = { field: index('fld'), aggregate: attr('subtotal') ?? 'sum', name: attr('name'),
        calculation: attr('showDataAs'), baseField: index('baseField'), baseItemIndex: Number(attr('baseItem') ?? 0),
        numFmtId: index('numFmtId') };
    }
    if (dataField && depth === 4 && tag.local === 'ext') dataFieldExtension = attr('uri')?.toUpperCase() === pivotDataFieldExtension.uri;
  }, entry => {
    if (!isPartTag(entry)) return;
    const { depth, tag } = entry;
    if (dataField && depth === 4 && tag.local === 'ext') dataFieldExtension = false;
    if (dataField && depth === 2 && tag.local === 'dataField') {
      const { field, name, aggregate, calculation, extendedCalculation, baseField, baseItemIndex, numFmtId } = dataField;
      const display = extendedCalculation !== undefined
        ? isExtendedPivotValueDisplay(extendedCalculation) ? extendedCalculation : undefined
        : isPivotValueDisplay(calculation) && !isExtendedPivotValueDisplay(calculation) ? calculation : undefined;
      if (!Object.hasOwn(aggregates, aggregate) || extendedCalculation !== undefined && calculation !== undefined
        || (extendedCalculation ?? calculation ?? 'normal') !== 'normal' && !display) result.supported = false;
      const percentFormat = numFmtId === 9 ? '0%' : numFmtId === 10 && pivotDisplayNumberFormat(display) !== pivotPercentFormat
        ? pivotPercentFormat : undefined;
      result.data.push({ field, aggregate: aggregate as Aggregate, name,
        ...(display ? { display } : {}), ...(hasPivotDisplayBaseField(display) ? { baseField } : {}),
        ...(isPivotComparisonDisplay(display) ? { baseItemIndex } : {}),
        ...(percentFormat ? { percentFormat } : {}) });
      dataField = undefined;
    }
    if (depth === 3 && tag.local === 'autoSortScope' && sortScope && lastSection === 'pivotFields') {
      if (sortDirection && sortScope.supported && sortScope.refs === 1 && sortScope.measures.length === 1) {
        result.measureSorts.push({ field: result.fields.length - 1, measure: sortScope.measures[0], direction: sortDirection });
      }
      sortScope = undefined;
    }
    if (depth === 2 && tag.local === 'i' && axisItem && (lastSection === 'rowItems' || lastSection === 'colItems')) {
      const axis = result[lastSection];
      // Excel can encode a subtotal above its children as a shorter ordinary axis item.
      (axisItem.subtotal ? axis.subtotalDepths : axis.outlineDepths).add(axisItem.depth);
      axisItem = undefined;
    }
  });
  if (hasFilters) {
    const filters = readPivotFilters(xml);
    result.labelFilters = filters?.labelFilters;
    result.dateFilters = filters?.dateFilters;
    result.valueFilters = filters?.valueFilters;
    if (!filters || result.labelFilters?.some(rule => result.fields[rule.field]?.items.some(item => item.customCaption))) {
      result.supported = false;
    }
  }
  return result;
}

function axisSubtotals(layout: LayoutPart, fields: number[], items: AxisItems): PivotSubtotal[] | undefined {
  const categories = fields.filter(field => field !== -2);
  const inner = categories.at(-1);
  const subtotals: PivotSubtotal[] = [];
  fields.forEach((field, depth) => {
    const settings = layout.fields[field];
    if (field === -2 || !settings) return;
    const position = (settings.outline ?? layout.outline) && settings.subtotalTop ? 'before' : 'after';
    if (settings.subtotals.length) {
      subtotals.push({ field, position: 'after', functions: settings.subtotals });
      return;
    }
    if (field === inner || settings.defaultSubtotal === false) return;
    const sibling = fields[depth + 1] === -2;
    const hasDepth = (depths: Set<number>) => depths.has(depth + 1) || sibling && depths.has(depth + 2);
    if (settings.defaultSubtotal === true || !items.count || hasDepth(items.subtotalDepths)
      || position === 'before' && hasDepth(items.outlineDepths)) {
      subtotals.push({ field, position });
    }
  });
  return subtotals.length ? subtotals : undefined;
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
      if (Number.isFinite(serial)) return epoch === 25569 && serial < 61 ? serial - 1 : serial;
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
  const sourceNames: string[] = [];
  const calculatedFields: PivotCalculatedField[] = [];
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
      const name = decodeXstring(attr('name') ?? '');
      const formula = attr('formula');
      if (formula !== undefined && disabled(attr('databaseField'))) calculatedFields.push({ name, formula: decodeXstring(formula) });
      else {
        if (formula !== undefined || disabled(attr('databaseField')) || calculatedFields.length) unsupported = true;
        sourceNames.push(name);
      }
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
  supported(source && source.range.endColumn - source.range.startColumn + 1 === sourceNames.length
    && calculatedFields.length <= maxPivotMeasures && cellCount(source.range) <= maxPivotCells);
  compilePivotCalculations(calculatedFields, sourceNames);
  return { ...source, fields, calculatedFields: calculatedFields.length ? calculatedFields : undefined };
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
      const columnMarker = layout.columns.indexOf(-2);
      const valuesOnColumns = columnMarker !== -1;
      const columns = layout.columns.filter(field => field !== -2);
      const columnMeasurePosition = layout.data.length > 1 && valuesOnColumns && columnMarker !== columns.length ? columnMarker : undefined;
      const rowMarker = layout.rows.indexOf(-2);
      const rows = layout.rows.filter(field => field !== -2);
      const valuesOnRows = rowMarker !== -1 || layout.dataOnRows && layout.data.length > 1;
      const rowMeasurePosition = valuesOnRows ? rowMarker === -1 ? layout.dataPosition ?? rows.length : rowMarker : undefined;
      supported(layout.supported && layout.name && cacheLink && outputRange
        && layout.rows.length - rows.length <= 1 && layout.columns.length - columns.length <= 1
        && layout.data.length >= 1 && layout.data.length <= maxPivotMeasures
        && !(valuesOnRows && valuesOnColumns) && (layout.data.length === 1 || valuesOnColumns || valuesOnRows)
        && !columns.some(field => rows.includes(field)));
      const cachePath = target(workbookPart, cacheLink);
      const linkedCache = (await relationships(zip, path)).find(item => relationType(item, 'pivotCacheDefinition'));
      supported(!linkedCache || target(path, linkedCache) === cachePath);
      if (!sources.has(cachePath)) sources.set(cachePath, cacheSource(zip, cachePath, sheetIds, tableSource, epoch));
      const source = await sources.get(cachePath)!;
      const rowTotals = columns.length && layout.colItems.count ? layout.colItems.grand : layout.rowTotals;
      const columnTotals = rows.length && layout.rowItems.count ? layout.rowItems.grand : layout.columnTotals;
      const measureSorts = layout.measureSorts.filter(rule => rule.measure >= 0 && rule.measure < layout.data.length
        && Number.isInteger(rule.measure) && (rows.includes(rule.field) || columns.includes(rule.field)));
      const measures = layout.data.map<PivotMeasure>(({ baseItemIndex, ...measure }) => {
        if (baseItemIndex === undefined) return measure;
        if (baseItemIndex === pivotRelativeBaseItems.previous) return { ...measure, baseItem: 'previous' };
        if (baseItemIndex === pivotRelativeBaseItems.next) return { ...measure, baseItem: 'next' };
        const field = measure.baseField!;
        const item = layout.fields[field]?.items[baseItemIndex];
        const value = item && source.fields[field]?.[item.cacheIndex];
        supported(value !== undefined && !item?.customCaption);
        return { ...measure, baseItem: { value } };
      });
      const pivot: PivotSpec = {
        id: uid(), title: layout.name, sheetId: source.sheetId, range: source.range,
        destination: layout.pages.length && !filterRange(layout, outputRange) ? undefined
          : { sheetId: sheet.sheetId, range: outputRange, filterRange: filterRange(layout, outputRange) },
        rowField: rows[0] ?? null, additionalRowFields: rows.length > 1 ? rows.slice(1) : undefined,
        columnField: columns[0] ?? null, additionalColumnFields: columns.length > 1 ? columns.slice(1) : undefined,
        valueField: measures[0].field, aggregate: measures[0].aggregate, valueName: measures[0].name,
        valueDisplay: measures[0].display,
        valueBaseField: measures[0].baseField,
        valueBaseItem: measures[0].baseItem,
        valuePercentFormat: measures[0].percentFormat,
        additionalMeasures: measures.length > 1 ? measures.slice(1) : undefined,
        calculatedFields: source.calculatedFields,
        errorCaption: layout.errorCaption,
        rowMeasurePosition, columnMeasurePosition,
        rowSubtotals: axisSubtotals(layout, layout.rows, layout.rowItems),
        columnSubtotals: axisSubtotals(layout, layout.columns, layout.colItems),
        labelFilters: layout.labelFilters,
        dateFilters: layout.dateFilters,
        valueFilters: layout.valueFilters,
        measureSorts: measureSorts.length ? measureSorts : undefined,
        totals: columnTotals && rowTotals, rowTotals, columnTotals,
      };
      pivot.reportFilters = reportFilters(layout, source);
      const pageFields = new Set(pivot.reportFilters?.map(page => page.field));
      const axisFields = new Set([...rows, ...columns]);
      const hiddenSourceItems = layout.fields.flatMap((_definition, field) => {
        if (axisFields.has(field) || pageFields.has(field)) return [];
        const items = hiddenValues(layout, source, field);
        return items?.length ? [{ field, items }] : [];
      });
      if (hiddenSourceItems.length) pivot.hiddenSourceItems = hiddenSourceItems;
      const axisItemOrder = [...axisFields].flatMap(field => {
        const items = layout.fields[field]?.items.filter(item => Number.isSafeInteger(item.cacheIndex) && item.cacheIndex >= 0);
        if (!items?.length || !source.fields[field] || items.some(item => item.cacheIndex >= source.fields[field].length)) return [];
        return [{ field, items: [...new Set(items.map(item => cacheValue(source, field, item.cacheIndex)))] }];
      });
      if (axisItemOrder.length) pivot.axisItemOrder = axisItemOrder;
      supported(isPivotLayout(pivot, source.range.endColumn - source.range.startColumn + 1));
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
