import type { WorkbookTable } from '../workbook-tables';
import { DateSystem, numfmt, type IRange, type IWorkbookData } from '@univerjs/core';
import { compilePivotCalculations, type PivotCalculatedField } from '../pivot-calculations';
import { decodeExcelFormula } from '../formulas/excel-syntax';
import { isPivotDateGroup, isPivotDateGroupUnit, pivotDateGroupName, pivotDateGroupUnits, type PivotDateGroup } from '../pivot-date-groups';
import type { PivotDateFilter } from '../pivot-dates';
import type JSZip from 'jszip';
import type { Scalar } from '../analytics';
import type { PivotLabelFilter } from '../pivot-labels';
import { isPivotLookup, type PivotLookupAxis, type PivotLookupValue } from '../pivot-lookup';
import { hasPivotDisplayBaseField, isExtendedPivotValueDisplay, isPivotComparisonDisplay, isPivotValueDisplay, pivotDisplayNumberFormat, pivotPercentFormat, type PivotMeasureSort, type PivotValueFilter } from '../pivot-values';
import { uid } from '../model';
import { aggregates, isPivotLayout, maxPivotMeasures, pivotCategory, pivotSubtotalFunctions, type Aggregate, type PivotMeasure, type PivotReportFilter, type PivotSpec, type PivotSubtotal } from '../pivot';
import { decodeXstring, readPart, scanXml, workbookPart, type XmlTag } from '../xlsx-package';
import { cellCount, isPartTag, parseRange, relationshipId, relationships, relationType, target, workbookStructure } from '../xlsx-package';
import { maxPivotCells, pivotDataFieldExtension, pivotRelativeBaseItems } from './package';
import { readPivotFilters } from './advanced-filters';
import { excelPivotSubtotals } from './subtotals';

type Source = { sheetId: string; range: IRange; fields: Scalar[][]; calculatedFields?: PivotCalculatedField[];
  dateGroups?: PivotDateGroup[]; axisFields: Map<number, number>; valueFields: Map<number, number>; names: string[]; dateFields: Set<number> };
type CacheDateGroup = { base: number; parent?: number; unit?: string; interval?: number; start?: string; end?: string;
  fixedStart?: true; fixedEnd?: true; labels: (string | null)[] };
type PivotItem = { cacheIndex: number; hidden: boolean; customCaption: boolean };
type PivotField = { items: PivotItem[]; multiple: boolean; outline?: boolean; subtotalTop: boolean; defaultSubtotal?: boolean; subtotals: Aggregate[] };
type PageField = { field: number; selected?: number };
type DataField = { field: number; name?: string; aggregate: string; baseField: number; baseItemIndex: number; numFmtId: number;
  calculation?: string; extendedCalculation?: string };
type AxisItem = { kind: string; repeat: number; measure: number; items: number[] };
type AxisItems = { count: number; grand: boolean; subtotalDepths: Set<number>; outlineDepths: Set<number>; entries: AxisItem[] };
type LayoutPart = {
  name: string; cacheId: string; ref?: string; dataRow: number; dataColumn: number; rowTotals: boolean; columnTotals: boolean; outline: boolean;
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
const axisItems = (): AxisItems => ({ count: 0, grand: false, subtotalDepths: new Set(), outlineDepths: new Set(), entries: [] });
function supported(expression: unknown): asserts expression {
  if (!expression) throw new Error('Unsupported Excel PivotTable layout or source.');
}

function pivotLayout(xml: string): LayoutPart {
  const result: LayoutPart = {
    name: '', cacheId: '', dataRow: NaN, dataColumn: NaN, rowTotals: true, columnTotals: true, outline: false, rows: [], columns: [], data: [],
    rowItems: axisItems(), colItems: axisItems(), fields: [], pages: [], pageRows: 0, pageColumns: 1, supported: true, measureSorts: [],
  };
  let lastSection = '';
  let axisItem: AxisItem | undefined;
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
        result.dataRow = index('firstDataRow');
        result.dataColumn = index('firstDataCol');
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
        axisItem = { kind, repeat: Number(attr('r') ?? 0), measure: Number(attr('i') ?? 0), items: [] };
      }
      if (depth === 3 && tag.local === 'x' && axisItem) axisItem.items.push(Number(attr('v') ?? 0));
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
      axis.entries.push(axisItem);
      const depth = axisItem.repeat + axisItem.items.length;
      // Excel can encode a subtotal above its children as a shorter ordinary axis item.
      if (axisItem.kind === 'default') axis.subtotalDepths.add(depth);
      if (axisItem.kind === 'data') axis.outlineDepths.add(depth);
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

function cacheDateSerial(value: string, epoch: number) {
  const serial = Date.parse(/(?:Z|[+-]\d\d:\d\d)$/i.test(value) ? value : value + 'Z') / 86_400_000 + epoch;
  return epoch === 25569 && serial < 61 ? serial - 1 : serial;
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
      const serial = cacheDateSerial(value, epoch);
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
  let groupSection = '';
  let unsupported = false;
  const fields: Scalar[][] = [];
  const sourceNames: string[] = [];
  const calculatedFields: PivotCalculatedField[] = [];
  const fieldNames: string[] = [];
  const axisFields = new Map<number, number>();
  const valueFields = new Map<number, number>();
  const dateFields = new Map<number, CacheDateGroup>();
  const dateValues = new Set<number>();
  const derived = new Set<number>();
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
      const index = fields.length;
      fieldNames.push(name);
      if (disabled(attr('databaseField'))) {
        if (formula === undefined) derived.add(index);
        else {
          valueFields.set(index, sourceNames.length + calculatedFields.length);
          calculatedFields.push({ name, formula: decodeExcelFormula(decodeXstring(formula)) });
        }
      } else {
        if (formula !== undefined || calculatedFields.length || derived.size) unsupported = true;
        axisFields.set(index, sourceNames.length);
        valueFields.set(index, sourceNames.length);
        sourceNames.push(name);
      }
      fields.push([]);
    }
    if (depth === 3 && section === 'cacheFields') {
      fieldSection = tag.local;
      if (tag.local === 'sharedItems' && enabled(attr('containsDate'))) dateValues.add(fields.length - 1);
      if (tag.local === 'fieldGroup') dateFields.set(fields.length - 1, {
        base: Number(attr('base') ?? NaN), parent: attr('par') === undefined ? undefined : Number(attr('par')), labels: [],
      });
    }
    if (depth === 4 && section === 'cacheFields' && fieldSection === 'sharedItems') fields.at(-1)?.push(sharedValue(entry, epoch));
    if (section !== 'cacheFields' || fieldSection !== 'fieldGroup') return;
    const group = dateFields.get(fields.length - 1);
    if (depth === 4 && group) {
      groupSection = tag.local;
      if (tag.local === 'rangePr') {
        if (group.unit !== undefined) unsupported = true;
        group.unit = attr('groupBy') ?? '';
        const interval = Number(attr('groupInterval') ?? 1);
        if (group.unit === 'days') group.interval = interval;
        else if (interval !== 1) unsupported = true;
        group.start = attr('startDate');
        group.end = attr('endDate');
        group.fixedStart = disabled(attr('autoStart')) || undefined;
        group.fixedEnd = disabled(attr('autoEnd')) || undefined;
      } else if (tag.local !== 'groupItems') unsupported = true;
    }
    if (depth === 5 && group && groupSection === 'groupItems') {
      const value = attr('v');
      if (tag.local === 's' && value !== undefined) group.labels.push(decodeXstring(value));
      else if (tag.local === 'm') group.labels.push(null);
      else unsupported = true;
    }
  });
  supported(type === 'worksheet' && worksheet && !unsupported && [...derived].every(field => dateFields.has(field)));
  const directSheet = worksheet.sheet ? sheetIds.get(worksheet.sheet) : undefined;
  const directRange = parseRange(worksheet.ref);
  const source = directSheet && directRange ? { sheetId: directSheet, range: directRange }
    : worksheet.name ? await tableSource(worksheet.name) : undefined;
  supported(source && source.range.endColumn - source.range.startColumn + 1 === sourceNames.length
    && calculatedFields.length <= maxPivotMeasures && dateFields.size <= maxPivotMeasures && cellCount(source.range) <= maxPivotCells);
  compilePivotCalculations(calculatedFields, sourceNames);
  const groups: PivotDateGroup[] = [];
  const taken = new Set([...sourceNames, ...calculatedFields.map(field => field.name)].map(name => name.toLowerCase()));
  for (const [index, saved] of dateFields) {
    const { base, parent, unit, interval, start, end, fixedStart, fixedEnd, labels } = saved;
    if (unit === undefined && !derived.has(index) && Number.isNaN(base) && !labels.length) {
      supported(parent !== undefined && dateFields.get(parent)?.base === index);
      continue;
    }
    supported(isPivotDateGroupUnit(unit) && start && end && base >= 0 && base < sourceNames.length
      && Number.isSafeInteger(base) && (derived.has(index) || index === base)
      && (parent === undefined || parent !== index && dateFields.get(parent)?.base === base));
    const label = derived.has(index) ? fieldNames[index] : `${pivotDateGroupUnits[unit]} (${sourceNames[base]})`;
    const name = pivotDateGroupName(label, taken);
    taken.add(name.toLowerCase());
    const group = { field: base, name, unit, ...(interval === undefined ? {} : { interval }), range: { start: cacheDateSerial(start, epoch), end: cacheDateSerial(end, epoch),
      fixedStart, fixedEnd, labels: labels.filter(label => label !== null) } };
    supported(isPivotDateGroup(group, sourceNames.length));
    axisFields.set(index, sourceNames.length + groups.length);
    groups.push(group);
    fields[index] = labels;
  }
  return { ...source, fields, axisFields, valueFields, names: fieldNames, dateFields: dateValues,
    calculatedFields: calculatedFields.length ? calculatedFields : undefined, dateGroups: groups.length ? groups : undefined };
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

function nativePivotLookup(layout: LayoutPart, source: Source, book: IWorkbookData, sheetId: string, range: IRange) {
  const { dataRow, dataColumn } = layout;
  const sheet = book.sheets[sheetId];
  const dateSystem = book.dateSystem ?? DateSystem.Date1900;
  const style = (value: typeof sheet.defaultStyle) => typeof value === 'string' ? book.styles[value] : value;
  const displayDate = (value: number, row: number, column: number): PivotLookupValue => {
    const pattern = style(sheet.cellData?.[row]?.[column]?.s)?.n?.pattern
      ?? style(sheet.rowData?.[row]?.s)?.n?.pattern ?? style(sheet.columnData?.[column]?.s)?.n?.pattern;
    return pattern && numfmt.getFormatInfo(pattern).isDate
      ? { date: value, label: numfmt.format(pattern, value, { dateSystem, throws: false }) } : value;
  };
  const axis = (fields: number[], items: AxisItems, down: boolean): PivotLookupAxis => {
    let previous: number[] = [];
    const hasMeasures = fields.includes(-2);
    const entries = items.entries.map((entry, offset) => {
      const measure = hasMeasures ? entry.measure : undefined;
      if (entry.kind === 'grand') return { values: [], measure };
      if (!Number.isSafeInteger(entry.repeat) || entry.repeat < 0 || entry.repeat > previous.length) return null;
      const refs = [...previous.slice(0, entry.repeat), ...entry.items];
      previous = refs;
      if (entry.kind !== 'data' && entry.kind !== 'default' || fields.length && refs.length > fields.length) return null;
      const values: PivotLookupValue[] = [];
      for (const [position, field] of fields.slice(0, refs.length).entries()) {
        if (field === -2) continue;
        const cached = layout.fields[field]?.items[refs[position]];
        const value = cached && source.fields[field]?.[cached.cacheIndex];
        if (value === undefined || cached.customCaption) return null;
        const level = values.length;
        const row = range.startRow + (down ? dataRow + offset : Math.max(0, dataRow - fields.length + position));
        const column = range.startColumn + (down ? Math.min(level, Math.max(0, dataColumn - 1)) : dataColumn + offset);
        values.push(typeof value === 'number' && source.dateFields.has(field) ? displayDate(value, row, column) : value);
      }
      return { values, measure };
    });
    return { fields: fields.filter(field => field !== -2).map(field => source.names[field]), entries };
  };
  const lookup = { dataRow, dataColumn,
    measures: layout.data.map(({ field, name }) => ({ caption: name ?? source.names[field], source: source.names[field] })),
    rows: axis(layout.rows, layout.rowItems, true), columns: axis(layout.columns, layout.colItems, false),
    filters: layout.pages.flatMap(({ field, selected }) => {
      if (selected === undefined || layout.fields[field]?.multiple) return [];
      const cached = layout.fields[field]?.items[selected];
      const value = cached && source.fields[field]?.[cached.cacheIndex];
      return value === undefined || cached.customCaption ? [] : [{ field: source.names[field], value }];
    }),
  };
  return isPivotLookup(lookup, range) ? lookup : undefined;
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
      const axisField = (field: number) => {
        const index = source.axisFields.get(field);
        supported(index !== undefined);
        return index;
      };
      const axisRules = <T extends { field: number }>(rules: T[] | undefined) =>
        rules?.map(rule => ({ ...rule, field: axisField(rule.field) }));
      const rowTotals = columns.length && layout.colItems.count ? layout.colItems.grand : layout.rowTotals;
      const columnTotals = rows.length && layout.rowItems.count ? layout.rowItems.grand : layout.columnTotals;
      const measureSorts = layout.measureSorts.filter(rule => rule.measure >= 0 && rule.measure < layout.data.length
        && Number.isInteger(rule.measure) && (rows.includes(rule.field) || columns.includes(rule.field)));
      const measures = layout.data.map<PivotMeasure>(({ baseItemIndex, ...measure }) => {
        const field = source.valueFields.get(measure.field);
        supported(field !== undefined);
        const mapped = { ...measure, field, baseField: measure.baseField === undefined ? undefined : axisField(measure.baseField) };
        if (baseItemIndex === undefined) return mapped;
        if (baseItemIndex === pivotRelativeBaseItems.previous) return { ...mapped, baseItem: 'previous' };
        if (baseItemIndex === pivotRelativeBaseItems.next) return { ...mapped, baseItem: 'next' };
        const native = measure.baseField!;
        const item = layout.fields[native]?.items[baseItemIndex];
        const value = item && source.fields[native]?.[item.cacheIndex];
        supported(value !== undefined && !item?.customCaption);
        return { ...mapped, baseItem: { value } };
      });
      const pages = filterRange(layout, outputRange);
      const pivot: PivotSpec = {
        id: uid(), title: layout.name, sheetId: source.sheetId, range: source.range,
        destination: layout.pages.length && !pages ? undefined : {
          sheetId: sheet.sheetId, range: outputRange, filterRange: pages,
          lookup: nativePivotLookup(layout, source, book, sheet.sheetId, outputRange),
        },
        rowField: rows.length ? axisField(rows[0]) : null, additionalRowFields: rows.length > 1 ? rows.slice(1).map(axisField) : undefined,
        columnField: columns.length ? axisField(columns[0]) : null, additionalColumnFields: columns.length > 1 ? columns.slice(1).map(axisField) : undefined,
        valueField: measures[0].field, aggregate: measures[0].aggregate, valueName: measures[0].name,
        valueDisplay: measures[0].display,
        valueBaseField: measures[0].baseField,
        valueBaseItem: measures[0].baseItem,
        valuePercentFormat: measures[0].percentFormat,
        additionalMeasures: measures.length > 1 ? measures.slice(1) : undefined,
        calculatedFields: source.calculatedFields,
        dateGroups: source.dateGroups,
        errorCaption: layout.errorCaption,
        rowMeasurePosition, columnMeasurePosition,
        rowSubtotals: axisRules(axisSubtotals(layout, layout.rows, layout.rowItems)),
        columnSubtotals: axisRules(axisSubtotals(layout, layout.columns, layout.colItems)),
        labelFilters: axisRules(layout.labelFilters),
        dateFilters: axisRules(layout.dateFilters),
        valueFilters: axisRules(layout.valueFilters),
        measureSorts: measureSorts.length ? axisRules(measureSorts) : undefined,
        totals: columnTotals && rowTotals, rowTotals, columnTotals,
      };
      pivot.reportFilters = axisRules(reportFilters(layout, source));
      const pageFields = new Set(layout.pages.map(page => page.field));
      const axisFields = new Set([...rows, ...columns]);
      const hiddenSourceItems = layout.fields.flatMap((_definition, field) => {
        if (axisFields.has(field) || pageFields.has(field)) return [];
        const items = hiddenValues(layout, source, field);
        return items?.length ? [{ field: axisField(field), items }] : [];
      });
      if (hiddenSourceItems.length) pivot.hiddenSourceItems = hiddenSourceItems;
      const axisItemOrder = [...axisFields].flatMap(field => {
        const items = layout.fields[field]?.items.filter(item => Number.isSafeInteger(item.cacheIndex) && item.cacheIndex >= 0);
        if (!items?.length || !source.fields[field] || items.some(item => item.cacheIndex >= source.fields[field].length)) return [];
        return [{ field: axisField(field), items: [...new Set(items.map(item => cacheValue(source, field, item.cacheIndex)))] }];
      });
      if (axisItemOrder.length) pivot.axisItemOrder = axisItemOrder;
      supported(isPivotLayout(pivot, source.range.endColumn - source.range.startColumn + 1));
      if (rows.length) pivot.hiddenRows = hiddenValues(layout, source, rows[0]);
      pivot.hiddenRowItems = rows.length > 1 ? rows.slice(1).flatMap(field => {
        const items = hiddenValues(layout, source, field);
        return items?.length ? [{ field: axisField(field), items }] : [];
      }) : undefined;
      if (columns.length) pivot.hiddenColumns = hiddenValues(layout, source, columns[0]);
      pivot.hiddenColumnItems = columns.length > 1 ? columns.slice(1).flatMap(field => {
        const items = hiddenValues(layout, source, field);
        return items?.length ? [{ field: axisField(field), items }] : [];
      }) : undefined;
      pivots.push(pivot);
    } catch {
      omitted++;
    }
  }
  return { pivots, omitted };
}
