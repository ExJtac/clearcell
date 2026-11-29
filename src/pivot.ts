import { DateSystem, numfmt, type IRange } from '@univerjs/core';
import type { Scalar } from './analytics';
import { compilePivotCalculations, maxPivotFormulaLength, type PivotCalculatedField } from './pivot-calculations';
import { groupedPivotRows, isPivotDateGroup, preparePivotDateGroups, type PivotDateGroup } from './pivot-date-groups';
import { isPivotDateSerial, pivotCalendarFormat, pivotTimestampFormat, selectedPivotDate, validPivotDateCondition, type PivotDateFilter } from './pivot-dates';
import { isPivotLabelOperator, isPivotLabelRange, selectedPivotLabel, type PivotLabelFilter } from './pivot-labels';
import type { PivotLookup } from './pivot-lookup';
import { comparePivotBaseValue, hasPivotDisplayBaseField, isPivotComparisonDisplay, isPivotParentDisplay, isPivotSeriesDisplay, isPivotRank, isPivotRankLimit, isPivotResultError, isPivotValueDisplay, isPivotValueOperand, isPivotValueOperator, isPivotValueRange, pivotDisplayNumberFormat, pivotPercentFormat, selectedPivotValue, selectionThreshold, showPivotBaseValues, type PivotBaseItem, type PivotMeasureSort, type PivotPercentFormat, type PivotValueDisplay, type PivotValueFilter } from './pivot-values';

export const aggregates = {
  sum: 'Sum',
  count: 'Count nonempty',
  countNums: 'Count numbers',
  average: 'Average',
  min: 'Minimum',
  max: 'Maximum',
  product: 'Product',
  stdDev: 'Standard deviation (sample)',
  stdDevp: 'Standard deviation (population)',
  var: 'Variance (sample)',
  varp: 'Variance (population)',
} as const;
export type Aggregate = keyof typeof aggregates;
const subtotalLabels: Record<Aggregate, string> = {
  sum: 'Sum', count: 'Count', average: 'Average', max: 'Max', min: 'Min', product: 'Product', countNums: 'Count Numbers',
  stdDev: 'StdDev', stdDevp: 'StdDevp', var: 'Var', varp: 'Varp',
};
export const pivotSubtotalFunctions = Object.keys(subtotalLabels) as Aggregate[];
export const pivotSubtotalCaption = (value: Scalar, aggregate?: Aggregate) => `${value ?? '(blank)'} ${aggregate ? subtotalLabels[aggregate] : 'Total'}`;
export type PivotMeasure = { field: number; aggregate: Aggregate; name?: string; display?: PivotValueDisplay; baseField?: number; baseItem?: PivotBaseItem; percentFormat?: PivotPercentFormat };
export const maxPivotMeasures = 256;
export type PivotReportFilter = {
  field: number;
  selection?: { mode: 'one'; value: Scalar } | { mode: 'many'; hidden: Scalar[] };
};
type FieldItems = { field: number; items: Scalar[] };
export type PivotSubtotal = { field: number; position: 'before' | 'after'; functions?: Aggregate[] };
export type PivotLayout = {
  rowField: number | null;
  additionalRowFields?: number[];
  columnField: number | null;
  additionalColumnFields?: number[];
  valueField: number;
  aggregate: Aggregate;
  valueName?: string;
  valueDisplay?: PivotValueDisplay;
  valueBaseField?: number;
  valueBaseItem?: PivotBaseItem;
  valuePercentFormat?: PivotPercentFormat;
  additionalMeasures?: PivotMeasure[];
  calculatedFields?: PivotCalculatedField[];
  dateGroups?: PivotDateGroup[];
  rowMeasurePosition?: number;
  columnMeasurePosition?: number;
  rowSubtotals?: PivotSubtotal[];
  columnSubtotals?: PivotSubtotal[];
  totals: boolean;
  rowTotals?: boolean;
  columnTotals?: boolean;
  errorCaption?: string;
  hiddenRows?: Scalar[];
  hiddenRowItems?: FieldItems[];
  hiddenColumns?: Scalar[];
  hiddenColumnItems?: FieldItems[];
  hiddenSourceItems?: FieldItems[];
  axisItemOrder?: FieldItems[];
  reportFilters?: PivotReportFilter[];
  labelFilters?: PivotLabelFilter[];
  dateFilters?: PivotDateFilter[];
  valueFilters?: PivotValueFilter[];
  measureSorts?: PivotMeasureSort[];
};
export type PivotSpec = PivotLayout & {
  id: string;
  title: string;
  sheetId: string;
  range: IRange;
  destination?: { sheetId: string; range: IRange; filterRange?: IRange; linked?: true; lookup?: PivotLookup };
};

export type PivotSourceErrors = ReadonlyMap<Scalar[], ReadonlyMap<number, string>>;
export type PivotSourceMetadata = { dateFormats?: ReadonlyMap<number, string>; errors?: PivotSourceErrors };
type SourceError = { code: string; order: number };
type Accumulator = {
  count: number;
  numbers: number;
  sum: number;
  min: number;
  max: number;
  product?: number;
  firstError?: SourceError;
  moments?: { mean: number; squaredDeviations: number };
};

const isVarianceAggregate = (aggregate: Aggregate) =>
  aggregate === 'stdDev' || aggregate === 'stdDevp' || aggregate === 'var' || aggregate === 'varp';

const empty = (functions: Aggregate[]): Accumulator => ({
  count: 0,
  numbers: 0,
  sum: 0,
  min: Infinity,
  max: -Infinity,
  product: functions.includes('product') ? 1 : undefined,
  moments: functions.some(isVarianceAggregate) ? { mean: 0, squaredDeviations: 0 } : undefined,
});

function multiply(left: number, right: number) {
  return left === 0 || right === 0 ? 0 : left * right;
}

function accumulate(acc: Accumulator, value: Scalar, error?: SourceError) {
  if (value !== null && value !== '') acc.count++;
  if (error) {
    acc.firstError ??= error;
    return;
  }
  if (typeof value !== 'number' || !Number.isFinite(value)) return;
  acc.numbers++;
  acc.sum += value;
  acc.min = Math.min(acc.min, value);
  acc.max = Math.max(acc.max, value);
  if (acc.product !== undefined) acc.product = multiply(acc.product, value);
  if (acc.moments) {
    const delta = value - acc.moments.mean;
    acc.moments.mean += delta / acc.numbers;
    acc.moments.squaredDeviations += delta * (value - acc.moments.mean);
  }
}

const countsValues = (aggregate: Aggregate) => aggregate === 'count' || aggregate === 'countNums';

function result(acc: Accumulator | undefined, aggregate: Aggregate, showCountErrors = false): Scalar {
  if (!acc) return null;
  if (acc.firstError && (showCountErrors || !countsValues(aggregate))) return acc.firstError.code;
  if (aggregate === 'count' || aggregate === 'sum') return acc[aggregate];
  if (aggregate === 'countNums') return acc.numbers;
  if (aggregate === 'product') return !acc.numbers ? 0 : Number.isFinite(acc.product) ? acc.product! : '#NUM!';
  if (isVarianceAggregate(aggregate)) {
    const sample = aggregate === 'stdDev' || aggregate === 'var';
    const size = acc.numbers - Number(sample);
    if (size < 1) return '#DIV/0!';
    const variance = Math.max(0, acc.moments!.squaredDeviations / size);
    if (!Number.isFinite(variance)) return '#NUM!';
    return aggregate === 'stdDev' || aggregate === 'stdDevp' ? Math.sqrt(variance) : variance;
  }
  if (!acc.numbers) return null;
  if (aggregate === 'average') return acc.sum / acc.numbers;
  return aggregate === 'min' ? acc.min : acc.max;
}

export const pivotCategory = (value: Scalar | undefined): Scalar => value === '' ? null : value ?? null;
const label = (value: Scalar): Exclude<Scalar, null> => value ?? '(blank)';
export const pivotRowFields = (layout: Pick<PivotLayout, 'rowField' | 'additionalRowFields'>) =>
  layout.rowField === null ? [] : [layout.rowField, ...(layout.additionalRowFields ?? [])];
export const pivotColumnFields = (layout: Pick<PivotLayout, 'columnField' | 'additionalColumnFields'>) =>
  layout.columnField === null ? [] : [layout.columnField, ...(layout.additionalColumnFields ?? [])];
export const pivotMeasures = (layout: Pick<PivotLayout, 'valueField' | 'aggregate' | 'valueName' | 'valueDisplay' | 'valueBaseField' | 'valueBaseItem' | 'valuePercentFormat' | 'additionalMeasures'>): PivotMeasure[] =>
  [{ field: layout.valueField, aggregate: layout.aggregate, name: layout.valueName, display: layout.valueDisplay,
    baseField: layout.valueBaseField, baseItem: layout.valueBaseItem, percentFormat: layout.valuePercentFormat },
    ...(layout.additionalMeasures ?? [])];

export function pivotMeasureNames(measures: PivotMeasure[], headers: readonly Scalar[]) {
  const taken = new Set<string>();
  return measures.map(({ field, aggregate, name }) => {
    const base = name?.trim() || `${aggregates[aggregate]} of ${headers[field] || 'Value'}`;
    for (let count = 1; ; count++) {
      const suffix = count === 1 ? '' : ` ${count}`;
      const caption = base.slice(0, 255 - suffix.length) + suffix;
      const key = caption.toLowerCase();
      if (!taken.has(key)) {
        taken.add(key);
        return caption;
      }
    }
  });
}

export function isPivotLayout(value: Record<string, unknown>, width: number): boolean {
  const groups = value.dateGroups ?? [];
  if (!Array.isArray(groups) || groups.length > maxPivotMeasures || !groups.every(group => isPivotDateGroup(group, width))
    || new Set(groups.map(group => group.name.toLowerCase())).size !== groups.length) return false;
  const intervalFields = new Set(groups.filter(group => group.unit === 'days').map(group => group.field));
  for (const field of intervalFields) if (groups.filter(group => group.field === field).length > 1) return false;
  const field = (index: unknown) => typeof index === 'number' && Number.isSafeInteger(index) && index >= 0 && index < width + groups.length;
  const scalar = (item: unknown) => item === null || typeof item === 'string' || typeof item === 'boolean'
    || typeof item === 'number' && Number.isFinite(item);
  const filters = (items: unknown) => items === undefined || Array.isArray(items) && items.every(scalar);
  const record = (item: unknown): item is Record<string, unknown> => item !== null && typeof item === 'object' && !Array.isArray(item);
  const aggregate = (name: unknown) => typeof name === 'string' && Object.hasOwn(aggregates, name);
  const rowExtras = value.additionalRowFields ?? [];
  const columnExtras = value.additionalColumnFields ?? [];
  if (value.rowField !== null && !field(value.rowField) || value.columnField !== null && !field(value.columnField)
    || !Array.isArray(rowExtras) || !rowExtras.every(field) || !Array.isArray(columnExtras) || !columnExtras.every(field)
    || value.rowField === null && rowExtras.length || value.columnField === null && columnExtras.length) return false;
  const axisFields = [...(value.rowField === null ? [] : [value.rowField]), ...rowExtras,
    ...(value.columnField === null ? [] : [value.columnField]), ...columnExtras];
  const occupied = new Set(axisFields);
  if (occupied.size !== axisFields.length && !(value.rowField === value.columnField && !rowExtras.length && !columnExtras.length)) return false;
  const validFieldItems = (entries: unknown, allowed: (field: unknown) => boolean) => {
    if (entries === undefined) return true;
    const itemFields = new Set<unknown>();
    return Array.isArray(entries) && entries.every(entry => {
      if (!record(entry) || !allowed(entry.field) || itemFields.has(entry.field) || !Array.isArray(entry.items) || !filters(entry.items)) return false;
      itemFields.add(entry.field);
      return true;
    });
  };
  if (!validFieldItems(value.hiddenRowItems, field => rowExtras.includes(field))
    || !validFieldItems(value.hiddenColumnItems, field => columnExtras.includes(field))
    || !validFieldItems(value.axisItemOrder, field => occupied.has(field))) return false;
  const validSubtotals = (entries: unknown, axis: unknown[]) => {
    if (entries === undefined) return true;
    const fields = new Set<unknown>();
    return Array.isArray(entries) && entries.every(entry => {
      if (!record(entry) || !axis.includes(entry.field) || !field(entry.field) || fields.has(entry.field)
        || entry.position !== 'before' && entry.position !== 'after') return false;
      const functions = entry.functions;
      if (functions === undefined && axis.at(-1) === entry.field) return false;
      if (functions !== undefined && (entry.position !== 'after' || !Array.isArray(functions) || !functions.length
        || new Set(functions).size !== functions.length || !functions.every(aggregate))) return false;
      fields.add(entry.field);
      return true;
    });
  };
  if (!validSubtotals(value.rowSubtotals, [value.rowField, ...rowExtras])
    || !validSubtotals(value.columnSubtotals, [value.columnField, ...columnExtras])) return false;
  const labelFields = new Set<unknown>();
  if (value.labelFilters !== undefined && (!Array.isArray(value.labelFilters) || !value.labelFilters.every(rule => {
    if (!record(rule) || !occupied.has(rule.field) || labelFields.has(rule.field) || !isPivotLabelOperator(rule.operator)
      || typeof rule.text !== 'string' || (isPivotLabelRange(rule.operator) ? typeof rule.end !== 'string' : rule.end !== undefined)) return false;
    labelFields.add(rule.field);
    return true;
  }))) return false;
  const dateFields = new Set<unknown>();
  if (value.dateFilters !== undefined && (!Array.isArray(value.dateFilters) || !value.dateFilters.every(rule => {
    if (!record(rule) || !occupied.has(rule.field) || Number(rule.field) >= width || dateFields.has(rule.field) || labelFields.has(rule.field)
      || !validPivotDateCondition(rule)) return false;
    dateFields.add(rule.field);
    return true;
  }))) return false;
  const pages = value.reportFilters;
  const fields = new Set<unknown>();
  if (pages !== undefined && (!Array.isArray(pages) || !pages.every(page => {
    if (!record(page) || !field(page.field) || occupied.has(page.field) || fields.has(page.field)) return false;
    fields.add(page.field);
    const selected = page.selection;
    return selected === undefined || record(selected) && (selected.mode === 'one' && scalar(selected.value)
      || selected.mode === 'many' && Array.isArray(selected.hidden) && selected.hidden.length > 0 && filters(selected.hidden));
  }))) return false;
  if (!validFieldItems(value.hiddenSourceItems, index => field(index) && !occupied.has(index) && !fields.has(index))) return false;
  const caption = (name: unknown) => name === undefined || typeof name === 'string' && name.length <= 255;
  const display = (value: unknown, baseField: unknown, baseItem: unknown) => {
    if (hasPivotDisplayBaseField(value) ? !field(baseField) : baseField !== undefined) return false;
    if (!isPivotComparisonDisplay(value)) return baseItem === undefined && (value === undefined || isPivotValueDisplay(value));
    return baseItem === 'previous' || baseItem === 'next' || record(baseItem) && scalar(baseItem.value);
  };
  const percentFormat = (value: unknown) => value === undefined || value === '0%' || value === pivotPercentFormat;
  const calculations = value.calculatedFields;
  if (calculations !== undefined && (!Array.isArray(calculations) || calculations.length > maxPivotMeasures
    || !calculations.every(field => record(field) && typeof field.name === 'string' && field.name.trim().length > 0
      && field.name.length <= 255 && typeof field.formula === 'string' && field.formula.trim().length > 0 && field.formula.length <= maxPivotFormulaLength))) return false;
  const valueField = (index: unknown, summary: unknown) => typeof index === 'number' && Number.isSafeInteger(index) && index >= 0
    && (index < width || index < width + (Array.isArray(calculations) ? calculations.length : 0) && summary === 'sum');
  const measures = value.additionalMeasures;
  const position = (position: unknown, fields: number) => position === undefined || Array.isArray(measures) && measures.length > 0
    && typeof position === 'number' && Number.isSafeInteger(position) && position >= 0 && position <= fields;
  const measure = (index: unknown) => typeof index === 'number' && Number.isInteger(index) && index >= 0
    && index <= (Array.isArray(measures) ? measures.length : 0);
  const byAxisField = (entries: unknown, valid: (entry: Record<string, unknown>) => boolean) => {
    if (entries === undefined) return true;
    const seen = new Set<unknown>();
    return Array.isArray(entries) && entries.every(entry => {
      if (!record(entry) || !occupied.has(entry.field) || seen.has(entry.field) || !measure(entry.measure) || !valid(entry)) return false;
      seen.add(entry.field);
      return true;
    });
  };
  return valueField(value.valueField, value.aggregate) && aggregate(value.aggregate) && caption(value.valueName)
    && display(value.valueDisplay, value.valueBaseField, value.valueBaseItem) && percentFormat(value.valuePercentFormat)
    && (measures === undefined || Array.isArray(measures) && measures.length < maxPivotMeasures && measures.every(measure =>
      record(measure) && valueField(measure.field, measure.aggregate) && aggregate(measure.aggregate) && caption(measure.name)
      && display(measure.display, measure.baseField, measure.baseItem) && percentFormat(measure.percentFormat)))
    && byAxisField(value.valueFilters, ({ operator, value, end, bottom }) => isPivotValueOperator(operator) && isPivotValueOperand(value)
      && (isPivotValueRange(operator) ? isPivotValueOperand(end) : end === undefined)
      && (isPivotRank(operator) ? isPivotRankLimit(operator, value) && (bottom === undefined || typeof bottom === 'boolean') : bottom === undefined))
    && byAxisField(value.measureSorts, ({ direction }) => direction === 'ascending' || direction === 'descending')
    && position(value.rowMeasurePosition, rowExtras.length + Number(value.rowField !== null))
    && position(value.columnMeasurePosition, columnExtras.length + Number(value.columnField !== null))
    && !(value.rowMeasurePosition !== undefined && value.columnMeasurePosition !== undefined)
    && typeof value.totals === 'boolean'
    && (value.rowTotals === undefined || typeof value.rowTotals === 'boolean')
    && (value.columnTotals === undefined || typeof value.columnTotals === 'boolean')
    && caption(value.errorCaption)
    && filters(value.hiddenRows) && filters(value.hiddenColumns);
}

export function pivotItems(rows: readonly Scalar[][], field: number): Scalar[] {
  return [...new Set(rows.slice(1).filter(row => row.some(value => value !== null && value !== '')).map(row => pivotCategory(row[field])))];
}

export function selectedPivotItems(filter: PivotReportFilter): (value: Scalar) => boolean {
  const selection = filter.selection;
  if (selection?.mode === 'one') return value => value === selection.value;
  if (selection?.mode === 'many') {
    const hidden = new Set(selection.hidden);
    return value => !hidden.has(value);
  }
  return () => true;
}

/** Pivot totals aggregate source records, including for averages and extrema. */
export function buildPivot(rows: readonly Scalar[][], layout: PivotLayout, dateSystem?: DateSystem, today?: Date, source?: PivotSourceMetadata): Scalar[][] {
  return summarizePivot(rows, layout, dateSystem, today, source).output;
}

type AxisGroup = {
  values: Scalar[]; order: number[]; totals: Accumulator[];
  subtotal?: PivotSubtotal['position']; subtotalAggregate?: Aggregate; innerSubtotalOrder?: number;
};
type ColumnGroup = AxisGroup & { key: string };
type RowGroup = AxisGroup & { cells: Map<string, Accumulator[]> };

function pivotAncestorTotals<Group extends AxisGroup, Opposite>(
  details: ReadonlyMap<string, Group>, initialize: () => Accumulator[],
  cell: (key: string, detail: Group, opposite: Opposite) => Accumulator[] | undefined,
) {
  type Detail = [string, Group];
  const depths = new Map<number, Map<string, Detail[]>>();
  const totals = new Map<Opposite, Map<string, Accumulator[] | undefined>>();
  return (path: Scalar[], depth: number, opposite: Opposite) => {
    const prefix = JSON.stringify(path.slice(0, depth));
    let cached = totals.get(opposite);
    if (!cached) {
      cached = new Map();
      totals.set(opposite, cached);
    }
    if (cached.has(prefix)) return cached.get(prefix);
    let byPrefix = depths.get(depth);
    if (!byPrefix) {
      byPrefix = new Map();
      for (const entry of details) {
        const group = entry[1];
        if (group.subtotal) continue;
        const key = JSON.stringify(group.values.slice(0, depth));
        const list = byPrefix.get(key);
        if (list) list.push(entry);
        else byPrefix.set(key, [entry]);
      }
      depths.set(depth, byPrefix);
    }
    let total: Accumulator[] | undefined;
    for (const [key, detail] of byPrefix.get(prefix) ?? []) {
      const accumulators = cell(key, detail, opposite);
      if (accumulators) mergeAccumulators(total ??= initialize(), accumulators);
    }
    cached.set(prefix, total);
    return total;
  };
}

function axisGroup(values: Scalar[], prefixes: Map<string, number>, totals: Accumulator[], subtotal?: PivotSubtotal['position'], subtotalAggregate?: Aggregate,
  innerSubtotalOrder?: number): AxisGroup {
  const order = innerSubtotalOrder === undefined ? values.map((_, level) => {
    const prefix = JSON.stringify(values.slice(0, level + 1));
    if (!prefixes.has(prefix)) prefixes.set(prefix, prefixes.size);
    return prefixes.get(prefix)!;
  }) : [];
  return { values, order, totals, subtotal, subtotalAggregate, innerSubtotalOrder };
}

function comparePaths(a: AxisGroup, b: AxisGroup) {
  if (a.innerSubtotalOrder !== undefined || b.innerSubtotalOrder !== undefined) {
    return (a.innerSubtotalOrder ?? -1) - (b.innerSubtotalOrder ?? -1);
  }
  const shared = Math.min(a.order.length, b.order.length);
  for (let level = 0; level < shared; level++) {
    if (a.order[level] !== b.order[level]) return a.order[level] - b.order[level];
  }
  if (a.order.length === b.order.length) return 0;
  return a.order.length < b.order.length ? a.subtotal === 'before' ? -1 : 1 : b.subtotal === 'before' ? 1 : -1;
}

function mergeAccumulators(target: Accumulator[], values: Accumulator[]) {
  values.forEach((value, index) => mergeAccumulator(target[index], value));
}

function mergeAccumulator(target: Accumulator, value: Accumulator) {
  if (value.firstError && (!target.firstError || value.firstError.order < target.firstError.order)) target.firstError = value.firstError;
  if (target.product !== undefined && value.product !== undefined) target.product = multiply(target.product, value.product);
  if (target.moments && value.moments && value.numbers) {
    const combined = target.numbers + value.numbers;
    const delta = value.moments.mean - target.moments.mean;
    const betweenGroups = target.numbers ? delta ** 2 * (target.numbers / combined) * value.numbers : 0;
    target.moments.mean += delta * (value.numbers / combined);
    target.moments.squaredDeviations += value.moments.squaredDeviations + betweenGroups;
  }
  target.count += value.count;
  target.numbers += value.numbers;
  target.sum += value.sum;
  target.min = Math.min(target.min, value.min);
  target.max = Math.max(target.max, value.max);
}

type MeasurePlan = { fields: readonly number[]; aggregate: Aggregate; calculation?: ReturnType<typeof compilePivotCalculations>[number] };

function readMeasure(plan: MeasurePlan, source: Accumulator[], positions: readonly number[], subtotal?: Aggregate, showCountErrors = false): Scalar {
  if (!plan.calculation) return result(source[positions[0]], subtotal ?? plan.aggregate, showCountErrors);
  if (subtotal) return null;
  return plan.calculation.evaluate(field => {
    const value = source[positions[plan.fields.indexOf(field)]];
    return value.firstError?.code ?? value.sum;
  });
}

function filterPivotValues(rows: readonly Scalar[][], rule: PivotValueFilter, axis: number[], measure: MeasurePlan, errors?: PivotSourceErrors) {
  const parents = axis.slice(0, axis.indexOf(rule.field));
  const parentKey = (row: Scalar[]) => parents.length ? JSON.stringify(parents.map(field => pivotCategory(row[field]))) : '';
  const groups = new Map<string, Map<Scalar, Accumulator[]>>();
  const functions = [measure.aggregate];
  const positions = measure.fields.map((_, index) => index);
  for (const [order, row] of rows.entries()) {
    const parent = parentKey(row);
    let siblings = groups.get(parent);
    if (!siblings) groups.set(parent, siblings = new Map());
    const item = pivotCategory(row[rule.field]);
    let acc = siblings.get(item);
    if (!acc) siblings.set(item, acc = measure.fields.map(() => empty(functions)));
    const sourceErrors = errors?.get(row);
    measure.fields.forEach((field, index) => {
      const code = sourceErrors?.get(field);
      accumulate(acc[index], row[field] ?? null, code ? { code, order } : undefined);
    });
  }
  const allowed = new Map<string, Set<Scalar>>();
  for (const [parent, siblings] of groups) {
    const scores = [...siblings].flatMap(([item, acc]) => {
      const score = readMeasure(measure, acc, positions);
      return typeof score === 'number' && Number.isFinite(score) ? [{ item, score }] : [];
    });
    const rank = isPivotRank(rule.operator);
    const threshold = rank ? selectionThreshold(scores.map(entry => entry.score), rule) : undefined;
    const selected = rank
      ? scores.filter(({ score }) => threshold !== undefined && (rule.bottom ? score <= threshold : score >= threshold))
      : scores.filter(({ score }) => selectedPivotValue(score, rule));
    allowed.set(parent, new Set(selected.map(({ item }) => item)));
  }
  return rows.filter(row => allowed.get(parentKey(row))?.has(pivotCategory(row[rule.field])));
}

function orderByMeasure(
  groups: ReadonlyMap<string, AxisGroup>, fields: number[], ranks: Map<string, number>,
  sorts: PivotMeasureSort[], measures: MeasurePlan[], indexes: readonly number[][],
) {
  for (const { field, measure, direction } of sorts) {
    const depth = fields.indexOf(field) + 1;
    if (!depth) continue;
    const plan = measures[measure];
    const positions = indexes[measure];
    const subtotalPositions = positions.map((_, index) => index);
    const functions = [plan.aggregate];
    const siblings = new Map<string, Map<string, Accumulator[]>>();
    for (const group of groups.values()) {
      const parent = JSON.stringify(group.values.slice(0, depth - 1));
      const key = JSON.stringify(group.values.slice(0, depth));
      let childRanks = siblings.get(parent);
      if (!childRanks) siblings.set(parent, childRanks = new Map());
      let score = childRanks.get(key);
      if (!score) childRanks.set(key, score = positions.map(() => empty(functions)));
      positions.forEach((offset, index) => mergeAccumulator(score[index], group.totals[offset]));
    }
    for (const children of siblings.values()) {
      const ranked = [...children].map(([key, score]) => {
        const value = readMeasure(plan, score, subtotalPositions);
        return { key, value: typeof value === 'number' && Number.isFinite(value) ? value : null };
      });
      const comparison = direction === 'ascending' ? 1 : -1;
      ranked.sort((a, b) => (a.value === null || b.value === null ? Number(a.value === null) - Number(b.value === null)
        : comparison * (a.value - b.value)) || ranks.get(a.key)! - ranks.get(b.key)!);
      ranked.forEach(({ key }, index) => ranks.set(key, index));
    }
  }
}

function restoreItemOrder(groups: ReadonlyMap<string, AxisGroup>, fields: number[], ranks: Map<string, number>, order: ReadonlyMap<number, Map<Scalar, number>>) {
  const orders = fields.map(field => order.get(field));
  const seen = new Set<string>();
  for (const group of groups.values()) group.values.forEach((item, depth) => {
    const index = orders[depth];
    if (!index) return;
    const prefix = JSON.stringify(group.values.slice(0, depth + 1));
    if (seen.has(prefix)) return;
    seen.add(prefix);
    ranks.set(prefix, index.get(item) ?? index.size + ranks.get(prefix)!);
  });
}

function updateGroupOrder(groups: ReadonlyMap<string, AxisGroup>, ranks: ReadonlyMap<string, number>) {
  for (const group of groups.values()) group.order = group.values.map((_, level) => ranks.get(JSON.stringify(group.values.slice(0, level + 1)))!);
}
function subtotalGroups<T extends AxisGroup>(
  groups: Map<string, T>, fields: number[], subtotals: PivotSubtotal[],
  add: (path: Scalar[], position: PivotSubtotal['position'], aggregate?: Aggregate, innerSubtotalOrder?: number) => T,
  savedInnerOrder?: ReadonlyMap<Scalar, number>,
) {
  const levels = subtotals.map(({ field, position, functions }) => ({
    depth: fields.indexOf(field) + 1, position,
    functions: functions ? pivotSubtotalFunctions.filter(aggregate => functions.includes(aggregate)) : [undefined],
  }));
  let innerOrder: Map<Scalar, number> | undefined;
  const members = new Map<string, string[]>();
  for (const [key, group] of [...groups]) {
    const ancestors: string[] = [];
    for (const { depth, position, functions } of levels) {
      const inner = depth === fields.length;
      const item = group.values[depth - 1];
      if (inner) {
        innerOrder ??= new Map([...(savedInnerOrder?.keys() ?? [])].map((value, index) => [value, index]));
        if (!innerOrder.has(item)) innerOrder.set(item, innerOrder.size);
      }
      const path = inner ? [...Array<null>(depth - 1).fill(null), item] : group.values.slice(0, depth);
      for (const aggregate of functions) {
        const prefix = JSON.stringify([path, aggregate, inner]);
        let subtotal = groups.get(prefix);
        if (!subtotal) {
          subtotal = add(path, position, aggregate, inner ? innerOrder?.get(item) : undefined);
          groups.set(prefix, subtotal);
        }
        mergeAccumulators(subtotal.totals, group.totals);
        ancestors.push(prefix);
      }
    }
    members.set(key, ancestors);
  }
  return members;
}

export function hiddenPivotItems(primary: number | null, items?: Scalar[], extra: FieldItems[] = []) {
  const hidden = new Map(extra.map(entry => [entry.field, new Set(entry.items)]));
  if (primary !== null && items) hidden.set(primary, new Set(items));
  return hidden;
}

export function insertAxisItem<T>(axis: T[], position: number | undefined, item: T): T[] {
  return position === undefined ? axis : [...axis.slice(0, position), item, ...axis.slice(position)];
}

function axisMeasureItems<T extends AxisGroup>(groups: T[], position: number | undefined, count: number) {
  if (position === undefined) return groups.map(group => ({ group, measure: undefined }));
  const prefixes = new Map<string, T[]>();
  for (const group of groups) {
    const prefix = JSON.stringify([group.innerSubtotalOrder !== undefined, ...group.values.slice(0, position)]);
    const members = prefixes.get(prefix);
    if (members) members.push(group);
    else prefixes.set(prefix, [group]);
  }
  return [...prefixes.values()].flatMap(members => Array.from({ length: count }, (_, measure) =>
    members.map(group => ({ group, measure }))).flat());
}

export function summarizePivot(rows: readonly Scalar[][], layout: PivotLayout, dateSystem = DateSystem.Date1900, today = new Date(),
  source?: PivotSourceMetadata) {
  const header = rows[0];
  if (!header || !isPivotLayout(layout, header.length)) throw new Error('Choose valid pivot fields.');
  const dateGroups = layout.dateGroups ?? [];
  const dateGroupPlans = preparePivotDateGroups(rows, dateGroups, dateSystem);
  const projected = groupedPivotRows(rows, dateGroups, dateGroupPlans);
  const inputErrors = source?.errors;
  let errors = inputErrors;
  if (projected !== rows && inputErrors?.size) {
    errors = new Map(projected.flatMap((row, index) => {
      const values = inputErrors.get(rows[index]);
      return values ? [[row, values] as const] : [];
    }));
  }
  const measures = pivotMeasures(layout);
  const rowFields = pivotRowFields(layout);
  const columnFields = pivotColumnFields(layout);
  const rowMeasurePosition = layout.rowMeasurePosition;
  const valuesOnRows = rowMeasurePosition !== undefined;
  const valueColumns = valuesOnRows ? 1 : measures.length;
  const valueRows = valuesOnRows ? measures.length : 1;
  const columnMeasurePosition = valueColumns > 1 ? layout.columnMeasurePosition ?? columnFields.length : undefined;
  const labelOnlyMeasure = !rowFields.length && !valuesOnRows && measures.length === 1 && columnFields.length > 0;
  const rowTotals = layout.rowTotals ?? layout.totals;
  const columnTotals = rowFields.length > 0 && (layout.columnTotals ?? layout.totals);
  const headerRows = 1 + columnFields.length + Number(valueColumns > 1);
  const showRowTotal = rowTotals && columnFields.length > 0;
  const calculations = compilePivotCalculations(layout.calculatedFields ?? [], header);
  const measurePlans = measures.map<MeasurePlan>(({ field, aggregate }) => {
    const calculation = calculations[field - header.length];
    return { fields: calculation?.sourceFields ?? [field], aggregate, calculation };
  });
  const valueFields = [...new Set(measurePlans.flatMap(measure => measure.fields))];
  const measureIndexes = measurePlans.map(measure => measure.fields.map(field => valueFields.indexOf(field)));
  const subtotalFunctions = [...(layout.rowSubtotals ?? []), ...(layout.columnSubtotals ?? [])].flatMap(subtotal => subtotal.functions ?? []);
  const valueFunctions = valueFields.map(field => [...subtotalFunctions, ...measurePlans.filter(measure => measure.fields.includes(field)).map(measure => measure.aggregate)]);
  const newAccumulators = () => valueFunctions.map(empty);
  const grand = newAccumulators();
  const columns = new Map<string, AxisGroup>();
  const groups = new Map<string, RowGroup>();
  const rowOrder = new Map<string, number>();
  const columnOrder = new Map<string, number>();
  const hiddenRows = hiddenPivotItems(layout.rowField, layout.hiddenRows, layout.hiddenRowItems);
  const hiddenColumns = hiddenPivotItems(layout.columnField, layout.hiddenColumns, layout.hiddenColumnItems);
  const hidden = [...hiddenRows, ...hiddenColumns, ...hiddenPivotItems(null, undefined, layout.hiddenSourceItems)];
  const pages = (layout.reportFilters ?? []).map(filter => ({ field: filter.field, includes: selectedPivotItems(filter) }));
  const labels = (layout.labelFilters ?? []).map(filter => ({ field: filter.field, includes: selectedPivotLabel(filter) }));
  const dates = (layout.dateFilters ?? []).map(filter => ({ field: filter.field, includes: selectedPivotDate(filter, dateSystem, today) }));
  const dateFormats = new Map(source?.dateFormats);
  for (const { field } of dates) dateFormats.set(field, pivotCalendarFormat);
  const visible = (row: Scalar[]) => !row.every(value => value === null || value === '')
    && !labels.some(rule => !rule.includes(row[rule.field]))
    && !dates.some(rule => !rule.includes(row[rule.field]))
    && !pages.some(page => !page.includes(pivotCategory(row[page.field])))
    && !hidden.some(([field, items]) => items.has(pivotCategory(row[field])));
  const checkSize = (rows: number, columns: number) => {
    const width = rowFields.length + Number(valuesOnRows || labelOnlyMeasure) + (columns + Number(showRowTotal)) * valueColumns;
    const height = (rows + Number(columnTotals)) * valueRows + headerRows;
    if (width * height > 250_000) throw new Error('This layout creates more than 250,000 pivot cells. Choose fields with fewer distinct values.');
  };
  const valueFilters = layout.valueFilters ?? [];
  let input = projected;
  if (valueFilters.length) {
    input = projected.slice(1).filter(visible);
    for (const rule of valueFilters) {
      const axis = rowFields.includes(rule.field) ? rowFields : columnFields;
      input = filterPivotValues(input, rule, axis, measurePlans[rule.measure], errors);
    }
  }
  for (let index = valueFilters.length ? 0 : 1; index < input.length; index++) {
    const row = input[index];
    if (!valueFilters.length && !visible(row)) continue;
    for (const { field } of dates) {
      const value = row[field];
      if (isPivotDateSerial(value) && !Number.isInteger(value)) dateFormats.set(field, pivotTimestampFormat);
    }
    const rowPath = rowFields.map(field => pivotCategory(row[field]));
    const columnPath = columnFields.map(field => pivotCategory(row[field]));
    const rowKey = JSON.stringify(rowPath);
    const columnKey = JSON.stringify(columnPath);
    let group = groups.get(rowKey);
    let column = columns.get(columnKey);
    if (!group || !column) checkSize(groups.size + Number(!group), columns.size + Number(!column));
    if (!group) {
      group = { ...axisGroup(rowPath, rowOrder, newAccumulators()), cells: new Map() };
      groups.set(rowKey, group);
    }
    let cell = group.cells.get(columnKey);
    if (!cell) {
      cell = newAccumulators();
      group.cells.set(columnKey, cell);
    }
    if (!column) {
      column = axisGroup(columnPath, columnOrder, newAccumulators());
      columns.set(columnKey, column);
    }
    const sourceErrors = errors?.get(row);
    for (const [offset, field] of valueFields.entries()) {
      const value = row[field] ?? null;
      const code = sourceErrors?.get(field);
      const error = code ? { code, order: index } : undefined;
      accumulate(cell[offset], value, error);
      accumulate(column.totals[offset], value, error);
      accumulate(group.totals[offset], value, error);
      accumulate(grand[offset], value, error);
    }
  }

  const sorts = layout.measureSorts ?? [];
  const rowSorts = sorts.filter(({ field }) => rowFields.includes(field));
  const columnSorts = sorts.filter(({ field }) => columnFields.includes(field));
  const itemOrder = new Map(layout.axisItemOrder?.map(({ field, items }) => [field, new Map(items.map((item, index) => [item, index]))]));
  dateGroupPlans.forEach(({ items }, group) => {
    const field = header.length + group;
    if (!itemOrder.has(field)) itemOrder.set(field, new Map(items.map((item, index) => [item, index])));
  });
  const rowSavedOrder = rowFields.some(field => itemOrder.has(field));
  const columnSavedOrder = columnFields.some(field => itemOrder.has(field));
  if (rowSavedOrder) restoreItemOrder(groups, rowFields, rowOrder, itemOrder);
  if (columnSavedOrder) restoreItemOrder(columns, columnFields, columnOrder, itemOrder);
  if (rowSorts.length) orderByMeasure(groups, rowFields, rowOrder, rowSorts, measurePlans, measureIndexes);
  if (columnSorts.length) orderByMeasure(columns, columnFields, columnOrder, columnSorts, measurePlans, measureIndexes);
  if (rowSavedOrder || rowSorts.length) updateGroupOrder(groups, rowOrder);
  if (columnSavedOrder || columnSorts.length) updateGroupOrder(columns, columnOrder);
  const rowRollups = layout.rowSubtotals?.length ? subtotalGroups(groups, rowFields, layout.rowSubtotals, (path, position, aggregate, order) => {
    checkSize(groups.size + 1, columns.size);
    return { ...axisGroup(path, rowOrder, newAccumulators(), position, aggregate, order), cells: new Map() };
  }, itemOrder.get(rowFields.at(-1)!)) : undefined;
  const columnRollups = layout.columnSubtotals?.length ? subtotalGroups(columns, columnFields, layout.columnSubtotals, (path, position, aggregate, order) => {
    checkSize(groups.size, columns.size + 1);
    return axisGroup(path, columnOrder, newAccumulators(), position, aggregate, order);
  }, itemOrder.get(columnFields.at(-1)!)) : undefined;
  if (rowRollups || columnRollups) {
    const mergeCell = (group: RowGroup, key: string, source: Accumulator[]) => {
      let cell = group.cells.get(key);
      if (!cell) {
        cell = newAccumulators();
        group.cells.set(key, cell);
      }
      mergeAccumulators(cell, source);
    };
    for (const key of rowRollups?.keys() ?? groups.keys()) {
      const row = groups.get(key)!;
      const ancestors = rowRollups?.get(key)?.map(prefix => groups.get(prefix)!) ?? [];
      for (const [column, cell] of [...row.cells]) {
        for (const subtotal of columnRollups?.get(column) ?? []) mergeCell(row, subtotal, cell);
        for (const ancestor of ancestors) {
          mergeCell(ancestor, column, cell);
          for (const subtotal of columnRollups?.get(column) ?? []) mergeCell(ancestor, subtotal, cell);
        }
      }
    }
  }

  const orderedColumns = [...columns.entries()];
  if (columnFields.length > 1 || columnSavedOrder || columnSorts.length || columnRollups) orderedColumns.sort((a, b) => comparePaths(a[1], b[1]));
  if (!columnFields.length && !orderedColumns.length) orderedColumns.push(['[]', axisGroup([], columnOrder, [])]);
  const columnItems = axisMeasureItems(orderedColumns.map<ColumnGroup>(([key, group]) => ({ ...group, key })), columnMeasurePosition, measures.length);
  const measureNames = pivotMeasureNames(measures, [...header, ...(layout.calculatedFields ?? []).map(field => field.name)]);
  const axisCaption = (field: number, value: Scalar) => {
    const format = dateFormats.get(field);
    return typeof value === 'number' && format ? numfmt.format(format, value, { dateSystem, throws: false }) : label(value);
  };
  const columnHeading = ({ group, measure }: (typeof columnItems)[number]) => {
    const { values: path, subtotal, subtotalAggregate, innerSubtotalOrder } = group;
    if (!path.length && valuesOnRows) return 'Result';
    const first = innerSubtotalOrder !== undefined ? path.length - 1 : 0;
    const labels = path.slice(first).map((value, level) => axisCaption(columnFields[level + first], value));
    if (subtotal) labels[labels.length - 1] = pivotSubtotalCaption(labels.at(-1) ?? null, subtotalAggregate);
    if (measure !== undefined) return insertAxisItem(labels, Math.max(0, columnMeasurePosition! - first), measureNames[measure]).join(' / ');
    if (!path.length) return measureNames[0];
    return labels.length === 1 ? labels[0] : labels.join(' / ');
  };
  const rowHeadings = labelOnlyMeasure ? ['Values']
    : insertAxisItem(rowFields.map(index => projected[0][index] || 'Group'), rowMeasurePosition, 'Values');
  const columnTotalHeadings = valueColumns > 1 ? measureNames.map(name => `Grand total / ${name}`) : ['Grand total'];
  const output: Scalar[][] = [[...rowHeadings, ...columnItems.map(columnHeading), ...(showRowTotal ? columnTotalHeadings : [])]];
  const ordered = [...groups.values()];
  if (rowFields.length > 1 || rowSavedOrder || rowSorts.length || rowRollups) ordered.sort(comparePaths);
  const rowAncestors = pivotAncestorTotals(groups, newAccumulators,
    (_key, group, columnKey: string | undefined) => columnKey === undefined ? group.totals : group.cells.get(columnKey));
  const columnAncestors = pivotAncestorTotals(columns, newAccumulators,
    (key, group, row: RowGroup | undefined) => row ? row.cells.get(key) : group.totals);
  const errorsInOtherSummaries = measurePlans.some((plan, index) =>
    !countsValues(plan.aggregate) && measureIndexes[index].some(offset => grand[offset].firstError));
  const renderValues = (row: RowGroup | undefined, col: ColumnGroup | undefined, measure?: number) => {
    const rowTotals = row?.totals ?? grand;
    const colTotals = col?.totals ?? grand;
    const cell = row ? col ? row.cells.get(col.key) : row.totals : colTotals;
    const showCountErrors = errorsInOtherSummaries && (!row || !col || Boolean(row.subtotal || col.subtotal));
    const render = (index: number) => {
      const { display, baseField } = measures[index];
      const plan = measurePlans[index];
      const subtotal = row?.subtotalAggregate ?? col?.subtotalAggregate;
      const read = (accumulators: Accumulator[] | undefined) => accumulators ? readMeasure(plan, accumulators, measureIndexes[index], subtotal, showCountErrors) : null;
      const value = read(cell);
      if (isPivotParentDisplay(display)) {
        const rowBase = baseField === undefined ? -1 : rowFields.indexOf(baseField);
        const columnBase = baseField === undefined ? -1 : columnFields.indexOf(baseField);
        if (display === 'percentOfParent' && rowBase < 0 && columnBase < 0) return '#N/A';
        const alongRows = display === 'percentOfParentRow' || rowBase >= 0;
        const group = alongRows ? row : col;
        const level = (alongRows ? rowBase : columnBase) + 1;
        if (display === 'percentOfParent' && (!group || group.values.length < level
          || group.innerSubtotalOrder !== undefined && group.values.length !== level)) return null;
        const depth = display === 'percentOfParent' ? level : (group?.values.length ?? 0) - 1;
        let parent = cell;
        if (group && depth < group.values.length) {
          if (depth <= 0 || group.innerSubtotalOrder !== undefined) parent = alongRows ? colTotals : rowTotals;
          else parent = alongRows ? rowAncestors(group.values, depth, col?.key) : columnAncestors(group.values, depth, row);
        }
        const denominator = read(parent);
        if (isPivotResultError(value)) return value;
        if (isPivotResultError(denominator)) return denominator;
        if (typeof denominator !== 'number') return null;
        if (denominator === 0) return '#DIV/0!';
        const percent = Number(value) / denominator;
        return Number.isFinite(percent) ? percent : '#NUM!';
      }
      if (!display || isPivotSeriesDisplay(display) || typeof value !== 'number') return value;
      if (display === 'index') {
        const rowTotal = read(rowTotals);
        const columnTotal = read(colTotals);
        const grandTotal = read(grand);
        if (typeof rowTotal !== 'number' || typeof columnTotal !== 'number' || typeof grandTotal !== 'number') {
          return [rowTotal, columnTotal, grandTotal].find(total => typeof total === 'string') ?? '#DIV/0!';
        }
        if (rowTotal === 0 || columnTotal === 0) return '#DIV/0!';
        const weight = (value * grandTotal) / (rowTotal * columnTotal);
        return Number.isFinite(weight) ? weight : '#NUM!';
      }
      const from = display === 'percentOfTotal' ? grand : display === 'percentOfRow' ? rowTotals : colTotals;
      const denominator = read(from);
      if (isPivotResultError(denominator)) return denominator;
      return typeof denominator === 'number' && denominator !== 0 ? value / denominator : '#DIV/0!';
    };
    return measure === undefined ? measures.map((_, index) => render(index)) : [render(measure)];
  };
  const rowItems = axisMeasureItems(ordered, rowMeasurePosition, measures.length);
  for (const { group, measure } of rowItems) {
    const labels: Scalar[] = group.innerSubtotalOrder !== undefined ? [...group.values] : group.values.map(label);
    if (group.subtotal) {
      const level = labels.length - 1;
      labels[level] = pivotSubtotalCaption(axisCaption(rowFields[level], group.values[level]), group.subtotalAggregate);
    }
    labels.push(...Array<null>(rowFields.length - labels.length).fill(null));
    const headings = labelOnlyMeasure ? [measureNames[0]] : insertAxisItem(labels, rowMeasurePosition, measureNames[measure ?? 0]);
    output.push([...headings, ...columnItems.flatMap(column => renderValues(group, column.group, measure ?? column.measure)),
      ...(showRowTotal ? renderValues(group, undefined, measure) : [])]);
  }
  if (columnTotals) {
    const labels: Scalar[] = ['Grand total', ...Array<null>(rowFields.length - 1).fill(null)];
    const grandMeasures = valuesOnRows ? measures.map((_, index) => index) : [undefined];
    for (const measure of grandMeasures) {
      const headings = insertAxisItem(labels, rowMeasurePosition, measureNames[measure ?? 0]);
      output.push([...headings, ...columnItems.flatMap(column => renderValues(undefined, column.group, measure ?? column.measure)),
        ...(showRowTotal ? renderValues(undefined, undefined, measure) : [])]);
    }
  }
  const baseMeasures = measures.flatMap(({ display, baseField, baseItem }, index) =>
    isPivotSeriesDisplay(display) ? [{ display, baseField: baseField!, baseItem, index }] : []);
  const rowsByMeasure: number[][] = [];
  const columnsByMeasure: number[][] = [];
  if (baseMeasures.length) {
    for (const [row, item] of rowItems.entries()) (rowsByMeasure[item.measure ?? 0] ??= []).push(row + 1);
    if (columnTotals) {
      for (let index = 0; index < valueRows; index++) (rowsByMeasure[index] ??= []).push(rowItems.length + index + 1);
    }
    for (const [column, item] of columnItems.entries()) (columnsByMeasure[item.measure ?? 0] ??= []).push(rowHeadings.length + column);
    if (showRowTotal) {
      for (let index = 0; index < valueColumns; index++) (columnsByMeasure[index] ??= []).push(rowHeadings.length + columnItems.length + index);
    }
  }
  for (const { display, baseField, baseItem, index } of baseMeasures) {
    const rowPositions = rowsByMeasure[valuesOnRows ? index : 0] ?? [];
    const columnPositions = columnsByMeasure[valuesOnRows ? 0 : index] ?? [];

    const rowLevel = rowFields.indexOf(baseField);
    const columnLevel = columnFields.indexOf(baseField);
    if (rowLevel < 0 && columnLevel < 0) {
      for (const row of rowPositions) for (const column of columnPositions) output[row][column] = '#N/A';
      continue;
    }

    const alongRows = rowLevel >= 0;
    const level = alongRows ? rowLevel : columnLevel;
    const positions = alongRows ? rowPositions : columnPositions;
    type AxisItems = { indexes: Map<Scalar, number>; order: Scalar[] };
    const axes = new Map<string, AxisItems>();
    const series = new Map<string, { axis: AxisItems; members: { item: Scalar; position: number }[] }>();
    const excluded: number[] = [];
    for (const position of positions) {
      const group = alongRows ? rowItems[position - 1]?.group : columnItems[position - rowHeadings.length]?.group;
      if (!group || level >= group.values.length || group.innerSubtotalOrder !== undefined && level !== group.values.length - 1) {
        excluded.push(position);
        continue;
      }
      // Hold every other axis field and subtotal function constant while the base field changes.
      const path = group.values;
      const scope = JSON.stringify([group.subtotal, group.subtotalAggregate, group.innerSubtotalOrder !== undefined,
        path.length, path.slice(0, level)]);
      const item = path[level];
      let axis = axes.get(scope);
      if (!axis) {
        axis = { indexes: new Map(), order: [] };
        axes.set(scope, axis);
      }
      if (!axis.indexes.has(item)) {
        axis.indexes.set(item, axis.order.length);
        axis.order.push(item);
      }
      const key = JSON.stringify([scope, path.slice(level + 1)]);
      let groupSeries = series.get(key);
      if (!groupSeries) {
        groupSeries = { axis, members: [] };
        series.set(key, groupSeries);
      }
      groupSeries.members.push({ item, position });
    }
    for (const other of alongRows ? columnPositions : rowPositions) {
      const set = (position: number, value: Scalar) => { output[alongRows ? position : other][alongRows ? other : position] = value; };
      for (const position of excluded) set(position, null);
      const at = (position: number) => output[alongRows ? position : other][alongRows ? other : position];
      for (const { axis, members } of series.values()) {
        if (!isPivotComparisonDisplay(display)) {
          showPivotBaseValues(members.map(({ position }) => at(position)), display).forEach((value, index) => set(members[index].position, value));
          continue;
        }
        const values = new Map(members.map(({ item, position }) => [item, at(position)]));
        const fixed = typeof baseItem === 'object';
        for (const { item, position } of members) {
          const baseIndex = fixed ? axis.indexes.get(baseItem.value) : axis.indexes.get(item)! + (baseItem === 'previous' ? -1 : 1);
          if (baseIndex === undefined) set(position, '#N/A');
          else if (baseIndex < 0 || baseIndex >= axis.order.length || display !== 'percent' && item === axis.order[baseIndex]) set(position, null);
          else set(position, comparePivotBaseValue(values.get(item)!, values.get(axis.order[baseIndex]) ?? null, display));
        }
      }
    }
  }
  if (layout.errorCaption !== undefined) {
    for (const row of output.slice(1)) for (let column = rowHeadings.length; column < row.length; column++) {
      if (isPivotResultError(row[column])) row[column] = layout.errorCaption || null;
    }
  }
  const measureAt = (row: number, column: number): PivotMeasure | undefined => {
    const dataColumn = column - rowHeadings.length;
    if (row <= 0 || dataColumn < 0) return undefined;
    const measure = valuesOnRows ? rowItems[row - 1]?.measure ?? row - rowItems.length - 1
      : dataColumn < columnItems.length ? columnItems[dataColumn].measure ?? 0 : dataColumn - columnItems.length;
    return measures[measure];
  };
  const numberFormat = (row: number, column: number) => {
    if (row > 0 && column < rowHeadings.length && typeof output[row]?.[column] === 'number') {
      const level = column - Number(rowMeasurePosition !== undefined && column > rowMeasurePosition);
      return dateFormats.get(rowFields[level]);
    }
    const measure = measureAt(row, column);
    return measure?.percentFormat ?? pivotDisplayNumberFormat(measure?.display);
  };
  return {
    output, rowHeadings, rowItems: rowItems.map(({ group, measure }) => ({
      path: group.values, measure, subtotal: group.subtotal, subtotalAggregate: group.subtotalAggregate, innerSubtotal: group.innerSubtotalOrder !== undefined,
    })),
    columnItems: columnItems.map(({ group, measure }) => ({
      path: group.values, measure, subtotal: group.subtotal, subtotalAggregate: group.subtotalAggregate, innerSubtotal: group.innerSubtotalOrder !== undefined,
    })),
    measures, measureNames, rowMeasurePosition, columnMeasurePosition, labelOnlyMeasure, headerRows, rowTotals: showRowTotal, columnTotals, numberFormat, measureAt,
    axisCaption, dateFormats, dateGroupPlans,
  };
}
