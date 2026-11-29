import type { IRange } from '@univerjs/core';
import type { Scalar } from './analytics';

export const aggregates = {
  sum: 'Sum',
  count: 'Count nonempty',
  average: 'Average',
  min: 'Minimum',
  max: 'Maximum',
} as const;
export type Aggregate = keyof typeof aggregates;
export type PivotReportFilter = {
  field: number;
  selection?: { mode: 'one'; value: Scalar } | { mode: 'many'; hidden: Scalar[] };
};
type HiddenItems = { field: number; items: Scalar[] };
export type PivotLayout = {
  rowField: number;
  additionalRowFields?: number[];
  columnField: number | null;
  additionalColumnFields?: number[];
  valueField: number;
  aggregate: Aggregate;
  totals: boolean;
  rowTotals?: boolean;
  columnTotals?: boolean;
  hiddenRows?: Scalar[];
  hiddenRowItems?: HiddenItems[];
  hiddenColumns?: Scalar[];
  hiddenColumnItems?: HiddenItems[];
  reportFilters?: PivotReportFilter[];
};
export type PivotSpec = PivotLayout & {
  id: string;
  title: string;
  sheetId: string;
  range: IRange;
  destination?: { sheetId: string; range: IRange; filterRange?: IRange };
};

type Accumulator = {
  count: number;
  numbers: number;
  sum: number;
  min: number;
  max: number;
};

const empty = (): Accumulator => ({
  count: 0,
  numbers: 0,
  sum: 0,
  min: Infinity,
  max: -Infinity,
});

function accumulate(acc: Accumulator, value: Scalar) {
  if (value !== null && value !== '') acc.count++;
  if (typeof value !== 'number' || !Number.isFinite(value)) return;
  acc.numbers++;
  acc.sum += value;
  acc.min = Math.min(acc.min, value);
  acc.max = Math.max(acc.max, value);
}

function result(acc: Accumulator | undefined, aggregate: Aggregate): Scalar {
  if (!acc) return null;
  if (aggregate === 'count' || aggregate === 'sum') return acc[aggregate];
  if (!acc.numbers) return null;
  if (aggregate === 'average') return acc.sum / acc.numbers;
  return acc[aggregate];
}

export const pivotCategory = (value: Scalar | undefined): Scalar => value === '' ? null : value ?? null;
const label = (value: Scalar): Exclude<Scalar, null> => value ?? '(blank)';
export const pivotRowFields = (layout: Pick<PivotLayout, 'rowField' | 'additionalRowFields'>) =>
  [layout.rowField, ...(layout.additionalRowFields ?? [])];
export const pivotColumnFields = (layout: Pick<PivotLayout, 'columnField' | 'additionalColumnFields'>) =>
  layout.columnField === null ? [] : [layout.columnField, ...(layout.additionalColumnFields ?? [])];

export function isPivotLayout(value: Record<string, unknown>, width: number): boolean {
  const field = (index: unknown) => typeof index === 'number' && Number.isSafeInteger(index) && index >= 0 && index < width;
  const scalar = (item: unknown) => item === null || typeof item === 'string' || typeof item === 'boolean'
    || typeof item === 'number' && Number.isFinite(item);
  const filters = (items: unknown) => items === undefined || Array.isArray(items) && items.every(scalar);
  const record = (item: unknown): item is Record<string, unknown> => item !== null && typeof item === 'object' && !Array.isArray(item);
  const rowExtras = value.additionalRowFields ?? [];
  const columnExtras = value.additionalColumnFields ?? [];
  if (!field(value.rowField) || value.columnField !== null && !field(value.columnField)
    || !Array.isArray(rowExtras) || !rowExtras.every(field) || !Array.isArray(columnExtras) || !columnExtras.every(field)
    || value.columnField === null && columnExtras.length) return false;
  const axisFields = [value.rowField, ...rowExtras, ...(value.columnField === null ? [] : [value.columnField]), ...columnExtras];
  const occupied = new Set(axisFields);
  if (occupied.size !== axisFields.length && !(value.rowField === value.columnField && !rowExtras.length && !columnExtras.length)) return false;
  const validHiddenItems = (entries: unknown, extras: unknown[]) => {
    if (entries === undefined) return true;
    const itemFields = new Set<unknown>();
    return Array.isArray(entries) && entries.every(entry => {
      if (!record(entry) || !extras.includes(entry.field) || itemFields.has(entry.field) || !Array.isArray(entry.items) || !filters(entry.items)) return false;
      itemFields.add(entry.field);
      return true;
    });
  };
  if (!validHiddenItems(value.hiddenRowItems, rowExtras) || !validHiddenItems(value.hiddenColumnItems, columnExtras)) return false;
  const pages = value.reportFilters;
  const fields = new Set<unknown>();
  if (pages !== undefined && (!Array.isArray(pages) || !pages.every(page => {
    if (!record(page) || !field(page.field) || occupied.has(page.field) || fields.has(page.field)) return false;
    fields.add(page.field);
    const selected = page.selection;
    return selected === undefined || record(selected) && (selected.mode === 'one' && scalar(selected.value)
      || selected.mode === 'many' && Array.isArray(selected.hidden) && selected.hidden.length > 0 && filters(selected.hidden));
  }))) return false;
  return field(value.valueField)
    && typeof value.aggregate === 'string'
    && Object.hasOwn(aggregates, value.aggregate)
    && typeof value.totals === 'boolean'
    && (value.rowTotals === undefined || typeof value.rowTotals === 'boolean')
    && (value.columnTotals === undefined || typeof value.columnTotals === 'boolean')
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
export function buildPivot(rows: readonly Scalar[][], layout: PivotLayout): Scalar[][] {
  return summarizePivot(rows, layout).output;
}

type AxisGroup = { values: Scalar[]; order: number[]; totals: Accumulator };

function axisGroup(values: Scalar[], prefixes: Map<string, number>): AxisGroup {
  const order = values.length < 2 ? [] : values.map((_, level) => {
    const prefix = JSON.stringify(values.slice(0, level + 1));
    if (!prefixes.has(prefix)) prefixes.set(prefix, prefixes.size);
    return prefixes.get(prefix)!;
  });
  return { values, order, totals: empty() };
}

function comparePaths(a: AxisGroup, b: AxisGroup) {
  for (const [level, rank] of a.order.entries()) if (rank !== b.order[level]) return rank - b.order[level];
  return 0;
}

export function hiddenPivotItems(primary: number | null, items?: Scalar[], extra: HiddenItems[] = []) {
  const hidden = new Map(extra.map(entry => [entry.field, new Set(entry.items)]));
  if (primary !== null && items) hidden.set(primary, new Set(items));
  return hidden;
}

export function summarizePivot(rows: readonly Scalar[][], layout: PivotLayout) {
  const header = rows[0];
  if (!header || !isPivotLayout(layout, header.length)) throw new Error('Choose valid pivot fields.');
  const { valueField, aggregate } = layout;
  const rowFields = pivotRowFields(layout);
  const columnFields = pivotColumnFields(layout);
  const rowTotals = layout.rowTotals ?? layout.totals;
  const columnTotals = layout.columnTotals ?? layout.totals;
  const columns = new Map<string, AxisGroup>();
  const groups = new Map<string, AxisGroup & { cells: Map<string, Accumulator> }>();
  const rowOrder = new Map<string, number>();
  const columnOrder = new Map<string, number>();
  const grand = empty();
  const hiddenRows = hiddenPivotItems(layout.rowField, layout.hiddenRows, layout.hiddenRowItems);
  const hiddenColumns = hiddenPivotItems(layout.columnField, layout.hiddenColumns, layout.hiddenColumnItems);
  const pages = (layout.reportFilters ?? []).map(filter => ({ field: filter.field, includes: selectedPivotItems(filter) }));
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    if (row.every(value => value === null || value === '')) continue;
    const rowPath = rowFields.map(field => pivotCategory(row[field]));
    const columnPath = columnFields.map(field => pivotCategory(row[field]));
    if (rowFields.some((field, index) => hiddenRows.get(field)?.has(rowPath[index]))
      || columnFields.some((field, index) => hiddenColumns.get(field)?.has(columnPath[index]))
      || pages.some(page => !page.includes(pivotCategory(row[page.field])))) continue;
    const rowKey = JSON.stringify(rowPath);
    const columnKey = JSON.stringify(columnPath);
    const value = row[valueField] ?? null;

    let group = groups.get(rowKey);
    if (!group) {
      group = { ...axisGroup(rowPath, rowOrder), cells: new Map() };
      groups.set(rowKey, group);
    }
    let cell = group.cells.get(columnKey);
    if (!cell) {
      cell = empty();
      group.cells.set(columnKey, cell);
    }
    let column = columns.get(columnKey);
    if (!column) {
      column = axisGroup(columnPath, columnOrder);
      columns.set(columnKey, column);
    }
    accumulate(cell, value);
    accumulate(column.totals, value);
    accumulate(group.totals, value);
    accumulate(grand, value);
  }

  const orderedColumns = [...columns.entries()];
  if (columnFields.length > 1) orderedColumns.sort((a, b) => comparePaths(a[1], b[1]));
  if (!columnFields.length && !orderedColumns.length) orderedColumns.push(['[]', axisGroup([], columnOrder)]);
  const columnPaths = orderedColumns.map(([, column]) => column.values);
  const showRowTotal = rowTotals && columnFields.length > 0;
  const width = orderedColumns.length + rowFields.length + Number(showRowTotal);
  if (width * (groups.size + 1 + Number(columnTotals)) > 250_000) {
    throw new Error('This layout creates more than 250,000 pivot cells. Choose fields with fewer distinct values.');
  }
  const measure = `${aggregates[aggregate]} of ${header[valueField] || 'Value'}`;
  const output: Scalar[][] = [[...rowFields.map(index => header[index] || 'Group'), ...(
    !columnFields.length ? [measure] : columnPaths.map(path => path.length === 1 ? label(path[0]) : path.map(label).join(' / '))
  ), ...(showRowTotal ? ['Grand total'] : [])]];
  const ordered = [...groups.values()];
  if (rowFields.length > 1) ordered.sort(comparePaths);
  for (const group of ordered) {
    output.push([...group.values.map(label), ...orderedColumns.map(([key]) => result(group.cells.get(key), aggregate)),
      ...(showRowTotal ? [result(group.totals, aggregate)] : [])]);
  }
  if (columnTotals) {
    output.push(['Grand total', ...Array<Scalar>(rowFields.length - 1).fill(null), ...orderedColumns.map(([key]) => result(columns.get(key)?.totals, aggregate)),
      ...(showRowTotal ? [result(grand, aggregate)] : [])]);
  }
  return { output, rowPaths: ordered.map(group => group.values), columnPaths, rowTotals: showRowTotal, columnTotals };
}
