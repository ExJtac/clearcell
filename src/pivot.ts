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
export type PivotLayout = {
  rowField: number;
  additionalRowFields?: number[];
  columnField: number | null;
  valueField: number;
  aggregate: Aggregate;
  totals: boolean;
  rowTotals?: boolean;
  columnTotals?: boolean;
  hiddenRows?: Scalar[];
  hiddenRowItems?: { field: number; items: Scalar[] }[];
  hiddenColumns?: Scalar[];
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

export function isPivotLayout(value: Record<string, unknown>, width: number): boolean {
  const field = (index: unknown) => typeof index === 'number' && Number.isSafeInteger(index) && index >= 0 && index < width;
  const scalar = (item: unknown) => item === null || typeof item === 'string' || typeof item === 'boolean'
    || typeof item === 'number' && Number.isFinite(item);
  const filters = (items: unknown) => items === undefined || Array.isArray(items) && items.every(scalar);
  const record = (item: unknown): item is Record<string, unknown> => item !== null && typeof item === 'object' && !Array.isArray(item);
  const extra = value.additionalRowFields ?? [];
  if (!Array.isArray(extra) || !extra.every(field) || extra.includes(value.columnField)) return false;
  const rowFields = new Set([value.rowField, ...extra]);
  if (rowFields.size !== extra.length + 1) return false;
  const hiddenItems = value.hiddenRowItems;
  const itemFields = new Set<unknown>();
  if (hiddenItems !== undefined && (!Array.isArray(hiddenItems) || !hiddenItems.every(entry => {
    if (!record(entry) || !extra.includes(entry.field) || itemFields.has(entry.field) || !Array.isArray(entry.items) || !filters(entry.items)) {
      return false;
    }
    itemFields.add(entry.field);
    return true;
  }))) return false;
  const pages = value.reportFilters;
  const fields = new Set<unknown>();
  if (pages !== undefined && (!Array.isArray(pages) || !pages.every(page => {
    if (!record(page) || !field(page.field) || rowFields.has(page.field) || page.field === value.columnField || fields.has(page.field)) return false;
    fields.add(page.field);
    const selected = page.selection;
    return selected === undefined || record(selected) && (selected.mode === 'one' && scalar(selected.value)
      || selected.mode === 'many' && Array.isArray(selected.hidden) && selected.hidden.length > 0 && filters(selected.hidden));
  }))) return false;
  return field(value.rowField)
    && (value.columnField === null || field(value.columnField))
    && field(value.valueField)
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

export function summarizePivot(rows: readonly Scalar[][], layout: PivotLayout) {
  const header = rows[0];
  if (!header || !isPivotLayout(layout, header.length)) throw new Error('Choose valid pivot fields.');
  const { columnField, valueField, aggregate } = layout;
  const rowFields = pivotRowFields(layout);
  const rowTotals = layout.rowTotals ?? layout.totals;
  const columnTotals = layout.columnTotals ?? layout.totals;
  const columns = new Map<Scalar, Accumulator>();
  const groups = new Map<string, { values: Scalar[]; order: number[]; totals: Accumulator; cells: Map<Scalar, Accumulator> }>();
  const prefixOrder = new Map<string, number>();
  const grand = empty();
  const hiddenRows = new Map((layout.hiddenRowItems ?? []).map(entry => [entry.field, new Set(entry.items)]));
  if (layout.hiddenRows) hiddenRows.set(layout.rowField, new Set(layout.hiddenRows));
  const hiddenColumns = new Set(layout.hiddenColumns);
  const pages = (layout.reportFilters ?? []).map(filter => ({ field: filter.field, includes: selectedPivotItems(filter) }));
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    if (row.every(value => value === null || value === '')) continue;
    const path = rowFields.map(field => pivotCategory(row[field]));
    const rowKey = JSON.stringify(path);
    const columnKey = columnField === null ? null : pivotCategory(row[columnField]);
    if (rowFields.some((field, index) => hiddenRows.get(field)?.has(path[index])) || hiddenColumns.has(columnKey)
      || pages.some(page => !page.includes(pivotCategory(row[page.field])))) continue;
    const value = row[valueField] ?? null;

    let group = groups.get(rowKey);
    if (!group) {
      const order = rowFields.length === 1 ? [] : path.map((_, level) => {
        const prefix = JSON.stringify(path.slice(0, level + 1));
        if (!prefixOrder.has(prefix)) prefixOrder.set(prefix, prefixOrder.size);
        return prefixOrder.get(prefix)!;
      });
      group = { values: path, order, totals: empty(), cells: new Map() };
      groups.set(rowKey, group);
    }
    let cell = group.cells.get(columnKey);
    if (!cell) {
      cell = empty();
      group.cells.set(columnKey, cell);
    }
    let column = columns.get(columnKey);
    if (!column) {
      column = empty();
      columns.set(columnKey, column);
    }
    accumulate(cell, value);
    accumulate(column, value);
    accumulate(group.totals, value);
    accumulate(grand, value);
  }

  const keys = columnField === null ? [null] : [...columns.keys()];
  const showRowTotal = rowTotals && columnField !== null;
  const width = keys.length + rowFields.length + Number(showRowTotal);
  if (width * (groups.size + 1 + Number(columnTotals)) > 250_000) {
    throw new Error('This layout creates more than 250,000 pivot cells. Choose fields with fewer distinct values.');
  }
  const measure = `${aggregates[aggregate]} of ${header[valueField] || 'Value'}`;
  const output: Scalar[][] = [[...rowFields.map(index => header[index] || 'Group'), ...(
    columnField === null ? [measure] : keys.map(label)
  ), ...(showRowTotal ? ['Grand total'] : [])]];
  const ordered = [...groups.values()];
  if (rowFields.length > 1) ordered.sort((a, b) => {
    for (const [level, rank] of a.order.entries()) if (rank !== b.order[level]) return rank - b.order[level];
    return 0;
  });
  for (const group of ordered) {
    output.push([...group.values.map(label), ...keys.map(column => result(group.cells.get(column), aggregate)),
      ...(showRowTotal ? [result(group.totals, aggregate)] : [])]);
  }
  if (columnTotals) {
    output.push(['Grand total', ...Array<Scalar>(rowFields.length - 1).fill(null), ...keys.map(column => result(columns.get(column), aggregate)),
      ...(showRowTotal ? [result(grand, aggregate)] : [])]);
  }
  return { output, rowPaths: ordered.map(group => group.values), columnKeys: keys, rowTotals: showRowTotal, columnTotals };
}
