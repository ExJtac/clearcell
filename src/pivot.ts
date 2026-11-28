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
export type PivotLayout = {
  rowField: number;
  columnField: number | null;
  valueField: number;
  aggregate: Aggregate;
  totals: boolean;
};
export type PivotSpec = PivotLayout & {
  id: string;
  title: string;
  sheetId: string;
  range: IRange;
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

const category = (value: Scalar | undefined): Scalar => value === '' ? null : value ?? null;
const label = (value: Scalar): Exclude<Scalar, null> => value ?? '(blank)';

export function isPivotLayout(value: Record<string, unknown>, width: number): boolean {
  const field = (index: unknown) => typeof index === 'number' && Number.isSafeInteger(index) && index >= 0 && index < width;
  return field(value.rowField)
    && (value.columnField === null || field(value.columnField))
    && field(value.valueField)
    && typeof value.aggregate === 'string'
    && Object.hasOwn(aggregates, value.aggregate)
    && typeof value.totals === 'boolean';
}

/** Pivot totals aggregate source records, including for averages and extrema. */
export function buildPivot(rows: readonly Scalar[][], layout: PivotLayout): Scalar[][] {
  const header = rows[0];
  if (!header || !isPivotLayout(layout, header.length)) throw new Error('Choose valid pivot fields.');
  const { rowField, columnField, valueField, aggregate, totals } = layout;
  const columns = new Map<Scalar, Accumulator>();
  const groups = new Map<Scalar, { totals: Accumulator; cells: Map<Scalar, Accumulator> }>();
  const grand = empty();
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    if (row.every(value => value === null || value === '')) continue;
    const rowKey = category(row[rowField]);
    const columnKey = columnField === null ? null : category(row[columnField]);
    const value = row[valueField] ?? null;

    let group = groups.get(rowKey);
    if (!group) {
      group = { totals: empty(), cells: new Map() };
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
  const showRowTotal = totals && columnField !== null;
  const width = keys.length + 1 + Number(showRowTotal);
  if (width * (groups.size + 1 + Number(totals)) > 250_000) {
    throw new Error('This layout creates more than 250,000 pivot cells. Choose fields with fewer distinct values.');
  }
  const measure = `${aggregates[aggregate]} of ${header[valueField] || 'Value'}`;
  const output: Scalar[][] = [[header[rowField] || 'Group', ...(
    columnField === null ? [measure] : keys.map(label)
  ), ...(showRowTotal ? ['Grand total'] : [])]];
  for (const [key, group] of groups) {
    output.push([label(key), ...keys.map(column => result(group.cells.get(column), aggregate)),
      ...(showRowTotal ? [result(group.totals, aggregate)] : [])]);
  }
  if (totals) {
    output.push(['Grand total', ...keys.map(column => result(columns.get(column), aggregate)),
      ...(showRowTotal ? [result(grand, aggregate)] : [])]);
  }
  return output;
}
