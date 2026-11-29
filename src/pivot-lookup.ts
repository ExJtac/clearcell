import type { IRange } from '@univerjs/core';
import type { Scalar } from './analytics';

export type PivotLookupValue = Scalar | { date: number; label: string };
export type PivotLookupEntry = { values: PivotLookupValue[]; measure?: number };
export type PivotLookupAxis = { fields: string[]; entries: (PivotLookupEntry | null)[] };
export type PivotLookup = {
  dataRow: number;
  dataColumn: number;
  measures: { caption: string; source: string }[];
  rows: PivotLookupAxis;
  columns: PivotLookupAxis;
  filters?: { field: string; value: PivotLookupValue }[];
};

const key = (value: string) => value.trim().toLowerCase();
const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value);
const index = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
const item = (value: unknown) => value === null || typeof value === 'string' || typeof value === 'boolean'
  || typeof value === 'number' && Number.isFinite(value)
  || record(value) && typeof value.date === 'number' && Number.isFinite(value.date) && typeof value.label === 'string';

export function isPivotLookup(value: unknown, range: IRange): value is PivotLookup {
  if (!record(value) || !index(value.dataRow) || !index(value.dataColumn) || !Array.isArray(value.measures)
    || !value.measures.length || value.measures.length > 256 || !value.measures.every(measure => record(measure)
      && typeof measure.caption === 'string' && typeof measure.source === 'string')) return false;
  const measureLimit = value.measures.length;
  if (value.filters !== undefined && (!Array.isArray(value.filters)
    || !value.filters.every(filter => record(filter) && typeof filter.field === 'string' && item(filter.value)))) return false;
  const axis = (data: unknown, available: number) => {
    if (!record(data) || !Array.isArray(data.fields) || !data.fields.every(field => typeof field === 'string')
      || !Array.isArray(data.entries) || !data.entries.length || data.entries.length > available) return false;
    const fields = data.fields.length;
    return data.entries.every(entry => entry === null || record(entry) && Array.isArray(entry.values) && entry.values.length <= fields
      && entry.values.every(item) && (entry.measure === undefined || index(entry.measure) && entry.measure < measureLimit));
  };
  return axis(value.rows, range.endRow - range.startRow + 1 - value.dataRow)
    && axis(value.columns, range.endColumn - range.startColumn + 1 - value.dataColumn);
}

function sameItem(saved: PivotLookupValue, requested: Scalar) {
  if (saved && typeof saved === 'object') {
    return typeof requested === 'string' ? key(saved.label) === key(requested) : saved.date === requested;
  }
  if (typeof saved === 'string' && typeof requested === 'string') return key(saved) === key(requested);
  return saved === requested;
}

export function pivotLookupPosition(lookup: PivotLookup, range: IRange, caption: string, pairs: readonly [string, Scalar][]) {
  const value = key(caption);
  const namedMeasure = lookup.measures.findIndex(measure => key(measure.caption) === value);
  const measure = namedMeasure < 0 ? lookup.measures.findIndex(entry => key(entry.source) === value) : namedMeasure;
  if (measure < 0) return undefined;
  const rowFields = lookup.rows.fields.map(key);
  const columnFields = lookup.columns.fields.map(key);
  const needs = new Map(pairs.map(([field, item]) => [key(field), item]));
  if (needs.size !== pairs.length) return undefined;
  for (const [field, requested] of needs) {
    if (rowFields.includes(field) || columnFields.includes(field)) continue;
    const filter = lookup.filters?.find(filter => key(filter.field) === field);
    if (!filter || !sameItem(filter.value, requested)) return undefined;
  }
  const match = (axis: PivotLookupAxis, fields: string[]) => {
    const wanted = fields.flatMap((field, index) => needs.has(field) ? [{ index, value: needs.get(field)! }] : []);
    return axis.entries.findIndex(entry => entry && (entry.measure === undefined || entry.measure === measure) && entry.values.length === wanted.length
      && wanted.every(({ index, value }) => index < entry.values.length && sameItem(entry.values[index], value)));
  };
  const row = match(lookup.rows, rowFields);
  const column = match(lookup.columns, columnFields);
  if (row < 0 || column < 0) return undefined;
  const startRow = range.startRow + lookup.dataRow + row, startColumn = range.startColumn + lookup.dataColumn + column;
  return { startRow, endRow: startRow, startColumn, endColumn: startColumn };
}
