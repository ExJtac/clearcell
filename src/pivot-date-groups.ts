import { DateSystem, excelSerialToDateTimeParts, numfmt } from '@univerjs/core';
import type { Scalar } from './analytics';
import { isPivotDateSerial } from './pivot-dates';

export const pivotDateGroupUnits = { years: 'Years', quarters: 'Quarters', months: 'Months' } as const;
export type PivotDateGroupUnit = keyof typeof pivotDateGroupUnits;
export type PivotDateGroup = {
  field: number;
  name: string;
  unit: PivotDateGroupUnit;
  range?: { start: number; end: number; fixedStart?: true; fixedEnd?: true; labels?: string[] };
};

const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const quarters = ['Qtr1', 'Qtr2', 'Qtr3', 'Qtr4'];
export const isPivotDateGroupUnit = (unit: unknown): unit is PivotDateGroupUnit =>
  typeof unit === 'string' && Object.hasOwn(pivotDateGroupUnits, unit);

export function pivotDateGroupName(label: string, taken: ReadonlySet<string>) {
  let name = label.slice(0, 255);
  for (let suffix = 2; taken.has(name.toLowerCase()); suffix++) {
    const tail = ` ${suffix}`;
    name = label.slice(0, 255 - tail.length) + tail;
  }
  return name;
}

function record(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

export function isPivotDateGroup(value: unknown, width: number): value is PivotDateGroup {
  if (!record(value) || typeof value.field !== 'number' || !Number.isSafeInteger(value.field) || value.field < 0 || value.field >= width
    || !isPivotDateGroupUnit(value.unit) || typeof value.name !== 'string' || !value.name.trim() || value.name.length > 255) return false;
  const { range } = value;
  return range === undefined || record(range) && isPivotDateSerial(range.start) && isPivotDateSerial(range.end) && range.start <= range.end
    && [range.fixedStart, range.fixedEnd].every(fixed => fixed === undefined || fixed === true)
    && (range.labels === undefined || Array.isArray(range.labels) && (value.unit === 'years' ? range.labels.length >= 3 && range.labels.length <= 10_002
       : range.labels.length === (value.unit === 'months' ? 14 : 6)) && new Set(range.labels).size === range.labels.length
      && range.labels.every(label => typeof label === 'string' && label.length > 0 && label.length <= 255));
}

export function preparePivotDateGroups(rows: readonly Scalar[][], groups: readonly PivotDateGroup[], dateSystem: DateSystem) {
  const bounds = new Map<number, { start: number; end: number; missing: boolean }>();
  const valid = (value: Scalar): value is number => isPivotDateSerial(value) && (dateSystem !== DateSystem.Date1904 || value < 2_957_004);
  const parts = (serial: number) => {
    const result = excelSerialToDateTimeParts(serial, { dateSystem });
    if (!result) throw new Error('The PivotTable date grouping has an invalid date boundary.');
    return result;
  };
  const date = (serial: number) => numfmt.format('m/d/yyyy', serial, { dateSystem, throws: false });
  return groups.map(({ field, unit, range }) => {
    let extent = bounds.get(field);
    if (!extent) {
      extent = { start: Infinity, end: -Infinity, missing: false };
      for (let index = 1; index < rows.length; index++) {
        const value = rows[index][field];
        if (valid(value)) {
          extent.start = Math.min(extent.start, value);
          extent.end = Math.max(extent.end, value);
        } else if (rows[index].some(value => value !== null && value !== '')) extent.missing = true;
      }
      bounds.set(field, extent);
    }
    const first = range?.fixedStart || extent.start === Infinity ? range?.start : extent.start;
    const last = range?.fixedEnd || extent.end === -Infinity ? range?.end : extent.end;
    if (first === undefined || last === undefined) throw new Error('A grouped PivotTable field needs at least one date.');
    // A fixed boundary can leave all refreshed source dates outside the selected range.
    const start = range?.fixedEnd ? Math.min(first, last) : first;
    const end = Math.max(start, last);
    const firstYear = parts(start).year;
    const yearCount = parts(end).year - firstYear + 1;
    const saved = range?.labels;
    const savedYear = range && parts(range.start).year;
    const before = range && saved && Math.floor(start) === Math.floor(range.start) ? saved[0] : `<${date(start)}`;
    const after = range && saved && Math.floor(end) === Math.floor(range.end) ? saved.at(-1)! : `>${date(end)}`;
    const periods = unit === 'years' ? Array.from({ length: Math.max(0, yearCount) }, (_, index) => {
      const year = firstYear + index;
      const savedIndex = savedYear === undefined ? -1 : year - savedYear + 1;
      return saved && savedIndex > 0 && savedIndex < saved.length - 1 ? saved[savedIndex] : String(year);
    }) : saved?.slice(1, -1) ?? (unit === 'months' ? months : quarters);
    const items: Scalar[] = [before, ...periods, after];
    if (extent.missing) items.push(null);
    return { start, end, items, category(value: Scalar) {
      if (!valid(value)) return null;
      if (value < start) return before;
      if (value > end) return after;
      const { year, month } = parts(value);
      if (unit === 'years') return periods[year - firstYear];
      return periods[unit === 'months' ? month - 1 : Math.floor((month - 1) / 3)];
    } };
  });
}

export function groupedPivotRows(rows: readonly Scalar[][], groups: readonly PivotDateGroup[], plans: ReturnType<typeof preparePivotDateGroups>) {
  if (!groups.length) return rows;
  return rows.map((row, index) => !index ? [...row, ...groups.map(group => group.name)]
    : [...row, ...groups.map(({ field }, group) => plans[group].category(row[field]))]);
}
