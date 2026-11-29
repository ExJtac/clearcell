import { DateSystem, excelSerialToDateTimeParts, numfmt } from '@univerjs/core';
import type { Scalar } from './analytics';
import { isPivotDateSerial } from './pivot-dates';

export const pivotDateGroupUnits = { years: 'Years', quarters: 'Quarters', months: 'Months', days: 'Day intervals', hours: 'Hours' } as const;
export type PivotDateGroupUnit = keyof typeof pivotDateGroupUnits;
export type PivotDateGroup = {
  field: number;
  name: string;
  unit: PivotDateGroupUnit;
  interval?: number;
  range?: { start: number; end: number; fixedStart?: true; fixedEnd?: true; labels?: string[] };
};

const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const quarters = ['Qtr1', 'Qtr2', 'Qtr3', 'Qtr4'];
const hours = Array.from({ length: 24 }, (_, hour) => `${hour % 12 || 12} ${hour < 12 ? 'AM' : 'PM'}`);
const dayMilliseconds = 86_400_000;
const hourMilliseconds = 3_600_000;
const maxDateGroupItems = 250_000;
export const isPivotDateGroupUnit = (unit: unknown): unit is PivotDateGroupUnit =>
  typeof unit === 'string' && Object.hasOwn(pivotDateGroupUnits, unit);
export const isPivotDayInterval = (value: unknown): value is number =>
  typeof value === 'number' && Number.isInteger(value) && value >= 2 && value <= 32767;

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
    || !isPivotDateGroupUnit(value.unit) || typeof value.name !== 'string' || !value.name.trim() || value.name.length > 255
    || (value.unit === 'days' ? !isPivotDayInterval(value.interval) : value.interval !== undefined)) return false;
  const { range } = value;
  const labelCount = value.unit === 'months' ? 14 : value.unit === 'quarters' ? 6 : value.unit === 'hours' ? 26 : undefined;
  return range === undefined || record(range) && isPivotDateSerial(range.start) && isPivotDateSerial(range.end) && range.start <= range.end
    && [range.fixedStart, range.fixedEnd].every(fixed => fixed === undefined || fixed === true)
    && (range.labels === undefined || Array.isArray(range.labels) && (labelCount === undefined
      ? range.labels.length >= 3 && range.labels.length <= (value.unit === 'years' ? 10_002 : maxDateGroupItems + 2) : range.labels.length === labelCount)
      && new Set(range.labels).size === range.labels.length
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
  return groups.map(({ field, unit, range, interval }) => {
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
    let first = range?.fixedStart || extent.start === Infinity ? range?.start : extent.start;
    let last = range?.fixedEnd || extent.end === -Infinity ? range?.end : extent.end;
    if (first === undefined || last === undefined) throw new Error('A grouped PivotTable field needs at least one date.');
    // Keep the original day buckets when Excel retained cache items beyond the current records.
    if (unit === 'days' && range?.labels) {
      first = Math.min(first, range.start);
      last = Math.max(last, range.end);
    }
    if (unit === 'days') {
      first = Math.floor(first);
      last = Math.floor(last);
    }
    // A fixed boundary can leave all refreshed source dates outside the selected range.
    const start = range?.fixedEnd ? Math.min(first, last) : first;
    const end = Math.max(start, last);
    const saved = range?.labels;
    const before = range && saved && Math.floor(start) === Math.floor(range.start) ? saved[0] : `<${date(start)}`;
    const after = range && saved && Math.floor(end) === Math.floor(range.end) ? saved.at(-1)! : `>${date(end)}`;
    let periods: string[];
    let periodFor: (value: number) => number;
    if (unit === 'years') {
      const firstYear = parts(start).year;
      const savedYear = range && parts(range.start).year;
      periods = Array.from({ length: parts(end).year - firstYear + 1 }, (_, index) => {
        const year = firstYear + index;
        const savedIndex = savedYear === undefined ? -1 : year - savedYear + 1;
        return saved && savedIndex > 0 && savedIndex < saved.length - 1 ? saved[savedIndex] : String(year);
      });
      periodFor = value => parts(value).year - firstYear;
    } else if (unit === 'days') {
      if (!isPivotDayInterval(interval)) throw new Error('Enter a day interval between 2 and 32,767.');
      const firstDay = Math.floor(start);
      const lastDay = Math.floor(end);
      const count = Math.floor((lastDay - firstDay) / interval) + 1;
      if (count > maxDateGroupItems) throw new Error('Choose a larger day interval or a shorter range to create at most 250,000 date groups.');
      periods = range && saved?.length === count + 2 && firstDay === Math.floor(range.start) && lastDay === Math.floor(range.end)
        ? saved.slice(1, -1) : Array.from({ length: count }, (_, index) => {
          const from = firstDay + index * interval;
          return `${date(from)} - ${date(Math.min(from + interval - 1, lastDay))}`;
        });
      periodFor = value => Math.floor((Math.floor(value) - firstDay) / interval);
    } else if (unit === 'hours') {
      periods = saved?.slice(1, -1) ?? hours;
      periodFor = value => Math.floor((Math.round(value * dayMilliseconds) % dayMilliseconds) / hourMilliseconds);
    } else {
      periods = saved?.slice(1, -1) ?? (unit === 'months' ? months : quarters);
      periodFor = unit === 'months' ? value => parts(value).month - 1 : value => Math.floor((parts(value).month - 1) / 3);
    }
    const items: Scalar[] = [before, ...periods, after];
    const dateKey = unit === 'days' ? Math.floor : (value: number) => Math.round(value * dayMilliseconds);
    const firstKey = dateKey(start), lastKey = dateKey(end);
    if (extent.missing) items.push(null);
    return { start, end, items, category(value: Scalar) {
      if (!valid(value)) return null;
      const key = dateKey(value);
      if (key < firstKey) return before;
      if (key > lastKey) return after;
      return periods[periodFor(value)];
    } };
  });
}

export function groupedPivotRows(rows: readonly Scalar[][], groups: readonly PivotDateGroup[], plans: ReturnType<typeof preparePivotDateGroups>) {
  if (!groups.length) return rows;
  return rows.map((row, index) => !index ? [...row, ...groups.map(group => group.name)]
    : [...row, ...groups.map(({ field }, group) => plans[group].category(row[field]))]);
}
