import { DateSystem, excelDateSerial, excelSerialToDateTimeParts, numfmt } from '@univerjs/core';
import type { Scalar } from './analytics';

export const pivotDateOperators = {
  dateEqual: 'Equals',
  dateNotEqual: 'Does not equal',
  dateOlderThan: 'Before',
  dateOlderThanOrEqual: 'On or before',
  dateNewerThan: 'After',
  dateNewerThanOrEqual: 'On or after',
  dateBetween: 'Between',
  dateNotBetween: 'Outside range',
} as const;

export const pivotDatePeriods = {
  yesterday: { label: 'Yesterday', unit: 'day', offset: -1 },
  today: { label: 'Today', unit: 'day', offset: 0 },
  tomorrow: { label: 'Tomorrow', unit: 'day', offset: 1 },
  lastWeek: { label: 'Last week', unit: 'week', offset: -1 },
  thisWeek: { label: 'This week', unit: 'week', offset: 0 },
  nextWeek: { label: 'Next week', unit: 'week', offset: 1 },
  lastMonth: { label: 'Last month', unit: 'month', offset: -1 },
  thisMonth: { label: 'This month', unit: 'month', offset: 0 },
  nextMonth: { label: 'Next month', unit: 'month', offset: 1 },
  lastQuarter: { label: 'Last quarter', unit: 'quarter', offset: -1 },
  thisQuarter: { label: 'This quarter', unit: 'quarter', offset: 0 },
  nextQuarter: { label: 'Next quarter', unit: 'quarter', offset: 1 },
  lastYear: { label: 'Last year', unit: 'year', offset: -1 },
  thisYear: { label: 'This year', unit: 'year', offset: 0 },
  nextYear: { label: 'Next year', unit: 'year', offset: 1 },
  yearToDate: { label: 'Year to date', unit: 'yearToDate' },
  Q1: { label: 'First quarter', unit: 'months', first: 1, last: 3 },
  Q2: { label: 'Second quarter', unit: 'months', first: 4, last: 6 },
  Q3: { label: 'Third quarter', unit: 'months', first: 7, last: 9 },
  Q4: { label: 'Fourth quarter', unit: 'months', first: 10, last: 12 },
  M1: { label: 'January', unit: 'months', first: 1, last: 1 },
  M2: { label: 'February', unit: 'months', first: 2, last: 2 },
  M3: { label: 'March', unit: 'months', first: 3, last: 3 },
  M4: { label: 'April', unit: 'months', first: 4, last: 4 },
  M5: { label: 'May', unit: 'months', first: 5, last: 5 },
  M6: { label: 'June', unit: 'months', first: 6, last: 6 },
  M7: { label: 'July', unit: 'months', first: 7, last: 7 },
  M8: { label: 'August', unit: 'months', first: 8, last: 8 },
  M9: { label: 'September', unit: 'months', first: 9, last: 9 },
  M10: { label: 'October', unit: 'months', first: 10, last: 10 },
  M11: { label: 'November', unit: 'months', first: 11, last: 11 },
  M12: { label: 'December', unit: 'months', first: 12, last: 12 },
} as const;

export type PivotDateOperator = keyof typeof pivotDateOperators;
export type PivotDatePeriod = keyof typeof pivotDatePeriods;
export type AbsolutePivotDateFilter = {
  field: number;
  operator: PivotDateOperator;
  value: number;
  end?: number;
  wholeDay: boolean;
  excludeStart?: true;
};
export type PivotDateFilter = AbsolutePivotDateFilter | { field: number; operator: PivotDatePeriod };

export function pivotDateFieldFormats(
  rows: readonly Scalar[][], formatAt: (row: number, column: number) => string | undefined, fields: Iterable<number> = rows[0]?.keys() ?? [],
) {
  const displayed = new Map<number, string>();
  const dateFields = new Set<number>();
  const calendarPatterns = new Map<string, boolean>();
  const isCalendar = (pattern: string) => {
    if (!calendarPatterns.has(pattern)) {
      const { year, month, day } = numfmt.getFormatDateInfo(pattern);
      calendarPatterns.set(pattern, Boolean(year || month || day));
    }
    return calendarPatterns.get(pattern);
  };
  for (const field of fields) {
    let firstPattern: string | undefined;
    let mixed = false;
    for (let row = 1; row < rows.length; row++) {
      const value = rows[row][field];
      if (typeof value !== 'number') continue;
      const pattern = formatAt(row, field);
      if (isPivotDateSerial(value) && pattern && isCalendar(pattern)) firstPattern ??= pattern;
      else mixed = true;
      if (mixed && firstPattern) break;
    }
    if (firstPattern) {
      dateFields.add(field);
      if (!mixed) displayed.set(field, firstPattern);
    }
  }
  return { displayed, dateFields };
}

export const pivotCalendarFormat = 'yyyy-mm-dd';
export const pivotTimestampFormat = `${pivotCalendarFormat} hh:mm:ss.000`;
export const isPivotDateOperator = (value: unknown): value is PivotDateOperator =>
  typeof value === 'string' && Object.hasOwn(pivotDateOperators, value);
export const isPivotDatePeriod = (value: unknown): value is PivotDatePeriod =>
  typeof value === 'string' && Object.hasOwn(pivotDatePeriods, value);
export const isPivotDateRange = (operator: PivotDateOperator) => operator === 'dateBetween' || operator === 'dateNotBetween';
export const isPivotDateSerial = (value: unknown): value is number =>
  typeof value === 'number' && value >= 0 && value < 2_958_466;

function dateKey(value: number, wholeDay: boolean) {
  return wholeDay ? Math.floor(value) : Math.round(value * 86_400_000);
}

export function validPivotDateCondition({ operator, value, end, wholeDay, excludeStart }: Record<string, unknown>) {
  if (isPivotDatePeriod(operator)) return value === undefined && end === undefined && wholeDay === undefined && excludeStart === undefined;
  return isPivotDateOperator(operator) && typeof wholeDay === 'boolean' && isPivotDateSerial(value)
    && (excludeStart === undefined || operator === 'dateBetween' && excludeStart === true)
    && (isPivotDateRange(operator)
      ? isPivotDateSerial(end) && dateKey(value, wholeDay) <= dateKey(end, wholeDay)
      : end === undefined);
}

function selectedPeriod(operator: PivotDatePeriod, dateSystem: DateSystem, today: Date) {
  const period = pivotDatePeriods[operator];
  if (period.unit === 'months') return (value: Scalar | undefined) => {
    const month = isPivotDateSerial(value) ? excelSerialToDateTimeParts(Math.floor(value), { dateSystem })?.month : undefined;
    return month !== undefined && month >= period.first && month <= period.last;
  };
  const year = today.getFullYear(), month = today.getMonth(), day = today.getDate();
  const serial = (year: number, month: number, day: number) => excelDateSerial(new Date(Date.UTC(year, month, day)), dateSystem);
  let start: number, until: number;
  switch (period.unit) {
    case 'day':
      start = serial(year, month, day + period.offset);
      until = serial(year, month, day + period.offset + 1);
      break;
    case 'week': {
      const sunday = day - today.getDay() + 7 * period.offset;
      start = serial(year, month, sunday);
      until = serial(year, month, sunday + 7);
      break;
    }
    case 'month':
      start = serial(year, month + period.offset, 1);
      until = serial(year, month + period.offset + 1, 1);
      break;
    case 'quarter': {
      const first = (Math.floor(month / 3) + period.offset) * 3;
      start = serial(year, first, 1);
      until = serial(year, first + 3, 1);
      break;
    }
    case 'year':
      start = serial(year + period.offset, 0, 1);
      until = serial(year + period.offset + 1, 0, 1);
      break;
    case 'yearToDate':
      start = serial(year, 0, 1);
      until = serial(year, month, day + 1);
      break;
  }
  return (value: Scalar | undefined) => isPivotDateSerial(value) && value >= start && value < until;
}

export function selectedPivotDate(filter: PivotDateFilter, dateSystem = DateSystem.Date1900, today = new Date()) {
  if (!('value' in filter)) return selectedPeriod(filter.operator, dateSystem, today);
  const { operator, value, end, wholeDay, excludeStart } = filter;
  const start = dateKey(value, wholeDay);
  const last = end === undefined ? start : dateKey(end, wholeDay);
  return (date: Scalar | undefined) => {
    if (!isPivotDateSerial(date)) return false;
    const key = dateKey(date, wholeDay);
    switch (operator) {
      case 'dateEqual': return key === start;
      case 'dateNotEqual': return key !== start;
      case 'dateOlderThan': return key < start;
      case 'dateOlderThanOrEqual': return key <= start;
      case 'dateNewerThan': return key > start;
      case 'dateNewerThanOrEqual': return key >= start;
      case 'dateBetween': return (excludeStart ? key > start : key >= start) && key <= last;
      case 'dateNotBetween': return key < start || key > last;
    }
  };
}
