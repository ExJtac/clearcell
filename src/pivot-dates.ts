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

export type PivotDateOperator = keyof typeof pivotDateOperators;
export type PivotDateFilter = {
  field: number;
  operator: PivotDateOperator;
  value: number;
  end?: number;
  wholeDay: boolean;
  excludeStart?: true;
};

export const pivotCalendarFormat = 'yyyy-mm-dd';
export const pivotTimestampFormat = `${pivotCalendarFormat} hh:mm:ss.000`;
export const isPivotDateOperator = (value: unknown): value is PivotDateOperator =>
  typeof value === 'string' && Object.hasOwn(pivotDateOperators, value);
export const isPivotDateRange = (operator: PivotDateOperator) => operator === 'dateBetween' || operator === 'dateNotBetween';
export const isPivotDateSerial = (value: unknown): value is number =>
  typeof value === 'number' && value >= 0 && value < 2_958_466;

function dateKey(value: number, wholeDay: boolean) {
  return wholeDay ? Math.floor(value) : Math.round(value * 86_400_000);
}

export function validPivotDateCondition({ operator, value, end, wholeDay, excludeStart }: Record<string, unknown>) {
  return isPivotDateOperator(operator) && typeof wholeDay === 'boolean' && isPivotDateSerial(value)
    && (excludeStart === undefined || operator === 'dateBetween' && excludeStart === true)
    && (isPivotDateRange(operator)
      ? isPivotDateSerial(end) && dateKey(value, wholeDay) <= dateKey(end, wholeDay)
      : end === undefined);
}

export function selectedPivotDate({ operator, value, end, wholeDay, excludeStart }: PivotDateFilter) {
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
