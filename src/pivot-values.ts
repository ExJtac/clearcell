import type { Scalar } from './analytics';

export const pivotValueOperators = {
  valueEqual: 'Equals',
  valueNotEqual: 'Does not equal',
  valueGreaterThan: 'Greater than',
  valueGreaterThanOrEqual: 'Greater than or equal to',
  valueLessThan: 'Less than',
  valueLessThanOrEqual: 'Less than or equal to',
  valueBetween: 'Between',
  valueNotBetween: 'Not between',
  count: 'Top or bottom items',
  percent: 'Top or bottom percent of total',
  sum: 'Top or bottom cumulative sum',
} as const;
export type PivotValueOperator = keyof typeof pivotValueOperators;
export type PivotValueFilter = { field: number; measure: number; operator: PivotValueOperator; value: number; end?: number; bottom?: boolean };
export type PivotMeasureSort = { field: number; measure: number; direction: 'ascending' | 'descending' };
const pivotParentDisplays = {
  percentOfParentRow: '% of Parent row total',
  percentOfParentCol: '% of Parent column total',
  percentOfParent: '% of Parent total',
} as const;
const extendedPivotValueDisplays = {
  percentOfRunningTotal: '% Running total',
  rankAscending: 'Rank smallest to largest',
  rankDescending: 'Rank largest to smallest',
  ...pivotParentDisplays,
} as const;
const pivotComparisonDisplays = {
  percent: '% of selected item',
  difference: 'Difference from',
  percentDiff: '% difference from',
} as const;
export const pivotValueDisplays = {
  percentOfTotal: '% of Grand total',
  percentOfRow: '% of Row total',
  percentOfCol: '% of Column total',
  index: 'Index',
  runTotal: 'Running total',
  ...pivotComparisonDisplays,
  ...extendedPivotValueDisplays,
} as const;
export type PivotValueDisplay = keyof typeof pivotValueDisplays;
export type PivotComparisonDisplay = keyof typeof pivotComparisonDisplays;
export type PivotParentDisplay = keyof typeof pivotParentDisplays;
type PivotSeriesDisplay = 'runTotal' | 'percentOfRunningTotal' | 'rankAscending' | 'rankDescending' | PivotComparisonDisplay;
export type PivotBaseDisplay = PivotSeriesDisplay | 'percentOfParent';
export type PivotBaseItem = 'previous' | 'next' | { value: Scalar };
export const isPivotValueDisplay = (display: unknown): display is PivotValueDisplay =>
  typeof display === 'string' && Object.hasOwn(pivotValueDisplays, display);
export const isExtendedPivotValueDisplay = (display: unknown): display is keyof typeof extendedPivotValueDisplays =>
  typeof display === 'string' && Object.hasOwn(extendedPivotValueDisplays, display);
export const isPivotComparisonDisplay = (display: unknown): display is PivotComparisonDisplay =>
  typeof display === 'string' && Object.hasOwn(pivotComparisonDisplays, display);
export const isPivotParentDisplay = (display: unknown): display is PivotParentDisplay =>
  typeof display === 'string' && Object.hasOwn(pivotParentDisplays, display);
export const isPivotSeriesDisplay = (display: unknown): display is PivotSeriesDisplay =>
  display === 'runTotal' || display === 'percentOfRunningTotal' || display === 'rankAscending'
  || display === 'rankDescending' || isPivotComparisonDisplay(display);
export const hasPivotDisplayBaseField = (display: unknown): display is PivotBaseDisplay =>
  display === 'percentOfParent' || isPivotSeriesDisplay(display);
export const pivotPercentFormat = '0.00%';
export type PivotPercentFormat = '0%' | typeof pivotPercentFormat;
export const pivotIndexFormat = '#,##0.00';
export function pivotDisplayNumberFormat(display?: PivotValueDisplay) {
  if (!display || display === 'runTotal' || display === 'rankAscending' || display === 'rankDescending' || display === 'difference') return undefined;
  return display === 'index' ? pivotIndexFormat : pivotPercentFormat;
}
export const isPivotResultError = (value: unknown): value is '#DIV/0!' | '#NUM!' | '#N/A' | '#NULL!' =>
  value === '#DIV/0!' || value === '#NUM!' || value === '#N/A' || value === '#NULL!';

export function comparePivotBaseValue(value: Scalar, base: Scalar, display: PivotComparisonDisplay): Scalar {
  if (isPivotResultError(base)) return base;
  if (isPivotResultError(value)) return value;
  if (display === 'difference') {
    if (value === null && base === null) return null;
    const difference = Number(value) - Number(base);
    return Number.isFinite(difference) ? difference : '#NUM!';
  }
  if (typeof base !== 'number') return null;
  if (typeof value !== 'number') return '#NULL!';
  if (base === 0) return '#DIV/0!';
  const percent = (display === 'percent' ? value : value - base) / base;
  return Number.isFinite(percent) ? percent : '#NUM!';
}

export function showPivotBaseValues(values: Scalar[], display: Exclude<PivotSeriesDisplay, PivotComparisonDisplay>): Scalar[] {
  if (display === 'rankAscending' || display === 'rankDescending') {
    const direction = display === 'rankAscending' ? 1 : -1;
    const scores = values.filter(isPivotValueOperand).sort((left, right) => direction * (left - right));
    const ranks = new Map<number, number>();
    for (const score of scores) {
      if (!ranks.has(score)) ranks.set(score, ranks.size + 1);
    }
    return values.map(value => typeof value === 'number' ? ranks.get(value) ?? '#NUM!' : value);
  }
  let total: Scalar = null;
  const running = values.map(value => {
    if (typeof total !== 'string') {
      total = typeof total === 'number' && typeof value === 'number' ? total + value : value ?? total;
      if (typeof total === 'number' && !Number.isFinite(total)) total = '#NUM!';
    }
    return total;
  });
  if (display === 'runTotal') return running;
  const denominator = running.at(-1);
  return running.map(value => {
    if (typeof value !== 'number') return value;
    if (typeof denominator === 'string') return denominator;
    if (typeof denominator !== 'number' || denominator === 0) return '#DIV/0!';
    const percent = value / denominator;
    return Number.isFinite(percent) ? percent : '#NUM!';
  });
}
export const isPivotValueOperator = (operator: unknown): operator is PivotValueOperator =>
  typeof operator === 'string' && Object.hasOwn(pivotValueOperators, operator);
export const isPivotValueRange = (operator: PivotValueOperator) => operator === 'valueBetween' || operator === 'valueNotBetween';
export const isPivotValueOperand = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value);
export const isPivotRank = (operator: string): operator is 'count' | 'percent' | 'sum' =>
  operator === 'count' || operator === 'percent' || operator === 'sum';
export const isPivotRankLimit = (operator: 'count' | 'percent' | 'sum', value: number) =>
  Number.isFinite(value) && value >= 0 && (operator !== 'count' || Number.isSafeInteger(value)) && (operator !== 'percent' || value <= 100);

export function selectionThreshold(scores: number[], { bottom, value, operator }: PivotValueFilter): number | undefined {
  if (value === 0 || !scores.length) return undefined;
  scores.sort((a, b) => bottom ? a - b : b - a);
  if (operator === 'count') return scores[Math.min(value, scores.length) - 1];
  if (operator === 'percent' && value === 100) return scores.at(-1);
  const limit = operator === 'percent' ? scores.reduce((sum, score) => sum + score, 0) * (value / 100) : value;
  let total = 0;
  for (const score of scores) {
    total += score;
    if (total >= limit || limit - total <= Number.EPSILON * Math.abs(limit) * scores.length) return score;
  }
  return scores.at(-1);
}

export function selectedPivotValue(score: number, { operator, value, end }: PivotValueFilter) {
  switch (operator) {
    case 'valueEqual': return score === value;
    case 'valueNotEqual': return score !== value;
    case 'valueGreaterThan': return score > value;
    case 'valueGreaterThanOrEqual': return score >= value;
    case 'valueLessThan': return score < value;
    case 'valueLessThanOrEqual': return score <= value;
    case 'valueBetween': return score >= value && score <= end!;
    case 'valueNotBetween': return score < value || score > end!;
    case 'count': case 'percent': case 'sum': throw new Error('A rank filter requires the other values in its group.');
  }
}
