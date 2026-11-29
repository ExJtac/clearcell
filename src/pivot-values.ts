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
export const pivotValueDisplays = {
  percentOfTotal: '% of Grand total',
  percentOfRow: '% of Row total',
  percentOfCol: '% of Column total',
  index: 'Index',
  runTotal: 'Running total',
} as const;
export type PivotValueDisplay = keyof typeof pivotValueDisplays;
export const isPivotValueDisplay = (display: unknown): display is PivotValueDisplay =>
  typeof display === 'string' && Object.hasOwn(pivotValueDisplays, display);
export const pivotPercentFormat = '0.00%';
export type PivotPercentFormat = '0%' | typeof pivotPercentFormat;
export const pivotIndexFormat = '#,##0.00';
export function pivotDisplayNumberFormat(display?: PivotValueDisplay) {
  if (!display || display === 'runTotal') return undefined;
  return display === 'index' ? pivotIndexFormat : pivotPercentFormat;
}
export const isPivotResultError = (value: unknown): value is '#DIV/0!' | '#NUM!' | '#N/A' =>
  value === '#DIV/0!' || value === '#NUM!' || value === '#N/A';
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
