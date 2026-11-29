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
} as const;
export type PivotValueOperator = keyof typeof pivotValueOperators;
export type PivotValueFilter = { field: number; measure: number; operator: PivotValueOperator; value: number; end?: number; bottom?: boolean };
export type PivotMeasureSort = { field: number; measure: number; direction: 'ascending' | 'descending' };
export const isPivotValueOperator = (operator: unknown): operator is PivotValueOperator =>
  typeof operator === 'string' && Object.hasOwn(pivotValueOperators, operator);
export const isPivotValueRange = (operator: PivotValueOperator) => operator === 'valueBetween' || operator === 'valueNotBetween';
export const isPivotValueOperand = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value);

export function selectionThreshold(scores: number[], { bottom, value }: PivotValueFilter) {
  scores.sort((a, b) => bottom ? a - b : b - a);
  return scores[Math.min(value, scores.length) - 1];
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
    case 'count': throw new Error('A rank filter requires the other values in its group.');
  }
}
