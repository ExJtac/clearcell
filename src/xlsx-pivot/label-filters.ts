import { isPivotLabelOperator, isPivotLabelRange, pivotLabelPattern, type PivotLabelFilter } from '../pivot-labels';
import { children, sub, type XmlElement } from '../xlsx-elements';
import { decodeXstring, xstring } from '../xlsx-package';

const comparison = {
  captionGreaterThan: 'greaterThan',
  captionGreaterThanOrEqual: 'greaterThanOrEqual',
  captionLessThan: 'lessThan',
  captionLessThanOrEqual: 'lessThanOrEqual',
} as const;
const operators = new Set(['equal', 'notEqual', ...Object.values(comparison)]);
export function readPivotLabelFilter(filter: XmlElement, column: XmlElement, field: number): PivotLabelFilter | undefined {
  const { type, stringValue1, stringValue2, iMeasureFld } = filter.attributes;
  if (!isPivotLabelOperator(type) || stringValue1 === undefined || iMeasureFld !== undefined
    || (isPivotLabelRange(type) ? stringValue2 === undefined : stringValue2 !== undefined)) return undefined;
  const custom = sub(column, 'customFilters');
  const values = sub(column, 'filters');
  if (custom) {
    const conditions = children(custom, 'customFilter');
    const count = isPivotLabelRange(type) ? 2 : 1;
    if (conditions.length !== count || conditions.length !== custom.children.length
      || conditions.some(item => item.attributes.val === undefined || !operators.has(item.attributes.operator ?? 'equal'))) return undefined;
  } else if (type !== 'captionEqual' || !values || children(values, 'filter').length !== 1
    || values.children.length !== 1 || values.children[0].attributes.val === undefined) return undefined;
  return { field, operator: type, text: decodeXstring(stringValue1),
    ...(stringValue2 === undefined ? {} : { end: decodeXstring(stringValue2) }) };
}

export function writePivotLabelFilter(rule: PivotLabelFilter, id: number): string {
  const criterion = (operator: string, value: string) => `<customFilter operator="${operator}" val="${xstring(value)}"/>`;
  const { field, operator, text, end } = rule;
  const range = isPivotLabelRange(operator);
  const boundary = range ? ` stringValue2="${xstring(end!)}"` : '';
  const comparisonOperator = comparison[operator as keyof typeof comparison];
  const between = operator === 'captionBetween';
  const criteria = range
    ? criterion(between ? 'greaterThanOrEqual' : 'lessThan', text) + criterion(between ? 'lessThanOrEqual' : 'greaterThan', end!)
    : comparisonOperator ? criterion(comparisonOperator, text)
      : criterion(operator.startsWith('captionNot') ? 'notEqual' : 'equal', pivotLabelPattern(rule));
  return `<filter fld="${field}" type="${operator}" evalOrder="-1" id="${id}" stringValue1="${xstring(text)}"${boundary}>`
    + `<autoFilter ref="A1"><filterColumn colId="0"><customFilters${between ? ' and="1"' : ''}>`
    + criteria + '</customFilters></filterColumn></autoFilter></filter>';
}
