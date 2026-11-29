import { isPivotDateOperator, isPivotDateRange, validPivotDateCondition, type PivotDateFilter } from '../pivot-dates';
import { children, sub, type XmlElement } from '../xlsx-elements';

const extensionUri = '{0605FD5F-26C8-4aeb-8148-2DB25E43C511}';
const extensionNamespace = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const comparisons = {
  dateEqual: 'equal', dateNotEqual: 'notEqual',
  dateOlderThan: 'lessThan', dateOlderThanOrEqual: 'lessThanOrEqual',
  dateNewerThan: 'greaterThan', dateNewerThanOrEqual: 'greaterThanOrEqual',
} as const;
const booleanValues: Record<string, boolean> = { '1': true, true: true, '0': false, false: false };
const number = (value: string | undefined) => value !== undefined && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(value) ? Number(value) : NaN;

function readWholeDay(filter: XmlElement): boolean | undefined {
  const extensions = sub(filter, 'extLst');
  if (!extensions) return false;
  const supported = children(extensions, 'ext').filter(ext => ext.attributes.uri?.toLowerCase() === extensionUri.toLowerCase());
  if (!supported.length) return false;
  if (supported.length !== 1) return undefined;
  const [rule] = supported[0].children;
  if (supported[0].children.length !== 1 || rule.name !== 'pivotFilter' || rule.namespace !== extensionNamespace || rule.children.length) return undefined;
  const value = rule.attributes.useWholeDay;
  return Object.hasOwn(booleanValues, value) ? booleanValues[value] : undefined;
}

export function readPivotDateFilter(filter: XmlElement, column: XmlElement, field: number): PivotDateFilter | undefined {
  const { type: operator, iMeasureFld, stringValue1, stringValue2 } = filter.attributes;
  if (!isPivotDateOperator(operator) || iMeasureFld !== undefined || stringValue1 !== undefined || stringValue2 !== undefined) return undefined;
  const wholeDay = readWholeDay(filter);
  const custom = sub(column, 'customFilters');
  if (wholeDay === undefined || !custom) return undefined;
  const criteria = children(custom, 'customFilter');
  const range = isPivotDateRange(operator);
  const between = operator === 'dateBetween';
  const and = custom.attributes.and === undefined ? false : booleanValues[custom.attributes.and];
  if (criteria.length !== (range ? 2 : 1) || criteria.length !== custom.children.length || and !== between) return undefined;
  let rule: PivotDateFilter;
  if (range) {
    const start = criteria.find(({ attributes }) => between ? attributes.operator === 'greaterThanOrEqual' || attributes.operator === 'greaterThan'
      : attributes.operator === 'lessThan');
    const end = criteria.find(({ attributes }) => attributes.operator === (between ? 'lessThanOrEqual' : 'greaterThan'));
    rule = { field, operator, value: number(start?.attributes.val), end: number(end?.attributes.val), wholeDay,
      ...(between && start?.attributes.operator === 'greaterThan' ? { excludeStart: true } : {}) };
  } else {
    const criterion = criteria[0].attributes;
    if ((criterion.operator ?? 'equal') !== comparisons[operator as keyof typeof comparisons]) return undefined;
    rule = { field, operator, value: number(criterion.val), wholeDay };
  }
  return validPivotDateCondition(rule) ? rule : undefined;
}

export function writePivotDateFilter({ field, operator, value, end, wholeDay, excludeStart }: PivotDateFilter, id: number) {
  const criterion = (condition: string, serial: number) => `<customFilter operator="${condition}" val="${serial}"/>`;
  const between = operator === 'dateBetween';
  const criteria = isPivotDateRange(operator)
    ? criterion(between ? excludeStart ? 'greaterThan' : 'greaterThanOrEqual' : 'lessThan', value)
      + criterion(between ? 'lessThanOrEqual' : 'greaterThan', end!)
    : criterion(comparisons[operator as keyof typeof comparisons], value);
  const extension = wholeDay
    ? `<extLst><ext uri="${extensionUri}"><x15:pivotFilter xmlns:x15="${extensionNamespace}" useWholeDay="1"/></ext></extLst>` : '';
  return `<filter fld="${field}" type="${operator}" evalOrder="-1" id="${id}">`
    + `<autoFilter ref="A1"><filterColumn colId="0"><customFilters${between ? ' and="1"' : ''}>`
    + `${criteria}</customFilters></filterColumn></autoFilter>${extension}</filter>`;
}
