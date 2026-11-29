import { isPivotLabelOperator, isPivotLabelRange, pivotLabelPattern, type PivotLabelFilter } from '../pivot-labels';
import { children, elements, sub } from '../xlsx-elements';
import { decodeXstring, parseRange, xstring } from '../xlsx-package';

const comparison = {
  captionGreaterThan: 'greaterThan',
  captionGreaterThanOrEqual: 'greaterThanOrEqual',
  captionLessThan: 'lessThan',
  captionLessThanOrEqual: 'lessThanOrEqual',
} as const;
const operators = new Set(['equal', 'notEqual', ...Object.values(comparison)]);
const unsigned = (value: string | undefined) => value !== undefined && /^\d+$/.test(value) && Number(value) <= 0xffffffff;
const sections = new Set(['filters']);

export function readPivotLabelFilters(xml: string): PivotLabelFilter[] | undefined {
  const filters = sub(elements(xml, sections), 'filters');
  if (!filters) return undefined;
  const ids = new Set<number>();
  const rules: PivotLabelFilter[] = [];
  for (const filter of children(filters, 'filter')) {
    const { fld, type, id, stringValue1, stringValue2, mpFld, iMeasureHier, iMeasureFld } = filter.attributes;
    if (!unsigned(fld) || !unsigned(id) || ids.has(Number(id)) || !isPivotLabelOperator(type) || stringValue1 === undefined
      || (isPivotLabelRange(type) ? stringValue2 === undefined : stringValue2 !== undefined)
      || mpFld !== undefined || iMeasureHier !== undefined || iMeasureFld !== undefined) return undefined;
    const auto = sub(filter, 'autoFilter');
    const column = sub(auto, 'filterColumn');
    if (!auto || !parseRange(auto.attributes.ref) || auto.children.length !== 1
      || !column || Number(column.attributes.colId) !== 0 || column.children.length !== 1) return undefined;
    const custom = sub(column, 'customFilters');
    const values = sub(column, 'filters');
    if (custom) {
      const conditions = children(custom, 'customFilter');
      const count = isPivotLabelRange(type) ? 2 : 1;
      if (conditions.length !== count || conditions.length !== custom.children.length
        || conditions.some(item => item.attributes.val === undefined || !operators.has(item.attributes.operator ?? 'equal'))) return undefined;
    } else if (type !== 'captionEqual' || !values || children(values, 'filter').length !== 1
      || values.children.length !== 1 || values.children[0].attributes.val === undefined) return undefined;
    ids.add(Number(id));
    rules.push({ field: Number(fld), operator: type, text: decodeXstring(stringValue1),
      ...(stringValue2 === undefined ? {} : { end: decodeXstring(stringValue2) }) });
  }
  if (rules.length !== filters.children.length || (filters.attributes.count !== undefined
    && Number(filters.attributes.count) !== rules.length)) return undefined;
  return rules;
}

export function writePivotLabelFilters(rules: PivotLabelFilter[] | undefined): string {
  if (!rules?.length) return '';
  const criterion = (operator: string, value: string) => `<customFilter operator="${operator}" val="${xstring(value)}"/>`;
  const entries = rules.map((rule, index) => {
    const { field, operator, text, end } = rule;
    const range = isPivotLabelRange(operator);
    const boundary = range ? ` stringValue2="${xstring(end!)}"` : '';
    const comparisonOperator = comparison[operator as keyof typeof comparison];
    const between = operator === 'captionBetween';
    const criteria = range
      ? criterion(between ? 'greaterThanOrEqual' : 'lessThan', text) + criterion(between ? 'lessThanOrEqual' : 'greaterThan', end!)
      : comparisonOperator ? criterion(comparisonOperator, text)
        : criterion(operator.startsWith('captionNot') ? 'notEqual' : 'equal', pivotLabelPattern(rule));
    return `<filter fld="${field}" type="${operator}" evalOrder="-1" id="${index + 1}" stringValue1="${xstring(text)}"${boundary}>`
      + `<autoFilter ref="A1"><filterColumn colId="0"><customFilters${between ? ' and="1"' : ''}>`
      + criteria + '</customFilters></filterColumn></autoFilter></filter>';
  });
  return `<filters count="${entries.length}">${entries.join('')}</filters>`;
}
