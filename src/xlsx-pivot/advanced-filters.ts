import { isPivotDateOperator, isPivotDatePeriod, type PivotDateFilter } from '../pivot-dates';
import type { PivotLabelFilter } from '../pivot-labels';
import { isPivotRank, isPivotRankLimit, isPivotValueOperator, isPivotValueRange, type PivotValueFilter } from '../pivot-values';
import { children, elements, sub, type XmlElement } from '../xlsx-elements';
import { parseRange } from '../xlsx-package';
import { readPivotLabelFilter, writePivotLabelFilter } from './label-filters';
import { readPivotDateFilter, writePivotDateFilter } from './date-filters';

type AdvancedFilters = { labelFilters?: PivotLabelFilter[]; dateFilters?: PivotDateFilter[]; valueFilters?: PivotValueFilter[] };
const unsigned = (value: string | undefined) => value !== undefined && /^\d+$/.test(value) && Number(value) <= 0xffffffff;
const sections = new Set(['filters']);
const enabled = (value: string | undefined) => value === '1' || value === 'true';
const disabled = (value: string | undefined) => value === '0' || value === 'false';
const number = (value: string | undefined) => value !== undefined && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(value) ? Number(value) : NaN;
const comparison = {
  valueEqual: 'equal', valueNotEqual: 'notEqual', valueGreaterThan: 'greaterThan', valueGreaterThanOrEqual: 'greaterThanOrEqual',
  valueLessThan: 'lessThan', valueLessThanOrEqual: 'lessThanOrEqual',
} as const;

function readValueFilter(filter: XmlElement, column: XmlElement, field: number): PivotValueFilter | undefined {
  const { type: operator, iMeasureFld, stringValue1, stringValue2 } = filter.attributes;
  if (!isPivotValueOperator(operator) || !unsigned(iMeasureFld) || stringValue1 !== undefined || stringValue2 !== undefined) return undefined;
  const measure = Number(iMeasureFld);
  if (isPivotRank(operator)) {
    const top = sub(column, 'top10');
    const value = number(top?.attributes.val);
    if (!top || (operator !== 'percent' && enabled(top.attributes.percent)) || !isPivotRankLimit(operator, value)) return undefined;
    return { field, measure, operator, value, ...(disabled(top.attributes.top) ? { bottom: true } : {}) };
  }
  const custom = sub(column, 'customFilters');
  if (!custom) return undefined;
  const criteria = children(custom, 'customFilter');
  if (isPivotValueRange(operator)) {
    const between = operator === 'valueBetween';
    if (criteria.length !== 2 || criteria.length !== custom.children.length || enabled(custom.attributes.and) !== between) return undefined;
    const from = criteria.find(element => element.attributes.operator === (between ? 'greaterThanOrEqual' : 'lessThan'));
    const until = criteria.find(element => element.attributes.operator === (between ? 'lessThanOrEqual' : 'greaterThan'));
    const value = number(from?.attributes.val), end = number(until?.attributes.val);
    return Number.isFinite(value) && Number.isFinite(end) ? { field, measure, operator, value, end } : undefined;
  }
  if (criteria.length !== 1 || criteria.length !== custom.children.length) return undefined;
  const criterion = criteria[0].attributes;
  const value = number(criterion.val);
  return (criterion.operator ?? 'equal') === comparison[operator as keyof typeof comparison] && Number.isFinite(value)
    ? { field, measure, operator, value } : undefined;
}

export function readPivotFilters(xml: string): AdvancedFilters | undefined {
  const root = elements(xml, sections);
  const groups = root && children(root, 'filters');
  if (groups?.length !== 1) return undefined;
  const [filters] = groups;
  const ids = new Set<number>();
  const labels: PivotLabelFilter[] = [], dates: PivotDateFilter[] = [], values: PivotValueFilter[] = [];
  const entries = children(filters, 'filter');
  if (entries.length !== filters.children.length || filters.attributes.count !== undefined
    && (!unsigned(filters.attributes.count) || Number(filters.attributes.count) !== entries.length)) return undefined;
  for (const filter of entries) {
    const { fld, id, mpFld, iMeasureHier } = filter.attributes;
    if (!unsigned(fld) || !unsigned(id) || ids.has(Number(id)) || mpFld !== undefined || iMeasureHier !== undefined) return undefined;
    const auto = sub(filter, 'autoFilter');
    const column = sub(auto, 'filterColumn');
    if (!auto || !parseRange(auto.attributes.ref) || auto.children.length !== 1
      || !column || !unsigned(column.attributes.colId) || Number(column.attributes.colId) !== 0 || column.children.length !== 1) return undefined;
    const field = Number(fld);
    const label = readPivotLabelFilter(filter, column, field);
    if (label) labels.push(label);
    else if (isPivotDateOperator(filter.attributes.type) || isPivotDatePeriod(filter.attributes.type)) {
      const date = readPivotDateFilter(filter, column, field);
      if (!date) return undefined;
      dates.push(date);
    }
    else {
      const value = readValueFilter(filter, column, field);
      if (!value) return undefined;
      values.push(value);
    }
    ids.add(Number(id));
  }
  return { labelFilters: labels.length ? labels : undefined, dateFilters: dates.length ? dates : undefined, valueFilters: values.length ? values : undefined };
}

function writeValueFilter(rule: PivotValueFilter, id: number, order: number) {
  const { field, measure, operator, value, end, bottom } = rule;
  const match = (name: string, value: number) => `<customFilter operator="${name}" val="${value}"/>`;
  const between = operator === 'valueBetween';
  const criteria = isPivotRank(operator)
    ? `<top10${bottom ? ' top="0"' : ''}${operator === 'percent' ? ' percent="1"' : ''} val="${value}" filterVal="${value}"/>`
    : `<customFilters${between ? ' and="1"' : ''}>`
      + (isPivotValueRange(operator)
        ? match(between ? 'greaterThanOrEqual' : 'lessThan', value) + match(between ? 'lessThanOrEqual' : 'greaterThan', end!)
        : match(comparison[operator as keyof typeof comparison], value)) + '</customFilters>';
  return `<filter fld="${field}" type="${operator}" evalOrder="${order}" id="${id}" iMeasureFld="${measure}">`
    + `<autoFilter ref="A1"><filterColumn colId="0">${criteria}</filterColumn></autoFilter></filter>`;
}

export function writePivotFilters({ labelFilters = [], dateFilters = [], valueFilters = [] }: AdvancedFilters) {
  const comparisons = labelFilters.length + dateFilters.length;
  const count = comparisons + valueFilters.length;
  if (!count) return '';
  return `<filters count="${count}">${labelFilters.map((rule, index) => writePivotLabelFilter(rule, index + 1)).join('')}`
    + dateFilters.map((rule, index) => writePivotDateFilter(rule, labelFilters.length + index + 1)).join('')
    + valueFilters.map((rule, index) => writeValueFilter(rule, comparisons + index + 1, valueFilters.length === 1 ? -1 : index)).join('')
    + '</filters>';
}
