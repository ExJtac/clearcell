import type { Scalar } from './analytics';

export const pivotLabelOperators = {
  captionEqual: 'Equals',
  captionNotEqual: 'Does not equal',
  captionBeginsWith: 'Begins with',
  captionNotBeginsWith: 'Does not begin with',
  captionEndsWith: 'Ends with',
  captionNotEndsWith: 'Does not end with',
  captionContains: 'Contains',
  captionNotContains: 'Does not contain',
  captionGreaterThan: 'Greater than',
  captionGreaterThanOrEqual: 'Greater than or equal to',
  captionLessThan: 'Less than',
  captionLessThanOrEqual: 'Less than or equal to',
  captionBetween: 'Between',
  captionNotBetween: 'Not between',
} as const;
export type PivotLabelOperator = keyof typeof pivotLabelOperators;
export type PivotLabelFilter = { field: number; operator: PivotLabelOperator; text: string; end?: string };
export const isPivotLabelOperator = (value: unknown): value is PivotLabelOperator => typeof value === 'string' && Object.hasOwn(pivotLabelOperators, value);
export const isPivotLabelRange = (operator: PivotLabelOperator) => operator === 'captionBetween' || operator === 'captionNotBetween';

const star = Symbol('any number of characters');
const question = Symbol('any one character');
const collator = new Intl.Collator('en', { sensitivity: 'accent' });

// Use bounded greedy wildcard matching so a long caption with many Excel wildcards
// cannot cause exponential regular-expression backtracking.
function compilePattern(pattern: (string | typeof star | typeof question)[]) {
  return (text: string) => {
    const chars = Array.from(text.toLowerCase());
    let cursor = 0, token = 0, wildcard = -1, wildcardEnd = 0;
    while (cursor < chars.length) {
      const next = pattern[token];
      if (next === star) {
        wildcard = token++;
        wildcardEnd = cursor;
      } else if (next === question || next === chars[cursor]) {
        token++;
        cursor++;
      } else if (wildcard !== -1) {
        token = wildcard + 1;
        cursor = ++wildcardEnd;
      } else return false;
    }
    while (pattern[token] === star) token++;
    return token === pattern.length;
  };
}

export function pivotLabelPattern({ operator, text }: PivotLabelFilter) {
  const prefix = operator.endsWith('EndsWith') || operator.endsWith('Contains');
  const suffix = operator.endsWith('BeginsWith') || operator.endsWith('Contains');
  // A tilde escapes the following wildcard or tilde. Escape a trailing literal
  // tilde before adding the operator's implicit wildcard.
  const escaped = text.replace(/~(?:[~?*]|(?=[^~?*]|$))/g, match => match === '~' ? '~~' : match);
  return (prefix ? '*' : '') + escaped + (suffix ? '*' : '');
}

export function selectedPivotLabel(filter: PivotLabelFilter): (item: Scalar | undefined) => boolean {
  const { operator, text, end } = filter;
  const test = (() => {
    switch (operator) {
      case 'captionGreaterThan': return (caption: string) => collator.compare(caption, text) > 0;
      case 'captionGreaterThanOrEqual': return (caption: string) => collator.compare(caption, text) >= 0;
      case 'captionLessThan': return (caption: string) => collator.compare(caption, text) < 0;
      case 'captionLessThanOrEqual': return (caption: string) => collator.compare(caption, text) <= 0;
      case 'captionBetween': case 'captionNotBetween':
        return (caption: string) => collator.compare(caption, text) >= 0 && collator.compare(caption, end!) <= 0;
      default:
        return compilePattern(Array.from(pivotLabelPattern(filter).toLowerCase().matchAll(/~([~?*])|([?*])|[^]/gu),
          ([literal, escaped, wildcard]) => escaped ?? (wildcard === '*' ? star : wildcard === '?' ? question : literal)));
    }
  })();
  const negate = operator.startsWith('captionNot');
  const cache = new Map<Scalar, boolean>();
  return item => {
    const value = item === '' ? null : item ?? null;
    if (!cache.has(value)) cache.set(value, test(value === null ? '(blank)' : typeof value === 'boolean' ? String(value).toUpperCase() : String(value)) !== negate);
    return cache.get(value)!;
  };
}
