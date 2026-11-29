import { BaseFunction, BaseValueObject, BooleanValueObject, compareToken, ERROR_TYPE_SET, ErrorType, ErrorValueObject,
  functionLogical, functionMath, functionStatistical, NumberValueObject } from '@univerjs/engine-formula';
import type { Scalar } from './analytics';

export type PivotCalculatedField = { name: string; formula: string };
export const maxPivotFormulaLength = 8192;

type NumericResult = number | string;
type FormulaValue = NumericResult | boolean;
type Operator = '+' | '-' | '*' | '/' | '^' | '%' | 'negate' | compareToken;
type Instruction = { kind: 'constant'; value: FormulaValue } | { kind: 'field'; index: number }
  | { kind: 'operator'; operator: Operator } | { kind: 'call'; fn: BaseFunction; argumentCount: number };
type CompiledFormula = { instructions: Instruction[]; references: Set<number> };
type Parenthesis = { start: number; commas: number; fn?: BaseFunction };

const priorities: Record<Operator, number> = { '=': 0, '<>': 0, '>': 0, '>=': 0, '<': 0, '<=': 0,
  '+': 1, '-': 1, '*': 2, '/': 2, '^': 3, '%': 4, negate: 5 };
const comparisons = new Set<Operator>(Object.values(compareToken));
const supportedFunctions = new Set([
  'IF', 'IFERROR', 'IFNA', 'AND', 'OR', 'NOT', 'TRUE', 'FALSE',
  'ABS', 'INT', 'MOD', 'MROUND', 'POWER', 'ROUND', 'ROUNDDOWN', 'ROUNDUP', 'SIGN', 'SQRT', 'TRUNC',
  'SUM', 'PRODUCT', 'AVERAGE', 'MIN', 'MAX',
]);
const worksheetFunctions = new Map<string, BaseFunction>();
for (const [implementation, name] of [...functionLogical, ...functionMath, ...functionStatistical]) {
  if (typeof implementation === 'function' && typeof name === 'string' && supportedFunctions.has(name)) {
    worksheetFunctions.set(name, new implementation(name));
  }
}
const number = /^(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
const errorTokens = [...ERROR_TYPE_SET].sort((left, right) => right.length - left.length)
  .map(value => value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|');
const formulaToken = String.raw`\s*(?:(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?|'(?:[^']|'')+'|${errorTokens}|[\p{L}_][\p{L}\p{N}_.]*|<>|<=|>=|[(),+=<>*/^%\-])`;
const nameKey = (name: string) => name.trim().toLowerCase();

export function pivotFormulaText(formula: string) {
  return formula.trim().replace(/^=\s*/, '');
}

function compileFormula(field: PivotCalculatedField, names: ReadonlyMap<string, number>): CompiledFormula {
  const formula = pivotFormulaText(field.formula);
  const tokens = new RegExp(formulaToken, 'iyu');
  const instructions: Instruction[] = [];
  const references = new Set<number>();
  const pending: (Operator | Parenthesis)[] = [];
  let needsValue = true;
  const fail = (message: string): never => { throw new Error(`${message} Check the formula for "${field.name}".`); };
  if (field.formula.length > maxPivotFormulaLength) return fail('A formula can contain up to 8,192 characters.');
  const emit = (operator: Operator) => instructions.push({ kind: 'operator', operator });
  const frame = () => {
    while (typeof pending.at(-1) === 'string') emit(pending.pop() as Operator);
    return pending.at(-1) as Parenthesis | undefined;
  };
  for (let offset = 0; offset < formula.length;) {
    const start = offset;
    tokens.lastIndex = offset;
    const match = tokens.exec(formula);
    if (!match) return fail(`Unsupported formula syntax at character ${offset + 1}.`);
    offset = tokens.lastIndex;
    const token = match[0].trimStart();
    if (token === '(') {
      if (!needsValue) return fail('Expected an operator before the opening parenthesis.');
      pending.push({ start: offset, commas: 0 });
    } else if (token === ')') {
      const opening = frame();
      if (!opening) return fail('The closing parenthesis has no opening parenthesis.');
      const emptyCall = opening.fn && opening.start === start;
      if (needsValue && !emptyCall) return fail('Expected a value before the closing parenthesis.');
      pending.pop();
      if (opening.fn) {
        const argumentCount = emptyCall ? 0 : opening.commas + 1;
        if (argumentCount < opening.fn.minParams || argumentCount > opening.fn.maxParams) return fail(`Incorrect number of arguments for ${opening.fn.name}.`);
        instructions.push({ kind: 'call', fn: opening.fn, argumentCount });
      }
      needsValue = false;
    } else if (token === ',') {
      const opening = frame();
      if (!opening?.fn || needsValue) return fail('Expected a function argument before the comma.');
      opening.commas++;
      needsValue = true;
    } else if (Object.hasOwn(priorities, token) && token !== 'negate') {
      if (needsValue) {
        if (token === '-') pending.push('negate');
        else if (token !== '+') return fail('Expected a number or source field.');
        continue;
      }
      const operator = token as Operator;
      let previous = pending.at(-1);
      while (typeof previous === 'string' && priorities[previous] >= priorities[operator]) {
        emit(pending.pop() as Operator);
        previous = pending.at(-1);
      }
      pending.push(operator);
      needsValue = operator !== '%';
    } else {
      if (!needsValue) return fail('Expected an operator.');
      if (number.test(token)) {
        const value = Number(token);
        if (!Number.isFinite(value)) return fail('A number is outside the supported range.');
        instructions.push({ kind: 'constant', value });
      } else {
        const upper = token.toUpperCase();
        const opening = /^\s*\(/.exec(formula.slice(offset));
        if (!token.startsWith("'") && opening) {
          const fn = worksheetFunctions.get(upper);
          if (!fn) return fail(`Unsupported PivotTable function "${token}".`);
          offset += opening[0].length;
          pending.push({ start: offset, commas: 0, fn });
          continue;
        }
        if (ERROR_TYPE_SET.has(upper as ErrorType) || upper === 'TRUE' || upper === 'FALSE') {
          const value = upper === 'TRUE' ? true : upper === 'FALSE' ? false : upper;
          instructions.push({ kind: 'constant', value });
          needsValue = false;
          continue;
        }
        const name = token.startsWith("'") ? token.slice(1, -1).replaceAll("''", "'") : token;
        const index = names.get(nameKey(name));
        if (index === undefined) return fail(`Unknown field "${name}".`);
        references.add(index);
        instructions.push({ kind: 'field', index });
      }
      needsValue = false;
    }
  }
  if (needsValue) return fail('Enter a complete formula.');
  for (const operator of pending.reverse()) {
    if (typeof operator !== 'string') return fail('An opening parenthesis is missing a closing parenthesis.');
    emit(operator);
  }
  return { instructions, references };
}

function worksheetValue(value: FormulaValue): BaseValueObject {
  if (typeof value === 'number') return NumberValueObject.create(value);
  if (typeof value === 'boolean') return BooleanValueObject.create(value);
  return ErrorValueObject.create(value as ErrorType);
}

function callWorksheetFunction(fn: BaseFunction, values: FormulaValue[]): FormulaValue {
  const result = fn.calculate(...values.map(worksheetValue));
  if (!(result instanceof BaseValueObject) || result.isArray() || result.isString()) return '#VALUE!';
  if (result.isNull()) return 0;
  const value = result.getValue();
  return typeof value === 'number' && !Number.isFinite(value) ? '#NUM!' : value;
}

function operate(operator: Operator, rightValue: FormulaValue, leftValue?: FormulaValue): FormulaValue {
  if (typeof leftValue === 'string') return leftValue;
  if (typeof rightValue === 'string') return rightValue;
  if (comparisons.has(operator)) return worksheetValue(leftValue!).compare(worksheetValue(rightValue), operator as compareToken).getValue();
  const left = Number(leftValue), right = Number(rightValue);
  if (operator === '/' && right === 0) return '#DIV/0!';
  if (operator === '^' && left === 0 && right === 0) return '#NUM!';
  let value = NaN;
  switch (operator) {
    case '+': value = left + right; break;
    case '-': value = left - right; break;
    case '*': value = left * right; break;
    case '/': value = left / right; break;
    case '^': value = left ** right; break;
    case '%': value = right / 100; break;
    case 'negate': value = -right; break;
  }
  return Number.isFinite(value) ? value + 0 : '#NUM!';
}

export function compilePivotCalculations(fields: readonly PivotCalculatedField[], sourceFields: readonly Scalar[]) {
  if (!fields.length) return [];
  const names = new Map<string, number>();
  for (const [index, label] of [...sourceFields, ...fields.map(field => field.name)].entries()) {
    const text = String(label ?? '').trim();
    if (!text) continue;
    const key = nameKey(text);
    if (names.has(key)) throw new Error(`PivotTable formulas need unique field names. "${text}" is repeated.`);
    names.set(key, index);
  }
  const width = sourceFields.length;
  const formulas = fields.map(field => compileFormula(field, names));
  const required = new Map<number, number[]>();
  const resolving = new Set<number>();
  const dependencies = (index: number): number[] => {
    if (index < width) return [index];
    const existing = required.get(index);
    if (existing) return existing;
    if (resolving.has(index)) throw new Error(`Calculated field "${fields[index - width].name}" has a circular reference.`);
    resolving.add(index);
    const result = [...new Set([...formulas[index - width].references].flatMap(dependencies))];
    resolving.delete(index);
    required.set(index, result);
    return result;
  };
  return formulas.map((_, index) => ({
    sourceFields: dependencies(width + index),
    evaluate(sourceSum: (field: number) => NumericResult): NumericResult {
      const results = new Map<number, FormulaValue>();
      const valueAt = (field: number): FormulaValue => {
        if (field < width) {
          const value = sourceSum(field);
          return typeof value === 'string' || Number.isFinite(value) ? value : '#NUM!';
        }
        const prior = results.get(field);
        if (prior !== undefined) return prior;
        const stack: FormulaValue[] = [];
        for (const instruction of formulas[field - width].instructions) {
          if (instruction.kind === 'constant') stack.push(instruction.value);
          else if (instruction.kind === 'field') stack.push(valueAt(instruction.index));
          else if (instruction.kind === 'call') {
            const args = stack.splice(stack.length - instruction.argumentCount, instruction.argumentCount);
            stack.push(callWorksheetFunction(instruction.fn, args));
          }
          else {
            const { operator } = instruction;
            const right = stack.pop()!;
            const left = operator === 'negate' || operator === '%' ? undefined : stack.pop();
            stack.push(operate(operator, right, left));
          }
        }
        const result = stack[0];
        results.set(field, result);
        return result;
      };
      const value = valueAt(width + index);
      return typeof value === 'boolean' ? Number(value) : value;
    },
  }));
}
