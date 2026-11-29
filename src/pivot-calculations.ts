import type { Scalar } from './analytics';

export type PivotCalculatedField = { name: string; formula: string };
export const maxPivotFormulaLength = 8192;

type NumericResult = number | string;
type Operator = '+' | '-' | '*' | '/' | '^' | '%' | 'negate';
type Instruction = { kind: 'number'; value: number } | { kind: 'field'; index: number } | { kind: 'operator'; operator: Operator };
type CompiledFormula = { instructions: Instruction[]; references: Set<number> };

const priorities: Record<Operator, number> = { '+': 1, '-': 1, '*': 2, '/': 2, '^': 3, '%': 4, negate: 5 };
const number = /^(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
const nameKey = (name: string) => name.trim().toLowerCase();

export function pivotFormulaText(formula: string) {
  return formula.trim().replace(/^=\s*/, '');
}

function compileFormula(field: PivotCalculatedField, names: ReadonlyMap<string, number>): CompiledFormula {
  const formula = pivotFormulaText(field.formula);
  const tokens = /\s*(?:(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?|'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*|[()+*/^%\-])/iyu;
  const instructions: Instruction[] = [];
  const references = new Set<number>();
  const pending: (Operator | '(')[] = [];
  let needsValue = true;
  const fail = (message: string): never => { throw new Error(`${message} Check the formula for "${field.name}".`); };
  if (field.formula.length > maxPivotFormulaLength) return fail('A formula can contain up to 8,192 characters.');
  const emit = (operator: Operator) => instructions.push({ kind: 'operator', operator });
  for (let offset = 0; offset < formula.length;) {
    tokens.lastIndex = offset;
    const match = tokens.exec(formula);
    if (!match) return fail(`Unsupported formula syntax at character ${offset + 1}.`);
    offset = tokens.lastIndex;
    const token = match[0].trimStart();
    if (token === '(') {
      if (!needsValue) return fail('Expected an arithmetic operator before the opening parenthesis.');
      pending.push('(');
    } else if (token === ')') {
      if (needsValue) return fail('Expected a value before the closing parenthesis.');
      while (pending.length && pending.at(-1) !== '(') emit(pending.pop() as Operator);
      if (pending.pop() !== '(') return fail('The closing parenthesis has no opening parenthesis.');
    } else if (Object.hasOwn(priorities, token) && token !== 'negate') {
      if (needsValue) {
        if (token === '-') pending.push('negate');
        else if (token !== '+') return fail('Expected a number or source field.');
        continue;
      }
      const operator = token as Operator;
      let previous = pending.at(-1);
      while (previous && previous !== '(' && priorities[previous] >= priorities[operator]) {
        emit(pending.pop() as Operator);
        previous = pending.at(-1);
      }
      pending.push(operator);
      needsValue = operator !== '%';
    } else {
      if (!needsValue) return fail('Expected an arithmetic operator.');
      if (number.test(token)) {
        const value = Number(token);
        if (!Number.isFinite(value)) return fail('A number is outside the supported range.');
        instructions.push({ kind: 'number', value });
      } else {
        const name = token.startsWith("'") ? token.slice(1, -1).replaceAll("''", "'") : token;
        const index = names.get(nameKey(name));
        if (index === undefined) return fail(`Unknown field "${name}".`);
        references.add(index);
        instructions.push({ kind: 'field', index });
      }
      needsValue = false;
    }
  }
  if (needsValue) return fail('Enter a complete arithmetic formula.');
  for (const operator of pending.reverse()) {
    if (operator === '(') return fail('An opening parenthesis is missing a closing parenthesis.');
    emit(operator);
  }
  return { instructions, references };
}

function operate(operator: Operator, right: NumericResult, left?: NumericResult): NumericResult {
  if (left !== undefined && typeof left !== 'number') return left;
  if (typeof right !== 'number') return right;
  if (operator === '/' && right === 0) return '#DIV/0!';
  if (operator === '^' && left === 0 && right === 0) return '#NUM!';
  let value: number;
  switch (operator) {
    case '+': value = left! + right; break;
    case '-': value = left! - right; break;
    case '*': value = left! * right; break;
    case '/': value = left! / right; break;
    case '^': value = left! ** right; break;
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
      const results = new Map<number, NumericResult>();
      const valueAt = (field: number): NumericResult => {
        if (field < width) {
          const value = sourceSum(field);
          return typeof value === 'string' || Number.isFinite(value) ? value : '#NUM!';
        }
        const prior = results.get(field);
        if (prior !== undefined) return prior;
        const stack: NumericResult[] = [];
        for (const instruction of formulas[field - width].instructions) {
          if (instruction.kind === 'number') stack.push(instruction.value);
          else if (instruction.kind === 'field') stack.push(valueAt(instruction.index));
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
      return valueAt(width + index);
    },
  }));
}
