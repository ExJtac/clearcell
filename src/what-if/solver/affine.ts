import { LexerTreeBuilder } from '@univerjs/engine-formula';
import type { Scalar } from '../../analytics';
import type { AnalysisCell } from '../analysis';
import { cellKey, literalNumber, type solverReferences } from './model';

export type Affine = { constant: number; terms: Map<number, number> };
type Atom = Affine | Exclude<Scalar, number>;
type Grid = { rows: number; columns: number; values: Atom[] };
type Tree = { token: string; children: (string | Tree)[] };

export const constant = (value: number): Affine => ({ constant: value, terms: new Map() });
const singleton = (value: Atom): Grid => ({ rows: 1, columns: 1, values: [value] });
const nonlinear = (operation: string): never => { throw new Error(`"${operation}" is nonlinear in the changing cells. Use a nonlinear solving method.`); };
const maxFormulaCells = 250_000;

export function scaled(value: Affine, factor: number): Affine {
  if (factor === 0) return constant(0);
  return { constant: value.constant * factor, terms: new Map([...value.terms].map(([index, coefficient]) => [index, coefficient * factor])) };
}

export function combined(left: Affine, right: Affine, factor = 1): Affine {
  const terms = new Map(left.terms);
  for (const [index, coefficient] of right.terms) {
    const next = (terms.get(index) ?? 0) + coefficient * factor;
    if (next === 0) terms.delete(index);
    else terms.set(index, next);
  }
  return { constant: left.constant + right.constant * factor, terms };
}

function numeric(value: Atom): Affine {
  if (value === null) return constant(0);
  if (typeof value === 'boolean') return constant(Number(value));
  if (typeof value === 'string') {
    const number = literalNumber(value);
    if (number !== undefined) return constant(number);
    throw new Error('A Solver expression contains text or a worksheet error.');
  }
  return value;
}

function product(left: Affine, right: Affine) {
  if (left.terms.size && right.terms.size) return nonlinear('Multiplication');
  return left.terms.size ? scaled(left, right.constant) : scaled(right, left.constant);
}

function arithmetic(op: string, left: Atom, right: Atom): Affine {
  const a = numeric(left);
  const b = numeric(right);
  switch (op) {
    case '+': return combined(a, b);
    case '-': return combined(a, b, -1);
    case '*': return product(a, b);
    case '/':
      if (b.terms.size) return nonlinear('Division by a changing expression');
      if (!b.constant) throw new Error('A Solver expression divides by zero.');
      return scaled(a, 1 / b.constant);
    case '^':
      if (!b.terms.size && b.constant === 1) return a;
      if (!b.terms.size && b.constant === 0) return constant(1);
      if (a.terms.size || b.terms.size) return nonlinear('Exponentiation');
      return constant(a.constant ** b.constant);
    default: throw new Error(`Solver cannot linearize "${op}".`);
  }
}

function mapGrid(left: Grid, right: Grid, calculate: (a: Atom, b: Atom) => Atom): Grid {
  const rows = Math.max(left.rows, right.rows);
  const columns = Math.max(left.columns, right.columns);
  if (![left.rows, right.rows].every(value => value === rows || value === 1)
    || ![left.columns, right.columns].every(value => value === columns || value === 1) || rows * columns > maxFormulaCells) {
    throw new Error('Solver encountered mismatched or oversized array dimensions.');
  }
  const at = (grid: Grid, row: number, column: number) => grid.values[(grid.rows === 1 ? 0 : row) * grid.columns + (grid.columns === 1 ? 0 : column)];
  const values = Array.from({ length: rows * columns }, (_, i) => {
    const row = Math.floor(i / columns);
    const column = i % columns;
    return calculate(at(left, row, column), at(right, row, column));
  });
  return { rows, columns, values };
}

const binaryOperators = new Set(['+', '-', '*', '/', '^']);

export function affineCompiler(
  refs: ReturnType<typeof solverReferences>,
  positions: AnalysisCell[],
  read: (position: AnalysisCell) => { formula: string; value: Scalar },
) {
  const variables = new Map(positions.map((position, index) => [cellKey(position), index]));
  const lexer = new LexerTreeBuilder();
  const memo = new Map<string, Atom>();
  const resolving = new Set<string>();

  function acyclic<T>(key: string, build: () => T) {
    if (resolving.has(key)) throw new Error('Solver encountered a circular reference.');
    if (resolving.size > 256) throw new Error('The Solver formula dependency chain is too deep.');
    resolving.add(key);
    try { return build(); }
    finally { resolving.delete(key); }
  }

  function atomAt(position: AnalysisCell): Atom {
    const key = cellKey(position);
    if (memo.has(key)) return memo.get(key)!;
    const index = variables.get(key);
    if (index !== undefined) return { constant: 0, terms: new Map([[index, 1]]) };
    return acyclic(key, () => {
      const { formula, value } = read(position);
      const result = formula ? singleValue(expression(formula, position.sheetId)) : typeof value === 'number' ? constant(value) : value;
      memo.set(key, result);
      return result;
    });
  }

  function term(value: string, sheetId: string): Grid {
    const token = value.trim();
    const number = literalNumber(token);
    if (number !== undefined) return singleton(constant(number));
    if (token === 'TRUE' || token === 'FALSE') return singleton(token === 'TRUE');
    if (/^"(?:[^"]|"")*"$/.test(token)) return singleton(token.slice(1, -1).replace(/""/g, '"'));
    const address = refs.address(token, sheetId);
    if (address) {
      const { startRow, endRow, startColumn, endColumn } = address.range;
      const rows = endRow - startRow + 1;
      const columns = endColumn - startColumn + 1;
      if (rows * columns > maxFormulaCells) throw new Error('A referenced Solver range is too large.');
      const values = Array.from({ length: rows * columns }, (_, i) => atomAt({
        sheetId: address.sheetId, row: startRow + Math.floor(i / columns), column: startColumn + i % columns,
      }));
      return { rows, columns, values };
    }
    const named = refs.named(token, sheetId);
    if (named) return acyclic(`name:${sheetId}:${token.toUpperCase()}`, () => expression(named, sheetId));
    throw new Error(`Solver cannot linearize "${token}". Check the reference or choose a nonlinear method.`);
  }

  function addressPart(tree: Tree | string): string {
    if (typeof tree === 'string') return tree.trim();
    if (!tree.children.length) return tree.token;
    if (tree.token === 'P_1' && tree.children.length === 1) return addressPart(tree.children[0]);
    throw new Error('Solver needs a bounded cell range.');
  }

  function node(tree: Tree, sheetId: string): Grid {
    if (tree.token === 'R_1' || tree.token === 'P_1') return postfix(tree.children, sheetId);
    if (tree.token === ':' && tree.children.length === 2) return term(tree.children.map(addressPart).join(':'), sheetId);
    if ((tree.token === '-' || tree.token === '+' || tree.token === '%') && tree.children.length === 1) {
      const input = postfix(tree.children, sheetId);
      return { ...input, values: input.values.map(value => scaled(numeric(value), tree.token === '-' ? -1 : tree.token === '%' ? 0.01 : 1)) };
    }
    const name = tree.token.toUpperCase();
    if (['SUM', 'SUMPRODUCT', 'AVERAGE', 'PRODUCT'].includes(name)) {
      const args = tree.children.map(child => typeof child === 'string' ? term(child, sheetId) : node(child, sheetId));
      if (!args.length) throw new Error(`${name} needs a value.`);
      if (name === 'SUMPRODUCT') {
        if (args.some(arg => arg.rows !== args[0].rows || arg.columns !== args[0].columns)) throw new Error('SUMPRODUCT needs equal array dimensions.');
        const multiply = (a: Atom, b: Atom) => product(typeof a === 'object' && a !== null ? a : constant(0), typeof b === 'object' && b !== null ? b : constant(0));
        const totals = args.reduce((left, right) => mapGrid(left, right, multiply));
        return singleton(totals.values.filter((value): value is Affine => typeof value === 'object' && value !== null)
          .reduce((sum, item) => combined(sum, item), constant(0)));
      }
      const flat = args.flatMap(arg => arg.values).filter((value): value is Affine => typeof value === 'object' && value !== null);
      if (name === 'PRODUCT') return singleton(flat.length ? flat.reduce(product, constant(1)) : constant(0));
      const sum = flat.reduce((total, item) => combined(total, item), constant(0));
      if (name === 'AVERAGE' && !flat.length) throw new Error('AVERAGE has no numeric values.');
      return singleton(name === 'AVERAGE' ? scaled(sum, 1 / flat.length) : sum);
    }
    if (tree.children.length === 0) return term(tree.token, sheetId);
    throw new Error(`Solver cannot linearize ${name}. Choose a nonlinear solving method.`);
  }

  function postfix(tokens: (string | Tree)[], sheetId: string) {
    const stack: Grid[] = [];
    for (const element of tokens) {
      if (typeof element !== 'string') stack.push(node(element, sheetId));
      else if (binaryOperators.has(element)) {
        const right = stack.pop();
        const left = stack.pop();
        if (!right || !left) throw new Error('A Solver formula contains an invalid operator.');
        stack.push(mapGrid(left, right, (a, b) => arithmetic(element, a, b)));
      } else stack.push(term(element, sheetId));
    }
    if (stack.length !== 1) throw new Error('Solver could not interpret a worksheet formula.');
    return stack[0];
  }

  function expression(text: string, sheetId: string) {
    const formula = text.trim().replace(/^=/, '');
    const tree = lexer.treeBuilder('=' + formula, true);
    if (!tree || typeof tree === 'string' || Array.isArray(tree)) throw new Error(`Solver cannot parse "${formula}".`);
    return node(tree.serialize(), sheetId);
  }

  function singleValue(grid: Grid) {
    if (grid.values.length !== 1) throw new Error('A Solver formula must produce one value here.');
    return grid.values[0];
  }

  function verified(value: Affine) {
    if (!Number.isFinite(value.constant) || [...value.terms.values()].some(coefficient => !Number.isFinite(coefficient))) {
      throw new Error('Solver encountered a nonfinite coefficient.');
    }
    return value;
  }

  return {
    cell: (position: AnalysisCell) => verified(numeric(atomAt(position))),
    expression: (text: string, sheetId: string) => expression(text, sheetId).values.map(value => verified(numeric(value))),
    dispose: () => lexer.dispose(),
  };
}
