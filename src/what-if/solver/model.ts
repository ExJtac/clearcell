import type { IWorkbookData } from '@univerjs/core';
import type { FUniver } from '@univerjs/core/facade';
import { isReferenceStrings, deserializeRangeWithSheet, type ISetDefinedNameMutationParam } from '@univerjs/engine-formula';
import { SCOPE_WORKBOOK_VALUE_DEFINED_NAME, SetDefinedNameCommand } from '@univerjs/sheets';
import type { FWorkbook, FWorksheet } from '@univerjs/sheets/facade';
import { definedNames } from '../../xlsx-names';
import { cellReference, parseRange } from '../../xlsx-package';
import type { AnalysisCell } from '../analysis';

export const maxSolverVariables = 200;
export const maxSolverRows = 10_000;
export const maxSolverSeconds = 32_767;
const numeric = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i;
export type Relation = '<=' | '=' | '>=' | 'integer' | 'binary' | 'different';
type Direction = 'max' | 'min' | 'target';
export type Method = 'linear' | 'nonlinear' | 'evolutionary';
export type SolverSetup = {
  objective: string;
  variables: string;
  direction: Direction;
  target: number;
  method: Method;
  nonnegative: boolean;
  tolerance: number;
  seconds: number;
  constraints: { left: string; relation: Relation; right: string }[];
};

export type SolverRequest = { kind: 'solver'; sheetId: string; setup: SolverSetup };
export type Measured = { objective: number; activities: { label: string; left: number; right: number; relation: '<=' | '=' | '>=' }[] };
export type SolverResult = { kind: 'solver'; status: 'optimal' | 'feasible' | 'infeasible' | 'unbounded' | 'limit'; initial: number | null } & (
  { status: 'optimal' | 'feasible'; variables: (AnalysisCell & { value: number; original: number })[]; solution: Measured }
  | { status: 'infeasible' | 'unbounded' | 'limit' }
);

const methods: Method[] = ['nonlinear', 'linear', 'evolutionary'];
const directions: Direction[] = ['max', 'min', 'target'];
export const relations: Relation[] = ['<=', '=', '>=', 'integer', 'binary', 'different'];
const stripEquals = (value: string) => value.replace(/^=/, '').trim();
export const literalNumber = (value: string) => numeric.test(value) && Number.isFinite(Number(value)) ? Number(value) : undefined;
export const cellKey = ({ sheetId, row, column }: AnalysisCell) => JSON.stringify([sheetId, row, column]);
export const localBounds = (sheet: IWorkbookData['sheets'][string]) => ({
  rows: sheet.rowCount ?? 0, columns: sheet.columnCount ?? 0,
});

export function defaultSolver(objective = '', variables = ''): SolverSetup {
  return { objective, variables, direction: 'max', target: 0, method: 'linear', nonnegative: true, tolerance: 0.000001, seconds: 30, constraints: [] };
}

export function verifySolverSetup(setup: SolverSetup) {
  if (!setup.objective.trim() || !setup.variables.trim()) throw new Error('Enter an objective cell and at least one changing cell.');
  if (!methods.includes(setup.method) || !directions.includes(setup.direction) || !Number.isFinite(setup.target)
    || !Number.isFinite(setup.tolerance) || setup.tolerance < 1e-10 || setup.tolerance > 0.01
    || !Number.isFinite(setup.seconds) || setup.seconds < 1 || setup.seconds > maxSolverSeconds) {
    throw new Error(`Choose a valid solving method, target, precision from 0.0000000001 to 0.01, and a time limit from 1 to ${maxSolverSeconds} seconds.`);
  }
  if (setup.constraints.length > maxSolverRows || setup.constraints.some(constraint =>
    !constraint.left.trim() || !relations.includes(constraint.relation)
    || (constraint.relation === '<=' || constraint.relation === '=' || constraint.relation === '>=') && !constraint.right.trim())) {
    throw new Error('Complete each constraint with a cell reference, relationship, and required right-hand value.');
  }
}

export function readSolverSetup(book: IWorkbookData, sheetId: string): SolverSetup | undefined {
  const entries = definedNames(book).filter(item => item.localSheetId === sheetId && item.hidden);
  const names = new Map(entries.map(item => [item.name.toLowerCase(), stripEquals(item.formulaOrRefString)]));
  const objective = names.get('solver_opt');
  const variables = names.get('solver_adj');
  if (!objective || !variables) return undefined;
  const setup = defaultSolver(objective, variables);
  const option = (name: string) => literalNumber(names.get('solver_' + name) ?? '');
  setup.method = methods[(option('eng') ?? (option('lin') === 1 ? 2 : 1)) - 1] ?? setup.method;
  setup.direction = directions[(option('typ') ?? 1) - 1] ?? setup.direction;
  setup.target = option('val') ?? setup.target;
  setup.nonnegative = option('neg') === 1;
  setup.tolerance = Math.max(1e-10, Math.min(0.01, option('pre') ?? setup.tolerance));
  setup.seconds = Math.max(1, Math.min(maxSolverSeconds, option('tim') ?? setup.seconds));
  const count = option('num') ?? 0;
  if (!Number.isSafeInteger(count) || count < 0 || count > maxSolverRows) throw new Error('This worksheet has an unsupported Excel Solver constraint count.');
  for (let i = 1; i <= count; i++) {
    const left = names.get('solver_lhs' + i);
    const relation = relations[(option('rel' + i) ?? 0) - 1];
    const right = names.get('solver_rhs' + i) ?? '';
    if (!left || !relation) throw new Error(`Excel Solver constraint ${i} could not be read.`);
    setup.constraints.push({ left, relation, right });
  }
  return setup;
}

export function saveSolverSetup(api: FUniver, book: FWorkbook, sheet: FWorksheet, setup: SolverSetup) {
  verifySolverSetup(setup);
  if (!book.getWorkbookPermission().canEdit() || !sheet.getWorksheetPermission().canEdit()) throw new Error('Solver models require an editable worksheet.');
  const snapshot = book.save();
  const sheetId = sheet.getSheetId();
  const refs = solverReferences(snapshot, sheetId);
  const sheetName = "'" + sheet.getSheetName().replace(/'/g, "''") + "'";
  const canonical = (text: string) => referencesIn(text).map(item => {
    const local = parseRange(item);
    if (!local) return item;
    const start = cellReference(local.startRow, local.startColumn).replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2');
    const end = cellReference(local.endRow, local.endColumn).replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2');
    return `${sheetName}!${start === end ? start : start + ':' + end}`;
  }).join(',');
  if (refs.cells(setup.objective, 1).length !== 1) throw new Error('Select one objective cell.');
  refs.cells(setup.variables, maxSolverVariables);
  for (const { left } of setup.constraints) refs.cells(left, maxSolverRows);

  const definitions: [string, string][] = [
    ['ver', '2'], ['opt', canonical(setup.objective)], ['adj', canonical(setup.variables)],
    ['typ', String(directions.indexOf(setup.direction) + 1)], ['val', String(setup.target)],
    ['eng', String(methods.indexOf(setup.method) + 1)], ['lin', setup.method === 'linear' ? '1' : '2'],
    ['neg', setup.nonnegative ? '1' : '2'], ['tim', String(setup.seconds)], ['pre', String(setup.tolerance)],
    ['num', String(setup.constraints.length)],
  ];
  setup.constraints.forEach(({ left, right, relation }, index) => {
    const i = index + 1;
    const rhs = relation === 'integer' ? 'integer' : relation === 'binary' ? 'binary' : relation === 'different' ? 'alldifferent' : parseRange(stripEquals(right)) ? canonical(right) : stripEquals(right);
    definitions.push(['lhs' + i, canonical(left)], ['rel' + i, String(relations.indexOf(relation) + 1)], ['rhs' + i, rhs]);
  });
  const existing = new Map(definedNames(snapshot).filter(item => item.localSheetId === sheetId)
    .map(item => [item.name.toLowerCase(), item]));
  // Excel deliberately reuses these reserved names on different sheets. Its sheet scopes are already validated above.
  const updates: ISetDefinedNameMutationParam[] = [];
  for (const [key, value] of definitions) {
    const name = 'solver_' + key;
    const prior = existing.get(name);
    if (prior && !prior.hidden) throw new Error(`The worksheet already uses "${name}" as a visible defined name.`);
    const formulaOrRefString = isReferenceStrings(value) ? value : '=' + stripEquals(value);
    if (prior?.formulaOrRefString === formulaOrRefString) continue;
    updates.push({
      unitId: book.getId(), localSheetId: sheetId, name: prior?.name ?? name, id: prior?.id ?? crypto.randomUUID(),
      formulaOrRefString, hidden: true, comment: prior?.comment,
    });
  }
  for (const update of updates) {
    if (!api.syncExecuteCommand<ISetDefinedNameMutationParam>(SetDefinedNameCommand.id, update)) {
      throw new Error('The worksheet rejected the Solver model.');
    }
  }
}

function referencesIn(text: string): string[] {
  return (stripEquals(text).match(/(?:'(?:''|[^'])*'|[^,;])+/g) ?? []).map(part => part.trim()).filter(Boolean);
}

export function solverReferences(book: IWorkbookData, baseSheetId: string) {
  const names = definedNames(book);
  const sheetNames = new Map(book.sheetOrder.map(id => [book.sheets[id].name?.toUpperCase(), id]));
  const scopes = new Map<string, string>();
  for (const name of names) {
    scopes.set(JSON.stringify([name.localSheetId ?? SCOPE_WORKBOOK_VALUE_DEFINED_NAME, name.name.toUpperCase()]), stripEquals(name.formulaOrRefString));
  }
  const named = (token: string, sheetId = baseSheetId) => scopes.get(JSON.stringify([sheetId, token.toUpperCase()]))
    ?? scopes.get(JSON.stringify([SCOPE_WORKBOOK_VALUE_DEFINED_NAME, token.toUpperCase()]));

  function address(token: string, sheetId = baseSheetId) {
    if (!isReferenceStrings(token)) return undefined;
    const parsed = deserializeRangeWithSheet(token);
    if (parsed.unitId) throw new Error('Solver cannot evaluate an external workbook reference.');
    const id = parsed.sheetName ? sheetNames.get(parsed.sheetName.toUpperCase()) : sheetId;
    const sheet = id === undefined ? undefined : book.sheets[id];
    const { startRow, endRow, startColumn, endColumn } = parsed.range;
    if (!sheet || !id) throw new Error(`The worksheet in "${token}" could not be found.`);
    const { rows, columns } = localBounds(sheet);
    if (![startRow, endRow, startColumn, endColumn].every(Number.isSafeInteger)
      || startRow < 0 || startColumn < 0 || endRow < startRow || endColumn < startColumn || endRow >= rows || endColumn >= columns) {
      throw new Error(`"${token}" is outside the supported worksheet bounds.`);
    }
    return { sheetId: id, range: parsed.range };
  }

  function cells(text: string, limit: number) {
    const selected = new Map<string, AnalysisCell>();
    const resolving = new Set<string>();
    function expand(selection: string) {
      for (const token of referencesIn(selection)) {
        const found = address(token);
        if (found) {
          const { startRow, endRow, startColumn, endColumn } = found.range;
          if ((endRow - startRow + 1) * (endColumn - startColumn + 1) > limit) throw new Error(`Select up to ${limit} Solver cells.`);
          for (let row = startRow; row <= endRow; row++) for (let column = startColumn; column <= endColumn; column++) {
            const cell = { sheetId: found.sheetId, row, column };
            selected.set(cellKey(cell), cell);
            if (selected.size > limit) throw new Error(`Select up to ${limit} Solver cells.`);
          }
        } else {
          const definition = named(token);
          const key = token.toUpperCase();
          if (!definition || resolving.has(key)) throw new Error(`"${token}" is not a usable Solver cell reference or named range.`);
          resolving.add(key);
          expand(definition);
          resolving.delete(key);
        }
      }
    }
    expand(text);
    if (!selected.size) throw new Error('Choose at least one Solver cell.');
    return [...selected.values()];
  }

  function display(position: AnalysisCell) {
    const name = cellReference(position.row, position.column);
    return position.sheetId === baseSheetId ? name : `${book.sheets[position.sheetId]?.name}!${name}`;
  }

  return { address, named, cells, display };
}
