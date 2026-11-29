import type { IWorkbookData } from '@univerjs/core';
import type { Scalar } from '../../analytics';
import type { AnalysisCell } from '../analysis';
import { affineCompiler, combined } from './affine';
import { linearSolve, tightenBound, type Bound, type LinearRow } from './linear';
import {
  cellKey, literalNumber, maxSolverRows, maxSolverVariables, solverReferences, verifySolverSetup,
  type Measured, type Relation, type SolverRequest, type SolverResult,
} from './model';
import { score, searchSolver } from './search';

type Comparison = Extract<Relation, '<=' | '=' | '>='>;
type Right = { literal: number } | { cells: AnalysisCell[] } | { expression: string };
type ComparisonGroup = { left: AnalysisCell[]; right: Right; relation: Comparison };
type WorkbookEvaluation = {
  initial: (cell: AnalysisCell) => number;
  formula: (cell: AnalysisCell) => string;
  value: (cell: AnalysisCell) => Scalar;
  linearValue: (cell: AnalysisCell) => Scalar;
  trial: (changes: { cell: AnalysisCell; value: number }[], includeTables: boolean) => Promise<void>;
  expressions: (sheetId: string, expressions: string[]) => Promise<(Scalar | Scalar[][])[]>;
};
const validNumber = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value);

export async function solveWorkbook(snapshot: IWorkbookData, request: SolverRequest, workbook: WorkbookEvaluation, runtime?: ArrayBuffer): Promise<SolverResult> {
  const { sheetId, setup } = request;
  verifySolverSetup(setup);
  const refs = solverReferences(snapshot, sheetId);
  const [objective] = refs.cells(setup.objective, 1);
  if (objective.sheetId !== sheetId || !workbook.formula(objective)) throw new Error('The objective must be a formula on the selected worksheet.');
  const variables = refs.cells(setup.variables, maxSolverVariables);
  if (variables.some(variable => variable.sheetId !== sheetId)) throw new Error('Changing cells must be on the selected worksheet.');
  const original = variables.map(workbook.initial);
  const indices = new Map(variables.map((cell, index) => [cellKey(cell), index]));
  const domains: Bound[] = variables.map(() => ({ lower: setup.nonnegative ? 0 : -Infinity, upper: Infinity, integer: false }));
  const permutations: number[][] = [];
  const comparisons: ComparisonGroup[] = [];
  let constraintCount = 0;
  for (const { left, relation, right } of setup.constraints) {
    const cells = refs.cells(left, maxSolverRows);
    constraintCount += cells.length;
    if (constraintCount > maxSolverRows) throw new Error(`Solver supports up to ${maxSolverRows} expanded constraints.`);
    if (relation === '<=' || relation === '=' || relation === '>=') {
      const literal = literalNumber(right.trim().replace(/^=/, ''));
      let expression: Right;
      if (literal !== undefined) {
        expression = { literal };
        for (const cell of cells) {
          const index = indices.get(cellKey(cell));
          if (index !== undefined) tightenBound(domains[index], relation === '<=' ? -Infinity : literal, relation === '>=' ? Infinity : literal);
        }
      } else {
        try { expression = { cells: refs.cells(right, maxSolverRows) }; }
        catch { expression = { expression: right.trim().replace(/^=/, '') }; }
      }
      comparisons.push({ left: cells, relation, right: expression });
      continue;
    }

    const group = cells.map(cell => {
      const index = indices.get(cellKey(cell));
      if (index === undefined) throw new Error('Integer, binary, and all-different constraints must refer to changing cells.');
      return index;
    });
    for (const index of group) {
      const domain = domains[index];
      domain.integer = true;
      if (relation === 'binary') tightenBound(domain, 0, 1);
      if (relation === 'different') tightenBound(domain, 1, group.length);
    }
    if (relation === 'different') permutations.push(group);
  }

  const initialRaw = workbook.value(objective);
  const initial = validNumber(initialRaw) ? initialRaw : null;
  const failure = (status: 'infeasible' | 'unbounded' | 'limit'): SolverResult => ({ kind: 'solver', initial, status });
  const expressions = [...new Set(comparisons.flatMap(({ right }) => 'expression' in right ? [right.expression] : []))];

  async function measure(values: number[]) {
    await workbook.trial(variables.map((cell, i) => ({ cell, value: values[i] })), setup.method !== 'linear');
    const target = workbook.value(objective);
    if (!validNumber(target)) return null;
    const computed = expressions.length ? await workbook.expressions(sheetId, expressions) : [];
    const byExpression = new Map(expressions.map((expression, i) => [expression, computed[i]]));
    const activities: Measured['activities'] = [];
    for (const { left, right, relation } of comparisons) {
      const value = 'expression' in right ? byExpression.get(right.expression) : undefined;
      if ('expression' in right && value === undefined) throw new Error('A Solver constraint formula returned no value.');
      const rhs = 'literal' in right ? [right.literal] : 'cells' in right ? right.cells.map(workbook.value) : [value].flat(2);
      if (rhs.length !== 1 && rhs.length !== left.length) throw new Error('The right side of a constraint must be one value or match the number of cells on the left.');
      for (const [i, cell] of left.entries()) {
        const a = workbook.value(cell) ?? 0;
        const b = rhs[rhs.length === 1 ? 0 : i] ?? 0;
        if (!validNumber(a) || !validNumber(b)) return null;
        activities.push({ label: refs.display(cell), left: a, right: b, relation });
      }
    }
    return { objective: target, activities };
  }

  let candidate;
  if (setup.method === 'linear') {
    const compiler = affineCompiler(refs, variables, cell => ({ formula: workbook.formula(cell), value: workbook.linearValue(cell) }));
    try {
      const goal = compiler.cell(objective);
      const rows: LinearRow[] = comparisons.flatMap(({ left, relation, right }) => {
        const rhs = 'literal' in right ? [right.literal] : 'cells' in right ? right.cells.map(compiler.cell) : compiler.expression(right.expression, sheetId);
        if (rhs.length !== 1 && rhs.length !== left.length) throw new Error('The right side of a constraint must be one value or match the number of cells on the left.');
        return left.map((cell, i) => {
          const other = rhs[rhs.length === 1 ? 0 : i];
          const lhs = compiler.cell(cell);
          const expression = typeof other === 'number' ? { ...lhs, constant: lhs.constant - other } : combined(lhs, other, -1);
          return { expression, lower: relation === '<=' ? -Infinity : 0, upper: relation === '>=' ? Infinity : 0 };
        });
      });
      candidate = await linearSolve(setup, goal, rows, domains, permutations, runtime);
    } finally {
      compiler.dispose();
    }
  } else candidate = await searchSolver(setup, original, domains, permutations, measure);

  if (!('values' in candidate)) return failure(candidate.status);
  const values = candidate.values;
  const solution = await measure(values);
  if (!solution || !score(setup, solution).feasible
    || candidate.objective !== undefined && Math.abs(candidate.objective - solution.objective) > setup.tolerance + Math.abs(solution.objective) * 1e-12) {
    throw new Error('The candidate did not match the worksheet calculation. Check the formulas and constraints or choose a nonlinear method.');
  }
  return {
    kind: 'solver', status: candidate.status, initial, solution,
    variables: variables.map((cell, i) => ({ ...cell, value: values[i], original: original[i] })),
  };
}
