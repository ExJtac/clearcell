import loadHighs from 'highs';
import type { Affine } from './affine';
import type { SolverSetup } from './model';

export type Bound = { lower: number; upper: number; integer: boolean };
export type LinearRow = { expression: Affine; lower: number; upper: number };
export type Candidate = { status: 'optimal' | 'feasible'; values: number[]; objective?: number }
  | { status: 'infeasible' | 'unbounded' | 'limit' };

export function tightenBound(bound: Bound, lower: number, upper: number) {
  bound.lower = Math.max(bound.lower, lower);
  bound.upper = Math.min(bound.upper, upper);
}

export async function linearSolve(
  setup: SolverSetup,
  objective: Affine,
  rows: LinearRow[],
  domains: Bound[],
  groups: number[][],
  runtime?: ArrayBuffer,
): Promise<Candidate> {
  const variableCount = domains.length;
  const bounds = domains.map(domain => ({ ...domain }));
  const constraints = [...rows];
  if (setup.direction === 'target') {
    constraints.push({ expression: objective, lower: setup.target, upper: setup.target });
  }
  // A permutation is a one-to-one assignment between cells and the integers 1 through N.
  for (const group of groups) {
    const start = bounds.length;
    for (let i = 0; i < group.length * group.length; i++) bounds.push({ lower: 0, upper: 1, integer: true });
    for (const [i, column] of group.entries()) {
      const cell = new Map([[column, 1]]);
      const selection = new Map<number, number>();
      const uses = new Map<number, number>();
      for (let j = 0; j < group.length; j++) {
        const entry = start + i * group.length + j;
        cell.set(entry, -(j + 1));
        selection.set(entry, 1);
        uses.set(start + j * group.length + i, 1);
      }
      constraints.push(
        { expression: { constant: 0, terms: cell }, lower: 0, upper: 0 },
        { expression: { constant: 0, terms: selection }, lower: 1, upper: 1 },
        { expression: { constant: 0, terms: uses }, lower: 1, upper: 1 },
      );
    }
    if (bounds.length > 100_000) throw new Error('The all-different groups require too many assignment variables.');
  }
  if (bounds.some(bound => bound.lower > bound.upper)) return { status: 'infeasible' };

  const wasmModule = runtime ? await WebAssembly.compile(runtime) : undefined;
  // HiGHS 1.16's ESM loader uses Emscripten's instantiation hook. A blob worker has no relative file URL.
  const options = wasmModule ? {
    wasmModule,
    locateFile() { throw new Error('The supplied Solver runtime could not be instantiated.'); },
    instantiateWasm(imports: WebAssembly.Imports, receive: (instance: WebAssembly.Instance, module: WebAssembly.Module) => void) {
      const instance = new WebAssembly.Instance(wasmModule, imports);
      receive(instance, wasmModule);
      return instance.exports;
    },
  } : undefined;
  const highs = await loadHighs(options);
  const { modelStatus, objectiveSense, solutionStatus } = highs.constants;
  const numCols = bounds.length;
  const numRows = constraints.length;
  const starts = [0], indices: number[] = [], values: number[] = [];
  for (const row of constraints) {
    for (const [column, coefficient] of row.expression.terms) {
      indices.push(column);
      values.push(coefficient);
    }
    starts.push(indices.length);
  }
  const model = highs.createModel({
    numCols, numRows,
    sense: setup.direction === 'max' ? objectiveSense.maximize : objectiveSense.minimize,
    offset: setup.direction === 'target' ? 0 : objective.constant,
    colCost: Array.from({ length: numCols }, (_, i) => setup.direction === 'target' ? 0 : objective.terms.get(i) ?? 0),
    colLower: bounds.map(bound => bound.lower),
    colUpper: bounds.map(bound => bound.upper),
    rowLower: constraints.map(row => row.lower - row.expression.constant),
    rowUpper: constraints.map(row => row.upper - row.expression.constant),
    matrix: { format: 'csr', numRows, numCols, starts, indices, values },
    integrality: Int32Array.from(bounds.map(bound => Number(bound.integer))),
  });
  try {
    model.options.set({
      output_flag: false, time_limit: setup.seconds, allow_unbounded_or_infeasible: false,
      primal_feasibility_tolerance: setup.tolerance, mip_feasibility_tolerance: setup.tolerance,
      mip_rel_gap: 0, mip_abs_gap: 0,
    });
    model.run();
    const status = model.getModelStatus();
    if (status === modelStatus.infeasible) return { status: 'infeasible' };
    if (status === modelStatus.unbounded) return { status: 'unbounded' };
    const optimal = status === modelStatus.optimal || status === modelStatus.empty;
    if (!optimal && model.info.get('primal_solution_status') !== solutionStatus.feasible) return { status: 'limit' };
    const values = Array.from(model.getSolution().colValue.slice(0, variableCount), (value, i) => {
      const result = bounds[i].integer ? Math.round(value) : value;
      return result === 0 ? 0 : result;
    });
    return {
      status: optimal ? 'optimal' : 'feasible', values,
      objective: setup.direction === 'target' ? setup.target : model.getObjectiveValue(),
    };
  } finally {
    model.dispose();
  }
}
