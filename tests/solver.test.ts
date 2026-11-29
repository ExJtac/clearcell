import { expect, it } from 'vitest';
import { blankWorkbook } from '../src/model';
import { analyzeWorkbook } from '../src/what-if/analysis';
import { defaultSolver, type SolverSetup } from '../src/what-if/solver/model';
import type { ICellData } from '@univerjs/core';

function fixture(cells: Record<number, Record<number, ICellData>>) {
  const book = blankWorkbook();
  const [sheetId] = book.sheetOrder;
  book.sheets[sheetId].cellData = cells;
  return { book, sheetId, solve: (setup: SolverSetup) => analyzeWorkbook(book, { kind: 'solver', sheetId, setup }) };
}

it('solves workbook-dependent linear and integer models and verifies the candidate without changing the source', async () => {
  const { book, solve } = fixture({
    0: { 0: { v: 0 }, 1: { v: 0 }, 2: { f: '=SUMPRODUCT(A1:B1,A2:B2)' } },
    1: { 0: { v: 30 }, 1: { v: 50 }, 2: { f: '=A1+2*B1' } },
    2: { 2: { f: '=2*A1+B1' } },
  });
  const before = structuredClone(book);
  const model = defaultSolver('C1', 'A1:B1');
  model.constraints = [
    { left: 'C2', relation: '<=', right: '40' },
    { left: 'C3', relation: '<=', right: '=2*25' },
    { left: 'A1:B1', relation: 'integer', right: '' },
  ];
  const solution = await solve(model);
  expect(solution).toMatchObject({
    kind: 'solver', status: 'optimal', variables: [{ value: 20 }, { value: 10 }], solution: { objective: 1100 },
  });
  expect(book).toEqual(before);
});

it('distinguishes infeasible, unbounded, target, and nonlinear-objective models', async () => {
  const { solve, book, sheetId } = fixture({ 0: { 0: { v: 1 }, 1: { f: '=2*A1' } } });
  const model = defaultSolver('B1', 'A1');
  expect(await solve(model)).toMatchObject({ status: 'unbounded' });
  expect(await solve({ ...model, constraints: [
    { left: 'A1', relation: '>=', right: '3' }, { left: 'A1', relation: '<=', right: '2' },
  ] })).toMatchObject({ status: 'infeasible' });
  expect(await solve({ ...model, direction: 'target', target: 11 })).toMatchObject({
    status: 'optimal', variables: [{ value: 5.5 }], solution: { objective: 11 },
  });
  book.sheets[sheetId].cellData![0][1] = { f: '=A1*A1' };
  await expect(solve(model)).rejects.toThrow(/nonlinear/i);
});

it('supports binary switches and all-different permutations', async () => {
  const { solve } = fixture({ 0: { 0: { v: 0 }, 1: { v: 0 }, 2: { v: 0 }, 3: { f: '=A1+10*B1+100*C1' } } });
  const model = { ...defaultSolver('D1', 'A1:C1'), direction: 'min' as const };
  expect(await solve({ ...model, constraints: [{ left: 'A1:C1', relation: 'different', right: '' }] })).toMatchObject({
    status: 'optimal', solution: { objective: 123 }, variables: [{ value: 3 }, { value: 2 }, { value: 1 }],
  });
  expect(await solve({ ...model, constraints: [
    { left: 'A1:C1', relation: 'binary', right: '' }, { left: 'D1', relation: '>=', right: '6' },
  ] })).toMatchObject({
    status: 'optimal', solution: { objective: 10 }, variables: [{ value: 0 }, { value: 1 }, { value: 0 }],
  });
});

it('finds feasible local and evolutionary solutions for nonlinear formulas with worksheet constraints', async () => {
  const { solve } = fixture({
    0: { 0: { v: 2 }, 1: { v: 4 }, 2: { f: '=0-(A1-3)^2-(B1-2)^2' }, 3: { f: '=A1+B1' } },
  });
  for (const method of ['nonlinear', 'evolutionary'] as const) {
    const result = await solve({ ...defaultSolver('C1', 'A1:B1'), method, constraints: [
      { left: 'D1', relation: '<=', right: '6' },
      { left: 'A1:B1', relation: '<=', right: '7' },
    ] });
    expect(result.kind === 'solver' && 'solution' in result && result.solution.objective).toBeCloseTo(0, 5);
  }
}, 30_000);
