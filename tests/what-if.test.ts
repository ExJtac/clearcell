import { expect, it } from 'vitest';
import { blankWorkbook } from '../src/model';
import { analyzeWorkbook } from '../src/what-if/analysis';
import { goalSeek } from '../src/what-if/seek';

it('seeks a numeric target through transitive and cross-sheet formulas without changing the source', async () => {
  const book = blankWorkbook();
  const [sheetId] = book.sheetOrder;
  book.sheets[sheetId].name = 'Inputs';
  book.sheets[sheetId].cellData = { 0: { 0: { v: 20 }, 1: { f: '=A1*1.5' } } };
  book.sheetOrder.push('other');
  book.sheets.other = { id: 'other', name: 'Model', rowCount: 100, columnCount: 100, cellData: { 0: { 0: { f: '=Inputs!B1+30' } } } };
  const unchanged = structuredClone(book);
  const result = await analyzeWorkbook(book, {
    kind: 'goal-seek', target: 180,
    changing: { sheetId, row: 0, column: 0 }, formula: { sheetId: 'other', row: 0, column: 0 },
  });
  expect(result).toMatchObject({ kind: 'goal-seek', converged: true });
  if (result.kind !== 'goal-seek') throw new Error('Expected a Goal Seek result.');
  expect(result.best?.input).toBeCloseTo(100, 7);
  expect(result.best?.value).toBeCloseTo(180, 7);
  expect(book).toEqual(unchanged);
});

it('converges to a touching root and refuses to claim convergence across a discontinuity', async () => {
  const touching = await goalSeek(1, 0, async value => (value - 4) ** 2);
  expect(touching.converged).toBe(true);
  expect(touching.best?.input).toBeCloseTo(4, 4);
  const jump = await goalSeek(1, 5, async value => value < 0 ? 0 : 10);
  expect(jump.converged).toBe(false);
});

it('calculates a two-input data table with Excel row and column input orientation', async () => {
  const book = blankWorkbook();
  const [sheetId] = book.sheetOrder;
  book.sheets[sheetId].cellData = {
    0: { 0: { v: 3 }, 1: { v: 7 } },
    3: { 0: { f: '=A1*100+B1' }, 1: { v: 2 }, 2: { v: 5 } },
    4: { 0: { v: 10 } },
    5: { 0: { v: 20 } },
  };
  const result = await analyzeWorkbook(book, {
    kind: 'data-table', sheetId,
    range: { startRow: 3, endRow: 5, startColumn: 0, endColumn: 2 },
    rowInput: { sheetId, row: 0, column: 0 }, columnInput: { sheetId, row: 0, column: 1 },
  });
  expect(result).toEqual({
    kind: 'data-table', range: { startRow: 4, endRow: 5, startColumn: 1, endColumn: 2 },
    values: [[210, 510], [220, 520]],
  });
  expect(book.sheets[sheetId].cellData?.[0]).toEqual({ 0: { v: 3 }, 1: { v: 7 } });
});

it('accepts multiple formulas in one-input row and column data tables', async () => {
  const book = blankWorkbook();
  const [sheetId] = book.sheetOrder;
  book.sheets[sheetId].cellData = {
    0: { 0: { v: 1 } },
    2: { 1: { f: '=A1*2' }, 2: { f: '=A1^2' } },
    3: { 0: { v: 3 } },
    4: { 0: { v: 5 } },
    6: { 1: { v: 3 }, 2: { v: 5 } },
    7: { 0: { f: '=A1*2' } },
    8: { 0: { f: '=A1^2' } },
  };
  const input = { sheetId, row: 0, column: 0 };
  const column = await analyzeWorkbook(book, {
    kind: 'data-table', sheetId, columnInput: input,
    range: { startRow: 2, endRow: 4, startColumn: 0, endColumn: 2 },
  });
  expect(column).toMatchObject({ values: [[6, 9], [10, 25]] });
  const row = await analyzeWorkbook(book, {
    kind: 'data-table', sheetId, rowInput: input,
    range: { startRow: 6, endRow: 8, startColumn: 0, endColumn: 2 },
  });
  expect(row).toMatchObject({ values: [[6, 10], [9, 25]] });
});
