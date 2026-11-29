import { CellValueType, LocaleType, Univer, type IRange, type IWorkbookData } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { FormulaCalculationTriggerService, SetTriggerFormulaCalculationStartMutation, UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { SetRangeValuesMutation, UniverSheetsPlugin, type ISetRangeValuesMutationParams } from '@univerjs/sheets';
import SheetsEn from '@univerjs/sheets/locale/en-US';
import { CalculationMode, UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula';
import { UniverSheetsNumfmtPlugin } from '@univerjs/sheets-numfmt';
import '@univerjs/engine-formula/facade';
import '@univerjs/sheets/facade';
import '@univerjs/sheets-formula/facade';
import '@univerjs/sheets-numfmt/facade';
import type { Scalar } from '../analytics';
import { maxDataTableCells, tableBody } from './tables';
import { goalSeek, type GoalSeekResult } from './seek';

export type AnalysisCell = { sheetId: string; row: number; column: number };
type GoalSeekRequest = { kind: 'goal-seek'; formula: AnalysisCell; changing: AnalysisCell; target: number };
export type DataTableRequest = { kind: 'data-table'; sheetId: string; range: IRange; rowInput?: AnalysisCell; columnInput?: AnalysisCell };
export type AnalysisRequest = GoalSeekRequest | DataTableRequest;
export type DataTableResult = { kind: 'data-table'; range: IRange; values: Scalar[][] };
export type AnalysisResult = GoalSeekResult | DataTableResult;

export async function analyzeWorkbook(snapshot: IWorkbookData, request: AnalysisRequest): Promise<AnalysisResult> {
  // Isolate trial cells, formula calculations, permissions, and undo state from the live workbook.
  const engine = new Univer({ locale: LocaleType.EN_US, locales: { [LocaleType.EN_US]: SheetsEn } });
  try {
    engine.registerPlugin(UniverRenderEnginePlugin);
    engine.registerPlugin(UniverFormulaEnginePlugin);
    engine.registerPlugin(UniverDocsPlugin);
    engine.registerPlugin(UniverSheetsPlugin);
    engine.registerPlugin(UniverSheetsFormulaPlugin, { initialFormulaComputing: CalculationMode.NO_CALCULATION });
    engine.registerPlugin(UniverSheetsNumfmtPlugin);
    const api = FUniver.newAPI(engine);
    const book = api.createWorkbook(structuredClone(snapshot));
    // Browser workers have no rendering lifecycle to start the calculation queue.
    engine.__getInjector().get(FormulaCalculationTriggerService).start();
    const formula = api.getFormula();
    const unitId = book.getId();

    function cell(position: AnalysisCell) {
      const sheet = book.getSheetBySheetId(position.sheetId);
      if (!sheet || !Number.isSafeInteger(position.row) || !Number.isSafeInteger(position.column)
        || position.row < 0 || position.column < 0 || position.row >= sheet.getMaxRows() || position.column >= sheet.getMaxColumns()) {
        throw new Error('A cell reference is outside the worksheet.');
      }
      return sheet.getRange(position.row, position.column);
    }

    const valueOf = (position: AnalysisCell): Scalar => {
      const range = cell(position);
      const value = range.getValue();
      return range.getCellData()?.t === CellValueType.BOOLEAN && value !== null ? value === true || value === 1 : value ?? null;
    };
    const initialValue = (position: AnalysisCell) => {
      const range = cell(position);
      if (range.getFormula() || range.isMerged()) throw new Error('Choose an unmerged input cell without a formula.');
      const value = valueOf(position);
      if (value !== null && (typeof value !== 'number' || !Number.isFinite(value))) throw new Error('Changing cells must contain numbers or be blank.');
      return value ?? 0;
    };
    const formulaCell = (position: AnalysisCell) => {
      if (!cell(position).getFormula()) throw new Error('Choose a worksheet cell containing a formula.');
    };

    type Input = { cell: AnalysisCell; value: number };
    async function recalculate(inputs: Input[], full = false) {
      const updates = new Map<string, NonNullable<ISetRangeValuesMutationParams['cellValue']>>();
      const dirtyRanges = inputs.map(({ cell, value }) => {
        const data = updates.get(cell.sheetId) ?? {};
        updates.set(cell.sheetId, data);
        (data[cell.row] ??= {})[cell.column] = { v: value, t: CellValueType.NUMBER };
        return { unitId, sheetId: cell.sheetId, range: { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column } };
      });
      for (const [subUnitId, cellValue] of updates) {
        if (!api.syncExecuteCommand<ISetRangeValuesMutationParams>(SetRangeValuesMutation.id, { unitId, subUnitId, cellValue }, { onlyLocal: true })) {
          throw new Error('A calculation trial could not be written.');
        }
      }
      const remaining = formula.onCalculationResultApplied(4_000);
      try {
        const started = api.syncExecuteCommand(SetTriggerFormulaCalculationStartMutation.id, { dirtyRanges, forceCalculation: full }, { onlyLocal: true });
        if (!started) throw new Error('The calculation engine did not start.');
        await remaining;
      } catch (reason) {
        void remaining.catch(() => {});
        throw reason;
      }
    }

    await recalculate([], true);
    if (request.kind === 'goal-seek') {
      formulaCell(request.formula);
      const start = initialValue(request.changing);
      return await goalSeek(start, request.target, async value => {
        await recalculate([{ cell: request.changing, value }]);
        const result = valueOf(request.formula);
        return typeof result === 'number' ? result : null;
      });
    }

    const { sheetId, range, rowInput, columnInput } = request;
    const lastRow = range.endRow;
    const lastColumn = range.endColumn;
    const rowCount = lastRow - range.startRow;
    const columnCount = lastColumn - range.startColumn;
    const at = (row: number, column: number) => ({ sheetId, row, column });
    if ((!rowInput && !columnInput) || rowCount < 1 || columnCount < 1 || rowCount * columnCount > maxDataTableCells) {
      throw new Error(`Select a what-if table with input headers and up to ${maxDataTableCells} result cells.`);
    }
    for (const position of [rowInput, columnInput]) {
      if (!position) continue;
      if (position.sheetId === sheetId && position.row >= range.startRow && position.row <= range.endRow
        && position.column >= range.startColumn && position.column <= range.endColumn) {
        throw new Error('Select changing cells outside the data table.');
      }
      initialValue(position);
    }
    if (rowInput && columnInput && rowInput.sheetId === columnInput.sheetId
      && rowInput.row === columnInput.row && rowInput.column === columnInput.column) throw new Error('Use different changing cells for the two inputs.');

    const numberAt = (position: AnalysisCell): number => {
      const value = valueOf(position);
      if (typeof value !== 'number' || !Number.isFinite(value)) throw new Error('Enter numeric trial values in the data table headers.');
      return value;
    };
    const rows = Array.from({ length: rowCount }, (_, i) => range.startRow + 1 + i);
    const columns = Array.from({ length: columnCount }, (_, i) => range.startColumn + 1 + i);
    const x = rowInput ? columns.map(column => numberAt(at(range.startRow, column))) : [];
    const y = columnInput ? rows.map(row => numberAt(at(row, range.startColumn))) : [];
    const result: Scalar[][] = rows.map(() => Array<Scalar>(columnCount).fill(null));

    if (rowInput && columnInput) {
      const target = at(range.startRow, range.startColumn);
      formulaCell(target);
      for (const [r, vertical] of y.entries()) for (const [c, horizontal] of x.entries()) {
        await recalculate([{ cell: rowInput, value: horizontal }, { cell: columnInput, value: vertical }]);
        result[r][c] = valueOf(target);
      }
    } else if (columnInput) {
      const targets = columns.map(column => at(range.startRow, column));
      targets.forEach(formulaCell);
      for (const [r, vertical] of y.entries()) {
        await recalculate([{ cell: columnInput, value: vertical }]);
        result[r] = targets.map(valueOf);
      }
    } else if (rowInput) {
      const targets = rows.map(row => at(row, range.startColumn));
      targets.forEach(formulaCell);
      for (const [c, horizontal] of x.entries()) {
        await recalculate([{ cell: rowInput, value: horizontal }]);
        targets.forEach((target, r) => { result[r][c] = valueOf(target); });
      }
    }
    return { kind: 'data-table', range: tableBody(range), values: result };
  } finally {
    engine.dispose();
  }
}
