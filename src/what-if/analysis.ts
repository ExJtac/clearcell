import { ClearcellTablesPlugin } from '../workbook-tables';
import { ClearcellSpillPlugin } from '../formulas/spill';
import { ClearcellWorksheetFunctionsPlugin } from '../formulas/worksheet-functions';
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
import { scalarCellData } from '../worksheet-writes';
import { maxScenarioInputs, maxScenarioSummaryCells, scenarioCellValue } from './scenarios';
import { solveWorkbook } from './solver/run';
import type { SolverRequest, SolverResult } from './solver/model';
import { hasDataTableMarker, maxDataTableCells, tableBody, workbookDataTables } from './tables';
import { goalSeek, type GoalSeekResult } from './seek';

export type AnalysisCell = { sheetId: string; row: number; column: number };
type GoalSeekRequest = { kind: 'goal-seek'; formula: AnalysisCell; changing: AnalysisCell; target: number };
export type DataTableRequest = { kind: 'data-table'; sheetId: string; range: IRange; rowInput?: AnalysisCell; columnInput?: AnalysisCell };
type TrialInput = { cell: AnalysisCell; value: Scalar };
export type ScenarioSummaryRequest = { kind: 'scenario-summary'; scenarios: TrialInput[][]; results: AnalysisCell[] };
export type AnalysisRequest = GoalSeekRequest | DataTableRequest | ScenarioSummaryRequest | SolverRequest;
export type DataTableResult = { kind: 'data-table'; range: IRange; values: Scalar[][] };
export type ScenarioSummaryResult = { kind: 'scenario-summary'; changing: AnalysisCell[]; inputs: Scalar[][]; results: Scalar[][] };
export type AnalysisResult = GoalSeekResult | DataTableResult | ScenarioSummaryResult | SolverResult;

export async function analyzeWorkbook(snapshot: IWorkbookData, request: AnalysisRequest, runtime?: ArrayBuffer): Promise<AnalysisResult> {
  // Isolate trial cells, formula calculations, permissions, and undo state from the live workbook.
  const engine = new Univer({ locale: LocaleType.EN_US, locales: { [LocaleType.EN_US]: SheetsEn } });
  try {
    engine.registerPlugin(UniverRenderEnginePlugin);
    engine.registerPlugin(UniverFormulaEnginePlugin);
    engine.registerPlugin(UniverDocsPlugin);
    engine.registerPlugin(UniverSheetsPlugin);
    engine.registerPlugin(UniverSheetsFormulaPlugin, { initialFormulaComputing: CalculationMode.NO_CALCULATION });
    engine.registerPlugin(UniverSheetsNumfmtPlugin);
    engine.registerPlugin(ClearcellTablesPlugin);
    engine.registerPlugin(ClearcellSpillPlugin);
    engine.registerPlugin(ClearcellWorksheetFunctionsPlugin);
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
    const inputCell = (position: AnalysisCell) => {
      const range = cell(position);
      if (range.getFormula() || range.isMerged()) throw new Error('Choose an unmerged input cell without a formula.');
      return range;
    };
    const initialValue = (position: AnalysisCell) => {
      inputCell(position);
      const value = valueOf(position);
      if (value !== null && (typeof value !== 'number' || !Number.isFinite(value))) throw new Error('Changing cells must contain numbers or be blank.');
      return value ?? 0;
    };
    const formulaCell = (position: AnalysisCell) => {
      if (!cell(position).getFormula()) throw new Error('Choose a worksheet cell containing a formula.');
    };

    async function recalculate(inputs: TrialInput[], full = false) {
      const updates = new Map<string, NonNullable<ISetRangeValuesMutationParams['cellValue']>>();
      const dirtyRanges = inputs.map(({ cell, value }) => {
        const data = updates.get(cell.sheetId) ?? {};
        updates.set(cell.sheetId, data);
        (data[cell.row] ??= {})[cell.column] = scalarCellData(value);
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

    if (request.kind === 'solver') {
      const tables = request.setup.method === 'linear' ? [] : workbookDataTables(snapshot);
      await recalculateLiveTables(tables);
      return await solveWorkbook(snapshot, request, {
        initial: position => {
          if (hasDataTableMarker(cell(position).getCellData())) throw new Error('Choose changing cells outside data table results.');
          return initialValue(position);
        },
        formula: position => cell(position).getFormula(),
        value: valueOf,
        linearValue: position => {
          if (hasDataTableMarker(cell(position).getCellData())) throw new Error('A data table result requires a nonlinear Solver method.');
          return valueOf(position);
        },
        trial: async (changes, includeTables) => {
          await recalculate(changes);
          if (includeTables) await recalculateLiveTables(tables);
        },
        expressions: async (sheetId, expressions) => {
          const computed = await formula.executeFormulas({ [unitId]: { [sheetId]: { 0: { 0: expressions.map(input => '=' + input) } } } });
          const results = computed[unitId]?.[sheetId]?.[0]?.[0];
          if (!results || results.length !== expressions.length) throw new Error('Solver could not calculate a constraint formula.');
          return results.map(result => result.value ?? null);
        },
      }, runtime);
    }

    if (request.kind === 'scenario-summary') {
      const { scenarios, results } = request;
      if (!scenarios.length || scenarios.some(inputs => !inputs.length || inputs.length > maxScenarioInputs)
        || results.length > maxScenarioSummaryCells) throw new Error('The scenario summary contains an invalid selection.');
      const key = ({ sheetId, row, column }: AnalysisCell) => JSON.stringify([sheetId, row, column]);
      const originals = new Map<string, TrialInput>();
      for (const inputs of scenarios) {
        for (const trial of inputs) {
          const id = key(trial.cell);
          if (!originals.has(id)) originals.set(id, { cell: trial.cell, value: scenarioCellValue(inputCell(trial.cell).getCellData()) });
        }
      }
      const liveTables = results.length ? workbookDataTables(snapshot) : [];
      const changing = [...originals.values()].map(trial => trial.cell);
      const inputColumns = [[...originals.values()].map(trial => trial.value)];
      await recalculateLiveTables(liveTables);
      const resultColumns = [results.map(valueOf)];
      let previous: TrialInput[] = [];
      for (const trials of scenarios) {
        const current = new Map(trials.map(trial => [key(trial.cell), trial]));
        const restored = previous.filter(trial => !current.has(key(trial.cell))).map(trial => originals.get(key(trial.cell))!);
        await recalculate([...restored, ...trials]);
        await recalculateLiveTables(liveTables);
        inputColumns.push([...originals.entries()].map(([id, initial]) => current.has(id) ? current.get(id)!.value : initial.value));
        resultColumns.push(results.map(valueOf));
        previous = trials;
      }
      return { kind: 'scenario-summary', changing, inputs: inputColumns, results: resultColumns };
    }

    return await evaluateDataTable(request);

    async function recalculateLiveTables(liveTables: ReturnType<typeof workbookDataTables>) {
      if (!liveTables.length) return;
      for (let pass = 0; pass <= liveTables.length; pass++) {
        let changed = false;
        for (const { request } of liveTables) {
          const restore = [request.rowInput, request.columnInput]
            .flatMap(cell => cell ? [{ cell, value: valueOf(cell) }] : []);
          const table = await evaluateDataTable(request);
          const writes = table.values.flatMap((row, r) => row.flatMap((value, c) => {
            const cell = { sheetId: request.sheetId, row: table.range.startRow + r, column: table.range.startColumn + c };
            return value === valueOf(cell) ? [] : [{ cell, value }];
          }));
          changed ||= writes.length > 0;
          await recalculate([...restore, ...writes]);
        }
        if (!changed || liveTables.length === 1) return;
      }
      throw new Error('The workbook data tables did not settle during the calculation.');
    }

    async function evaluateDataTable(request: DataTableRequest): Promise<DataTableResult> {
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
    }
  } finally {
    engine.dispose();
  }
}
