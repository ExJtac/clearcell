import { CellValueType, CommandType, type ICellData } from '@univerjs/core';
import type { FUniver } from '@univerjs/core/facade';
import { SetRangeValuesMutation, type ISetRangeValuesMutationParams } from '@univerjs/sheets';
import type { FWorkbook } from '@univerjs/sheets/facade';
import { runAnalysis } from './client';
import { hasDataTableMarker, workbookDataTables } from './tables';

export function watchDataTables(api: FUniver, book: FWorkbook, reportError: (error: unknown) => void) {
  let hasTables = workbookDataTables(book.save()).length > 0;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let pending: { controller: AbortController; task: Promise<void> } | undefined;
  let closed = false;

  function refresh(): Promise<void> {
    clearTimeout(timer);
    timer = undefined;
    if (closed || !hasTables) return Promise.resolve();
    if (pending) return pending.task;
    const controller = new AbortController();
    const task = calculate(controller.signal).finally(() => {
      if (pending?.controller === controller) pending = undefined;
    });
    pending = { controller, task };
    return task;
  }

  async function calculate(signal: AbortSignal) {
    const snapshot = book.save();
    const tables = workbookDataTables(snapshot);
    hasTables = tables.length > 0;
    const errors: string[] = [];
    for (const table of tables) {
      const { sheetId } = table.request;
      try {
        const result = await runAnalysis(snapshot, table.request, signal);
        signal.throwIfAborted();
        if (result.kind !== 'data-table') throw new Error('The workbook calculation returned an unexpected result.');
        const cellValue: NonNullable<ISetRangeValuesMutationParams['cellValue']> = {};
        const sheet = snapshot.sheets[sheetId];
        for (const [r, row] of result.values.entries()) {
          for (const [c, value] of row.entries()) {
            const rowIndex = result.range.startRow + r;
            const columnIndex = result.range.startColumn + c;
            const current = sheet.cellData?.[rowIndex]?.[columnIndex];
            const type = typeof value === 'number' ? CellValueType.NUMBER : typeof value === 'boolean' ? CellValueType.BOOLEAN
              : typeof value === 'string' ? CellValueType.STRING : null;
            if ((current?.v ?? null) === value && (current?.t ?? null) === type) continue;
            (cellValue[rowIndex] ??= {})[columnIndex] = { v: value, t: type };
          }
        }
        if (Object.keys(cellValue).length && !api.syncExecuteCommand<ISetRangeValuesMutationParams>(
          SetRangeValuesMutation.id, { unitId: book.getId(), subUnitId: sheetId, cellValue }, { clearcellDataTableRefresh: true },
        )) throw new Error('The worksheet rejected the recalculated values.');
      } catch (error) {
        if (signal.aborted) return;
        errors.push(error instanceof Error ? error.message : String(error));
      }
    }
    if (errors.length) throw new Error(`Data table refresh failed. ${errors.join(' ')}`);
  }

  function schedule() {
    pending?.controller.abort();
    pending = undefined;
    clearTimeout(timer);
    timer = setTimeout(() => { void refresh().catch(reportError); }, 200);
  }

  const listener = api.addEvent(api.Event.CommandExecuted, event => {
    if (event.type !== CommandType.MUTATION || event.options?.applyFormulaCalculationResult || event.options?.clearcellDataTableRefresh) return;
    const params = event.params as Partial<ISetRangeValuesMutationParams> | undefined;
    if (params?.unitId !== book.getId()) return;
    if (!hasTables && event.id === SetRangeValuesMutation.id) {
      hasTables = Object.values(params.cellValue ?? {}).some(row => Object.values(row as Record<string, ICellData | null>).some(hasDataTableMarker));
    }
    if (hasTables) schedule();
  });
  if (hasTables) schedule();
  return {
    refresh,
    async settle() {
      while (timer !== undefined || pending) {
        await refresh().catch(reportError);
      }
    },
    dispose() {
      closed = true;
      clearTimeout(timer);
      timer = undefined;
      pending?.controller.abort();
      pending = undefined;
      listener.dispose();
    },
  };
}
