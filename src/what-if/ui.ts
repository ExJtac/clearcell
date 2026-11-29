import type { FUniver } from '@univerjs/core/facade';
import type { FWorkbook, FWorksheet } from '@univerjs/sheets/facade';
import { applyWorksheetWrites, type WorksheetEdit } from '../worksheet-writes';
import type { AnalysisCell, AnalysisRequest } from './analysis';
import { runAnalysis } from './client';
import { bodyCells, dataTablesOn, overlapsTable, tableInputMarker, tableInputs, tableMarker, withoutTableMarker } from './tables';

type Controls = {
  api: FUniver;
  workbook: () => FWorkbook;
  refresh: () => Promise<void>;
  revision: () => number;
  scenarios: () => void | Promise<void>;
  solver: () => void | Promise<void>;
  $: <T extends HTMLElement = HTMLElement>(selector: string) => T;
  action: (selector: string, handler: () => void | Promise<void>) => void;
  panel: (title: string, body: string) => void;
  modal: (title: string, body: string) => void;
  dialog: HTMLDialogElement;
  toast: (message: string) => void;
  escape: (value: unknown) => string;
};

function position(sheet: FWorksheet, value: string): AnalysisCell {
  const address = value.trim();
  if (!/^\$?[a-z]{1,3}\$?[1-9]\d{0,6}$/i.test(address)) throw new Error('Enter a single cell address such as A1.');
  const range = sheet.getRange(address);
  if (range.getRow() >= sheet.getMaxRows() || range.getColumn() >= sheet.getMaxColumns()) throw new Error('A cell address is outside the worksheet.');
  return { sheetId: sheet.getSheetId(), row: range.getRow(), column: range.getColumn() };
}

export function showWhatIf(ui: Controls) {
  const activeBook = ui.workbook();
  const activeSheet = activeBook.getActiveSheet();
  const tables = dataTablesOn(activeSheet.getSheet().getSnapshot());
  ui.panel('What-if analysis', `
    <button id="what-if-seek" class="primary full">Goal Seek</button>
    <p>Find the input that brings a formula to a specified result.</p>
    <button id="what-if-table" class="quiet full">Data table from selection</button>
    <p>Compare formula results across a list or grid of trial values.</p>
    <button id="what-if-scenarios" class="quiet full">Scenario Manager</button>
    <button id="what-if-solver" class="quiet full">Solver</button>
    ${tables.length ? '<h3>Live data tables</h3><button id="what-if-refresh" class="quiet full">Refresh data tables</button>' : ''}
    ${tables.map(({ request }, index) => `<div class="pivot-actions">
      <button id="what-if-select-${index}" class="quiet">${ui.escape(activeSheet.getRange(request.range).getA1Notation())}</button>
      <button id="what-if-remove-${index}" class="quiet">Remove table</button>
    </div>`).join('')}
  `);
  ui.action('#what-if-scenarios', ui.scenarios);
  ui.action('#what-if-solver', ui.solver);
  if (tables.length) ui.action('#what-if-refresh', async () => {
    await ui.refresh();
    ui.toast('Data tables recalculated.');
  });
  tables.forEach((table, index) => {
    ui.action(`#what-if-select-${index}`, () => {
      activeBook.setActiveSheet(activeSheet);
      activeSheet.getRange(table.request.range).activate();
    });
    ui.action(`#what-if-remove-${index}`, () => {
      const data = activeSheet.getSheet().getSnapshot();
      if (!dataTablesOn(data).some(item => item.id === table.id)) throw new Error('The table has changed. Reopen What-if analysis.');
      const writes: WorksheetEdit[] = [...bodyCells(table.request.range), ...tableInputs(table.request)].map(({ row, column }) => ({
        kind: 'custom', row, column, custom: withoutTableMarker(table, data.cellData?.[row]?.[column]),
      }));
      if (!applyWorksheetWrites(ui.api, activeSheet, writes)) throw new Error('The worksheet rejected the edit.');
      showWhatIf(ui);
      ui.toast('Data table removed. The calculated values remain in the worksheet.');
    });
  });
  const text = (id: string) => ui.$<HTMLInputElement>(id).value;
  ui.action('#what-if-seek', () => {
    const book = ui.workbook();
    const sheet = book.getActiveSheet();
    const selected = sheet.getActiveCell()?.getA1Notation() ?? '';
    openAnalysis(ui, book, sheet, 'Goal Seek', `
      <label>Formula cell<input id="seek-formula" value="${ui.escape(selected)}" placeholder="B5" spellcheck="false"></label>
      <label>Target value<input id="seek-target" type="number" step="any"></label>
      <label>Changing cell<input id="seek-input" placeholder="A1" spellcheck="false"></label>
    `, () => {
      const target = text('#seek-target');
      if (!target || !Number.isFinite(Number(target))) throw new Error('Enter a finite target value.');
      const formula = position(sheet, text('#seek-formula'));
      const changing = position(sheet, text('#seek-input'));
      if (formula.row === changing.row && formula.column === changing.column) throw new Error('Choose a changing cell separate from the formula.');
      return { kind: 'goal-seek', formula, changing, target: Number(target) };
    });
  });
  ui.action('#what-if-table', () => {
    const book = ui.workbook();
    const sheet = book.getActiveSheet();
    const selection = sheet.getActiveRange();
    if (!selection) throw new Error('Select the data table range first.');
    const range = selection.getRange();
    if (range.startRow === range.endRow || range.startColumn === range.endColumn) {
      throw new Error('Select at least two rows and two columns, including the formulas and trial values.');
    }
    openAnalysis(ui, book, sheet, 'What-if data table', `
      <p>${ui.escape(sheet.getSheetName())} · ${ui.escape(selection.getA1Notation())}</p>
      <label>Row input cell<input id="what-if-row-input" placeholder="Cell changed by trial values across the top" spellcheck="false"></label>
      <label>Column input cell<input id="what-if-column-input" placeholder="Cell changed by trial values down the left" spellcheck="false"></label>
      <p>With one input, place the formulas beside the trial values. With two inputs, put one formula in the top-left cell.</p>
    `, () => {
      const row = text('#what-if-row-input').trim();
      const column = text('#what-if-column-input').trim();
      if (!row && !column) throw new Error('Enter a row input cell, a column input cell, or both.');
      if (dataTablesOn(sheet.getSheet().getSnapshot()).some(table => overlapsTable(range, table))) {
        throw new Error('Select a range outside the existing data tables.');
      }
      return {
        kind: 'data-table', sheetId: sheet.getSheetId(), range,
        rowInput: row ? position(sheet, row) : undefined, columnInput: column ? position(sheet, column) : undefined,
      };
    });
  });
}

function openAnalysis(ui: Controls, book: FWorkbook, sheet: FWorksheet, title: string, fields: string, makeRequest: () => AnalysisRequest) {
  ui.modal(title, `
    ${fields}
    <div class="pivot-actions">
      <button id="what-if-calculate" class="primary">Calculate</button>
      <button id="what-if-apply" class="quiet" hidden>Apply result</button>
      <button id="what-if-cancel" class="quiet" hidden>Cancel calculation</button>
    </div>
    <p id="what-if-status" role="status"></p>
    <div id="what-if-preview"></div>
  `);
  const calculate = ui.$<HTMLButtonElement>('#what-if-calculate');
  const apply = ui.$<HTMLButtonElement>('#what-if-apply');
  const cancel = ui.$<HTMLButtonElement>('#what-if-cancel');
  const status = ui.$('#what-if-status');
  const preview = ui.$('#what-if-preview');
  let pending: AbortController | undefined;
  let ready: { revision: number; writes: WorksheetEdit[]; message: string } | undefined;
  const active = () => ui.workbook().getId() === book.getId() && ui.workbook().getActiveSheet().getSheetId() === sheet.getSheetId();
  const invalidate = () => { ready = undefined; apply.hidden = true; preview.replaceChildren(); };
  ui.dialog.querySelectorAll('input').forEach(input => input.addEventListener('input', () => {
    pending?.abort();
    invalidate();
    status.textContent = '';
  }));
  ui.dialog.addEventListener('close', () => pending?.abort(), { once: true });

  ui.action('#what-if-cancel', () => pending?.abort());
  ui.action('#what-if-calculate', async () => {
    if (pending) return;
    invalidate();
    if (!active()) throw new Error('Reopen What-if analysis on the active worksheet.');
    const controller = new AbortController();
    pending = controller;
    calculate.disabled = true;
    cancel.hidden = false;
    status.textContent = 'Calculating…';
    try {
      const request = makeRequest();
      const revision = ui.revision();
      const result = await runAnalysis(book.save(), request, controller.signal);
      if (!active() || revision !== ui.revision()) throw new Error('The workbook changed during calculation. Calculate again.');
      if (result.kind === 'goal-seek' && request.kind === 'goal-seek') {
        const best = result.best;
        if (!best) { status.textContent = 'The formula returned no numeric result during the search.'; return; }
        if (!result.converged) {
          status.textContent = `Target was not reached. The closest result was ${formatNumber(best.value)} from input ${formatNumber(best.input)}.`;
          return;
        }
        status.textContent = `Input ${formatNumber(best.input)} gives ${formatNumber(best.value)}.`;
        const { row, column } = request.changing;
        ready = { revision, writes: [{ kind: 'value', row, column, value: best.input }], message: 'Goal Seek result applied.' };
        apply.textContent = 'Apply input';
      } else if (result.kind === 'data-table' && request.kind === 'data-table') {
        status.textContent = 'Review the results before replacing the cells in the table body.';
        const cropped = result.values.length > 12 || result.values[0].length > 10;
        preview.innerHTML = `<div class="pivot-scroll"><table aria-label="Data table preview"><tbody>${result.values.slice(0, 12).map(row =>
          `<tr>${row.slice(0, 10).map(value => `<td>${ui.escape(value ?? '')}</td>`).join('')}</tr>`
        ).join('')}</tbody></table></div>${cropped ? '<p>Preview shows up to 12 rows and 10 columns.</p>' : ''}`;
        const table = { id: crypto.randomUUID(), request };
        const data = sheet.getSheet().getSnapshot();
        const writes: WorksheetEdit[] = result.values.flatMap((values, r) => values.map((value, c) => {
          const row = result.range.startRow + r;
          const column = result.range.startColumn + c;
          return { kind: 'value', row, column, value, custom: tableMarker(table, data.cellData?.[row]?.[column], row, column) };
        }));
        for (const input of tableInputs(request)) {
          const { row, column } = input;
          writes.push({ kind: 'custom', row, column, custom: tableInputMarker(table, data.cellData?.[row]?.[column], input) });
        }
        ready = { revision, writes, message: 'Live data table created.' };
        apply.textContent = 'Create live table';
      }
      apply.hidden = !ready;
    } catch (reason) {
      status.textContent = controller.signal.aborted ? 'Calculation canceled.' : reason instanceof Error ? reason.message : String(reason);
    } finally {
      pending = undefined;
      calculate.disabled = false;
      cancel.hidden = true;
    }
  });
  ui.action('#what-if-apply', () => {
    if (!ready) return;
    if (!active() || ready.revision !== ui.revision()) {
      invalidate();
      status.textContent = 'The workbook changed. Calculate again before applying results.';
      return;
    }
    if (!applyWorksheetWrites(ui.api, sheet, ready.writes)) {
      status.textContent = 'The worksheet rejected the edit. Check protection and permissions.';
      return;
    }
    ui.toast(ready.message);
    ui.dialog.close();
    showWhatIf(ui);
  });
}

function formatNumber(value: number) {
  return Number(value.toPrecision(12)).toString();
}
