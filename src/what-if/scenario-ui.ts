import type { IWorkbookData, IWorksheetData } from '@univerjs/core';
import type { FUniver } from '@univerjs/core/facade';
import type { FWorkbook } from '@univerjs/sheets/facade';
import type { Scalar } from '../analytics';
import { cellReference } from '../xlsx-package';
import { runAnalysis } from './client';
import { applyScenario, saveScenarioCatalog, setupChangingCells, verifyScenarioTarget } from './scenario-edit';
import {
  expandCellRanges, isScenario, maxScenarioInputs, maxScenarioSummaryCells, parseCellRanges, parseScenarioValue,
  positionKey, resolveScenario, scenarioCatalog, scenarioCellValue, scenarioKey, scenarioPositions, scenarioRangeReference, scenarioValueText,
  type Scenario,
} from './scenarios';

type Controls = {
  api: FUniver;
  workbook: () => FWorkbook;
  savedWorkbooks: () => Promise<IWorkbookData[]>;
  revision: () => number;
  $: <T extends HTMLElement = HTMLElement>(selector: string) => T;
  action: (selector: string, handler: () => void | Promise<void>) => void;
  panel: (title: string, body: string) => void;
  modal: (title: string, body: string) => void;
  dialog: HTMLDialogElement;
  toast: (message: string) => void;
  escape: (value: unknown) => string;
  changed: () => void;
  output: (name: string, rows: Scalar[][]) => void;
  pivotOutput: (rows: Scalar[][]) => void;
  back: () => void;
};

export function showScenarios(ui: Controls) {
  const book = ui.workbook();
  const sheet = book.getActiveSheet();
  const snapshot = () => sheet.getSheet().getSnapshot();
  const catalog = () => scenarioCatalog(snapshot());
  const protectedSheet = () => sheet.getWorksheetPermission().isProtected();
  const canManage = () => book.getWorkbookPermission().canEdit() && sheet.getWorksheetPermission().canEdit();
  const visible = catalog().scenarios.filter(scenario => !scenario.hidden || !protectedSheet());
  const stillActive = () => ui.workbook().getId() === book.getId() && ui.workbook().getActiveSheet().getSheetId() === sheet.getSheetId();
  const save = (updated: ReturnType<typeof catalog>) => { saveScenarioCatalog(sheet, updated); ui.changed(); };
  const editable = () => {
    if (!stillActive() || !canManage()) throw new Error('Open Scenario Manager on an editable worksheet.');
  };

  ui.panel('Scenario Manager', `
    <p>${ui.escape(sheet.getSheetName())}</p>
    <div class="pivot-actions">
      <button id="scenario-add" class="primary" ${canManage() ? '' : 'disabled'}>Add scenario</button>
      <button id="scenario-merge" class="quiet" ${canManage() ? '' : 'disabled'}>Merge scenarios</button>
      <button id="scenario-summary" class="quiet" ${visible.length ? '' : 'disabled'}>Summary</button>
    </div>
    ${visible.length ? `<div class="workbook-list">${visible.map((scenario, index) => `
      <section class="scenario-card">
        <h3>${ui.escape(scenario.name)}</h3>
        ${scenario.comment ? `<p>${ui.escape(scenario.comment)}</p>` : ''}
        <p>${scenario.inputs.length} changing ${scenario.inputs.length === 1 ? 'cell' : 'cells'}</p>
        <div class="pivot-actions">
          <button id="scenario-show-${index}" class="quiet" aria-label="Show ${ui.escape(scenario.name)}">Show</button>
          <button id="scenario-edit-${index}" class="quiet" aria-label="Edit ${ui.escape(scenario.name)}" ${canManage() && (!scenario.locked || !protectedSheet()) ? '' : 'disabled'}>Edit</button>
          <button id="scenario-delete-${index}" class="quiet" aria-label="Delete ${ui.escape(scenario.name)}" ${canManage() && (!scenario.locked || !protectedSheet()) ? '' : 'disabled'}>Delete</button>
        </div>
      </section>`).join('')}</div>` : '<p>No scenarios on this worksheet.</p>'}
    <button id="scenario-back" class="quiet full">Back to What-if</button>
  `);
  ui.action('#scenario-back', ui.back);

  function edit(scenario?: Scenario) {
    editable();
    if (scenario?.locked && protectedSheet()) throw new Error('This scenario is locked while the worksheet is protected.');
    const positions = scenarioPositions(snapshot());
    const previous = scenario?.inputs.map(input => ({ ...input, ...(positions.get(input.cellId) ?? {}) })) ?? [];
    const selection = sheet.getActiveRange()?.getA1Notation() ?? '';
    const unresolved = scenario?.inputs.some(input => !positions.get(input.cellId));
    const presets = new Map(previous.map(input => [positionKey(input), input]));
    const addresses = previous.length ? previous.map(input => cellReference(input.row, input.column)).join(', ') : selection;

    ui.modal(scenario ? 'Edit scenario' : 'Add scenario', `
      <label>Scenario name<input id="scenario-name" maxlength="255" value="${ui.escape(scenario?.name ?? '')}"></label>
      <label>Changing cells<input id="scenario-addresses" value="${ui.escape(addresses)}" placeholder="A1, B3:B6" spellcheck="false"></label>
      ${unresolved ? '<p class="compatibility-note">A changing cell was deleted or copied. Review the addresses before saving.</p>' : ''}
      <button id="scenario-load-cells" class="quiet">Load cells</button>
      <div id="scenario-values" class="scenario-values"></div>
      <label>Comment<textarea id="scenario-comment" maxlength="255" rows="2">${ui.escape(scenario?.comment ?? '')}</textarea></label>
      <label class="checkbox-label"><input type="checkbox" id="scenario-locked" ${scenario?.locked ?? true ? 'checked' : ''}> Prevent changes on protected sheets</label>
      <label class="checkbox-label"><input type="checkbox" id="scenario-hidden" ${scenario?.hidden ? 'checked' : ''}> Hide on protected sheets</label>
      <button id="scenario-save" class="primary">Save scenario</button>
      <p id="scenario-edit-error" role="alert" class="compatibility-note" hidden></p>
    `);
    const addressInput = ui.$<HTMLInputElement>('#scenario-addresses');
    const values = ui.$('#scenario-values');
    const feedback = ui.$('#scenario-edit-error');
    let loaded: { row: number; column: number }[] = [];
    const valueFields = () => [...values.querySelectorAll<HTMLInputElement>('input')];
    const draw = () => {
      const bounds = { rowCount: sheet.getMaxRows(), columnCount: sheet.getMaxColumns() };
      const next = expandCellRanges(parseCellRanges(addressInput.value), maxScenarioInputs, bounds);
      if (!next.length) throw new Error('Choose at least one changing cell.');
      const draft = new Map(loaded.map((cell, index) => [positionKey(cell), valueFields()[index].value]));
      values.innerHTML = next.map(cell => {
        const key = positionKey(cell);
        const range = verifyScenarioTarget(sheet, cell.row, cell.column);
        const initial = presets.has(key) ? presets.get(key)!.value : scenarioCellValue(range.getCellData());
        return `<label>${cellReference(cell.row, cell.column)}<input aria-label="Value for ${cellReference(cell.row, cell.column)}" value="${ui.escape(draft.get(key) ?? scenarioValueText(initial))}" maxlength="255"></label>`;
      }).join('') + '<p class="fineprint">Leave a value blank to clear the cell. Begin with an apostrophe to keep a number or formula as text.</p>';
      loaded = next;
    };
    const showErrors = (handler: () => void) => {
      feedback.hidden = true;
      try { handler(); }
      catch (reason) { feedback.textContent = reason instanceof Error ? reason.message : String(reason); feedback.hidden = false; }
    };
    showErrors(draw);
    ui.action('#scenario-load-cells', () => showErrors(draw));
    ui.action('#scenario-save', () => showErrors(() => {
      editable();
      const draft = scenarioFields();
      const current = catalog();
      if (current.scenarios.some(other => other.id !== scenario?.id && scenarioKey(other.name) === scenarioKey(draft.name))) {
        throw new Error('Choose a unique scenario name for this worksheet.');
      }
      const entries = loaded.map(({ row, column }, i) => {
        const old = presets.get(positionKey({ row, column }));
        return { row, column, value: parseScenarioValue(valueFields()[i].value), format: old?.format, deleted: old?.deleted };
      });
      const id = scenario?.id ?? crypto.randomUUID();
      if (!isScenario({ ...draft, id, inputs: entries.map((input, i) => ({ ...input, cellId: String(i) })) })) {
        throw new Error('Enter a name and valid changing cell values.');
      }
      const inputs = setupChangingCells(ui.api, sheet, entries);
      const updated: Scenario = { ...draft, id, inputs };
      save({ ...current, currentId: id, scenarios: scenario ? current.scenarios.map(item => item.id === id ? updated : item) : [...current.scenarios, updated] });
      ui.dialog.close();
      showScenarios(ui);
      ui.toast('Scenario saved.');
    }));

    function scenarioFields() {
      const expected = expandCellRanges(parseCellRanges(addressInput.value), maxScenarioInputs);
      if (expected.map(positionKey).join(',') !== loaded.map(positionKey).join(',') || !loaded.length) {
        throw new Error('Load the changing cells before saving.');
      }
      return {
        name: ui.$<HTMLInputElement>('#scenario-name').value.trim(),
        comment: ui.$<HTMLTextAreaElement>('#scenario-comment').value,
        author: scenario?.author,
        locked: ui.$<HTMLInputElement>('#scenario-locked').checked,
        hidden: ui.$<HTMLInputElement>('#scenario-hidden').checked,
      };
    }
  }

  ui.action('#scenario-add', () => edit());
  visible.forEach((scenario, index) => {
    ui.action(`#scenario-show-${index}`, () => {
      if (!stillActive() || scenario.hidden && protectedSheet()) throw new Error('Reopen Scenario Manager on the active worksheet.');
      applyScenario(ui.api, sheet, scenario);
      save({ ...catalog(), currentId: scenario.id, shownId: scenario.id });
      ui.toast(`Scenario "${scenario.name}" applied. Use Undo to restore the previous values.`);
    });
    ui.action(`#scenario-edit-${index}`, () => edit(scenario));
    ui.action(`#scenario-delete-${index}`, () => {
      editable();
      if (scenario.locked && protectedSheet()) throw new Error('This scenario is locked while the worksheet is protected.');
      ui.modal('Delete scenario', `<p>Delete "${ui.escape(scenario.name)}" from this worksheet?</p><button id="scenario-confirm-delete" class="primary">Delete scenario</button>`);
      ui.action('#scenario-confirm-delete', () => {
        editable();
        const current = catalog();
        save({
          ...current, scenarios: current.scenarios.filter(item => item.id !== scenario.id),
          currentId: current.currentId === scenario.id ? undefined : current.currentId,
          shownId: current.shownId === scenario.id ? undefined : current.shownId,
        });
        ui.dialog.close();
        showScenarios(ui);
      });
    });
  });

  ui.action('#scenario-summary', () => {
    if (!stillActive()) throw new Error('Reopen Scenario Manager on the active worksheet.');
    const initial = catalog().resultRanges?.map(scenarioRangeReference).join(', ') ?? '';
    ui.modal('Scenario summary', `
      <label>Result cells<input id="scenario-results" value="${ui.escape(initial)}" placeholder="D1, E4:E6" spellcheck="false"></label>
      <p class="fineprint">Result cells are optional. The summary compares current values with each saved scenario.</p>
      <button id="scenario-calculate" class="primary">Calculate summary</button>
      <p id="scenario-summary-status" role="status"></p>
      <div id="scenario-summary-preview"></div>
    `);
    const field = ui.$<HTMLInputElement>('#scenario-results');
    const calculate = ui.$<HTMLButtonElement>('#scenario-calculate');
    const status = ui.$('#scenario-summary-status');
    const preview = ui.$('#scenario-summary-preview');
    let pending: AbortController | undefined;
    const invalidate = () => { pending?.abort(); preview.replaceChildren(); };
    field.addEventListener('input', invalidate);
    ui.dialog.addEventListener('close', invalidate, { once: true });
    ui.action('#scenario-calculate', async () => {
      invalidate();
      const controller = new AbortController();
      pending = controller;
      calculate.disabled = true;
      status.textContent = 'Calculating scenarios…';
      try {
        if (!stillActive()) throw new Error('Reopen Scenario Manager on the active worksheet.');
        const ranges = parseCellRanges(field.value);
        const sheetId = sheet.getSheetId();
        const results = expandCellRanges(ranges, maxScenarioSummaryCells, { rowCount: sheet.getMaxRows(), columnCount: sheet.getMaxColumns() })
          .map(cell => ({ ...cell, sheetId }));
        const data = snapshot();
        const positions = scenarioPositions(data);
        const scenarios = visible.map(scenario => resolveScenario(scenario, positions).map(({ row, column, value }) => ({ cell: { sheetId, row, column }, value })));
        const revision = ui.revision();
        const result = await runAnalysis(book.save(), { kind: 'scenario-summary', scenarios, results }, controller.signal);
        if (result.kind !== 'scenario-summary' || !stillActive() || revision !== ui.revision()) {
          throw new Error('The workbook changed during calculation. Calculate again.');
        }
        const scenarioNames = visible.map(scenario => scenario.name);
        const names = new Set(scenarioNames.map(scenarioKey));
        let baseline = 'Current values';
        for (let i = 2; names.has(scenarioKey(baseline)); i++) baseline = `Current values (${i})`;
        const headers = [baseline, ...scenarioNames];
        const rows: Scalar[][] = [
          ['Changing cells', ...headers],
          ...result.changing.map((cell, i) => [cellReference(cell.row, cell.column), ...result.inputs.map(column => column[i])]),
        ];
        if (results.length) {
          rows.push(['Result cells'], ...results.map((cell, i) => [cellReference(cell.row, cell.column), ...result.results.map(column => column[i])]));
        }
        const canPivot = results.length && result.results.every(column => column.every(value => typeof value === 'number' && Number.isFinite(value)));
        const cells = (values: Scalar[], tag: 'th' | 'td') => values.slice(0, 12).map(value => `<${tag}>${ui.escape(value ?? '')}</${tag}>`).join('');
        preview.innerHTML = `<div class="pivot-scroll"><table aria-label="Scenario summary preview">
          <thead><tr>${cells(rows[0], 'th')}</tr></thead>
          <tbody>${rows.slice(1, 31).map(row => `<tr>${cells(row, 'td')}</tr>`).join('')}</tbody>
          </table></div>
          ${rows.length > 31 || rows[0].length > 12 ? '<p>Preview shows the first 30 rows and 12 columns.</p>' : ''}
          <div class="pivot-actions">
            <button id="scenario-create-summary" class="primary">Create summary sheet</button>
            ${canPivot ? '<button id="scenario-create-pivot" class="quiet">Create PivotTable</button>' : ''}
          </div>`;
        status.textContent = '';
        const finish = (create: () => void, message: string) => {
          if (!stillActive() || revision !== ui.revision()) throw new Error('The workbook changed. Calculate the summary again.');
          if (canManage()) save({ ...catalog(), resultRanges: ranges.length ? ranges : undefined });
          create();
          ui.dialog.close();
          ui.toast(message);
        };
        ui.action('#scenario-create-summary', () => finish(() => ui.output('Scenario summary', rows), 'Scenario summary added to a new worksheet.'));
        if (canPivot) ui.action('#scenario-create-pivot', () => finish(() => {
          const data: Scalar[][] = [['Result cell', 'Scenario', 'Value']];
          for (const [index, column] of result.results.entries()) {
            for (const [i, value] of column.entries()) {
              data.push([cellReference(results[i].row, results[i].column), headers[index], value]);
            }
          }
          ui.pivotOutput(data);
        }, 'Scenario PivotTable added to a new worksheet.'));
      } catch (reason) {
        status.textContent = controller.signal.aborted ? '' : reason instanceof Error ? reason.message : String(reason);
      } finally {
        if (pending === controller) pending = undefined;
        calculate.disabled = false;
      }
    });
  });

  ui.action('#scenario-merge', async () => {
    editable();
    const local = book.save();
    const saved = await ui.savedWorkbooks();
    editable();
    const sources = [local, ...saved.filter(other => other.id !== local.id)].flatMap(workbook => workbook.sheetOrder.flatMap(id => {
      if (workbook === local && id === sheet.getSheetId()) return [];
      const source = workbook.sheets[id];
      const scenarios = scenarioCatalog(source).scenarios.filter(scenario => {
        if (workbook !== local) return !scenario.hidden;
        return !scenario.hidden || !book.getSheetBySheetId(id)?.getWorksheetPermission().isProtected();
      });
      return scenarios.length ? [{ name: `${workbook.name} · ${source.name}`, source, scenarios }] : [];
    }));
    if (!sources.length) throw new Error('Save scenarios on another worksheet or in another workbook before merging.');
    merge(sources);
  });

  function merge(sources: { name: string; source: Partial<IWorksheetData>; scenarios: Scenario[] }[]) {
    ui.modal('Merge scenarios', `
      <label>Source worksheet<select id="scenario-merge-source">${sources.map((item, index) => `<option value="${index}">${ui.escape(item.name)}</option>`).join('')}</select></label>
      <div id="scenario-merge-list"></div>
      <p class="fineprint">Changing cells keep their addresses on the destination worksheet.</p>
      <button id="scenario-import-selected" class="primary">Merge selected scenarios</button>
    `);
    const source = ui.$<HTMLSelectElement>('#scenario-merge-source');
    const choices = ui.$('#scenario-merge-list');
    const display = () => {
      choices.innerHTML = sources[Number(source.value)].scenarios.map((scenario, i) =>
        `<label class="checkbox-label"><input type="checkbox" value="${i}" checked> ${ui.escape(scenario.name)}</label>`).join('');
    };
    display();
    source.addEventListener('change', display);
    ui.action('#scenario-import-selected', () => {
      editable();
      const selected = [...choices.querySelectorAll<HTMLInputElement>('input:checked')];
      if (!selected.length) throw new Error('Select at least one scenario.');
      const from = sources[Number(source.value)];
      const positions = scenarioPositions(from.source);
      const current = catalog();
      const names = new Set(current.scenarios.map(scenario => scenarioKey(scenario.name)));
      const entries = selected.map(input => {
        const item = from.scenarios[Number(input.value)];
        const inputs = resolveScenario(item, positions);
        let name = item.name;
        for (let i = 2; names.has(scenarioKey(name)); i++) {
          const suffix = ` (${i})`;
          name = item.name.slice(0, 255 - suffix.length) + suffix;
        }
        names.add(scenarioKey(name));
        return { ...item, name, inputs, id: crypto.randomUUID() };
      });
      const unique = new Map(entries.flatMap(item => item.inputs.map(input => [positionKey(input), input] as const)));
      const assigned = new Map(setupChangingCells(ui.api, sheet, [...unique.values()]).map(input => [positionKey(input), input.cellId]));
      const imported = entries.map(item => ({
        ...item, inputs: item.inputs.map(input => ({ ...input, cellId: assigned.get(positionKey(input))! })),
      }));
      save({ ...current, scenarios: [...current.scenarios, ...imported] });
      ui.dialog.close();
      showScenarios(ui);
      ui.toast(`${imported.length} scenario${imported.length === 1 ? '' : 's'} merged.`);
    });
  }
}
