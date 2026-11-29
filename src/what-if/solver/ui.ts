import type { FUniver } from '@univerjs/core/facade';
import type { FWorkbook } from '@univerjs/sheets/facade';
import type { Scalar } from '../../analytics';
import { applyWorksheetWrites } from '../../worksheet-writes';
import { cellReference } from '../../xlsx-package';
import { runAnalysis } from '../client';
import { saveScenarioCatalog, setupChangingCells, verifyScenarioTarget } from '../scenario-edit';
import { maxScenarioInputs, scenarioCatalog, scenarioKey } from '../scenarios';
import { constraintViolation } from './search';
import { defaultSolver, maxSolverSeconds, readSolverSetup, relations, saveSolverSetup, verifySolverSetup, type Relation, type SolverSetup } from './model';

export type SolverControls = {
  api: FUniver;
  workbook: () => FWorkbook;
  revision: () => number;
  $: <T extends HTMLElement = HTMLElement>(selector: string) => T;
  action: (selector: string, handler: () => void | Promise<void>) => void;
  modal: (title: string, body: string) => void;
  dialog: HTMLDialogElement;
  toast: (message: string) => void;
  escape: (value: unknown) => string;
  changed: () => void;
  output: (name: string, rows: Scalar[][]) => void;
};

const labels: Record<Relation, string> = {
  '<=': '≤', '=': '=', '>=': '≥', integer: 'Integer', binary: 'Binary', different: 'All different',
};
const displayNumber = (value: number) => Number(value.toPrecision(12)).toString();

export function showSolver(ui: SolverControls) {
  const book = ui.workbook();
  const sheet = book.getActiveSheet();
  const unitId = book.getId();
  const sheetId = sheet.getSheetId();
  const active = () => ui.workbook().getId() === unitId && ui.workbook().getActiveSheet().getSheetId() === sheetId;
  let message = '';
  let model = defaultSolver(sheet.getActiveCell()?.getA1Notation() ?? '');
  try { model = readSolverSetup(book.save(), sheetId) ?? model; }
  catch (reason) { message = reason instanceof Error ? reason.message : String(reason); }
  const choose = (options: Record<string, string>, selected: string) => Object.entries(options)
    .map(([value, label]) => `<option value="${ui.escape(value)}"${selected === value ? ' selected' : ''}>${label}</option>`).join('');

  ui.modal('Solver', `
    <p>${ui.escape(sheet.getSheetName())}</p>
    <div class="solver-fields">
      <label>Objective cell<input id="solver-objective" value="${ui.escape(model.objective)}" placeholder="F10" spellcheck="false"></label>
      <label>Optimize for<select id="solver-direction">${choose({ max: 'Maximum', min: 'Minimum', target: 'Target value' }, model.direction)}</select></label>
    </div>
    <label id="solver-target-label"${model.direction === 'target' ? '' : ' hidden'}>Target value<input id="solver-target" type="number" step="any" value="${model.target}"></label>
    <label>Changing cells<input id="solver-variables" value="${ui.escape(model.variables)}" placeholder="B2:B6, D4" spellcheck="false"></label>
    <div class="solver-fields">
      <label>Method<select id="solver-method">${choose({ linear: 'Simplex and integer', nonlinear: 'Nonlinear search', evolutionary: 'Evolutionary search' }, model.method)}</select></label>
      <label class="checkbox-label"><input id="solver-nonnegative" type="checkbox"${model.nonnegative ? ' checked' : ''}> Keep changing values nonnegative</label>
    </div>
    <section aria-label="Constraints">
      <div class="solver-heading"><h2>Constraints</h2><button id="solver-add-row" class="quiet">Add constraint</button></div>
      <div id="solver-constraint-list"></div>
    </section>
    <details>
      <summary>Calculation options</summary>
      <div class="solver-fields">
        <label>Constraint precision<input id="solver-tolerance" type="number" step="any" min="0.0000000001" max="0.01" value="${model.tolerance}"></label>
        <label>Time limit in seconds<input id="solver-seconds" type="number" min="1" max="${maxSolverSeconds}" value="${model.seconds}"></label>
      </div>
    </details>
    <div class="pivot-actions solver-run-actions">
      <button id="solver-calculate" class="primary">Solve</button>
      <button id="solver-save" class="quiet">Save model</button>
      <button id="solver-cancel" class="quiet" hidden>Cancel calculation</button>
    </div>
    <p id="solver-status" role="status">${ui.escape(message)}</p>
    <div id="solver-results"></div>
  `);
  const list = ui.$('#solver-constraint-list');
  const target = ui.$('#solver-target-label');
  const calculate = ui.$<HTMLButtonElement>('#solver-calculate');
  const cancel = ui.$<HTMLButtonElement>('#solver-cancel');
  const status = ui.$('#solver-status');
  const preview = ui.$('#solver-results');
  let pending: AbortController | undefined;

  function invalidate() {
    pending?.abort();
    preview.replaceChildren();
    status.textContent = '';
  }

  function addConstraint(constraint: SolverSetup['constraints'][number] = { left: '', relation: '<=', right: '' }) {
    const row = document.createElement('div');
    row.className = 'solver-constraint';
    row.innerHTML = `
      <label>Cell or range<input class="solver-left" value="${ui.escape(constraint.left)}" placeholder="D2:D5" spellcheck="false"></label>
      <label>Relationship<select class="solver-relation">${choose(Object.fromEntries(relations.map(relation => [relation, labels[relation]])), constraint.relation)}</select></label>
      <label class="solver-right-label">Right-hand side<input class="solver-right" value="${ui.escape(constraint.right)}" placeholder="100 or F2:F5" spellcheck="false"></label>
      <button class="quiet solver-remove" type="button" aria-label="Remove constraint">×</button>
    `;
    list.append(row);
    const relation = row.querySelector<HTMLSelectElement>('.solver-relation')!;
    const input = row.querySelector<HTMLInputElement>('.solver-right')!;
    const update = () => { input.disabled = !['<=', '=', '>='].includes(relation.value); };
    update();
    relation.addEventListener('change', update);
    row.querySelector<HTMLButtonElement>('.solver-remove')!.onclick = () => { row.remove(); invalidate(); };
  }

  model.constraints.forEach(addConstraint);
  ui.action('#solver-add-row', () => { addConstraint(); invalidate(); list.lastElementChild?.querySelector('input')?.focus(); });
  ui.$('#solver-direction').addEventListener('change', event => { target.hidden = (event.target as HTMLSelectElement).value !== 'target'; });
  ui.dialog.addEventListener('close', () => pending?.abort(), { once: true });
  ui.dialog.querySelector('#dialog-content')?.addEventListener('input', event => {
    if (!preview.contains(event.target as Node)) invalidate();
  });
  ui.action('#solver-cancel', () => pending?.abort());

  function settings(): SolverSetup {
    const val = (selector: string) => ui.$<HTMLInputElement | HTMLSelectElement>(selector).value.trim();
    const direction = val('#solver-direction') as SolverSetup['direction'];
    const result: SolverSetup = {
      objective: val('#solver-objective'), variables: val('#solver-variables'),
      direction, target: direction === 'target' && !val('#solver-target') ? NaN : Number(val('#solver-target')),
      method: val('#solver-method') as SolverSetup['method'],
      nonnegative: ui.$<HTMLInputElement>('#solver-nonnegative').checked,
      seconds: Number(val('#solver-seconds')), tolerance: Number(val('#solver-tolerance')),
      constraints: [...list.children].map(row => ({
        left: row.querySelector<HTMLInputElement>('.solver-left')!.value.trim(),
        relation: row.querySelector<HTMLSelectElement>('.solver-relation')!.value as Relation,
        right: row.querySelector<HTMLInputElement>('.solver-right')!.value.trim(),
      })),
    };
    verifySolverSetup(result);
    return result;
  }

  ui.action('#solver-save', () => {
    if (!active()) throw new Error('Reopen Solver on the active worksheet.');
    saveSolverSetup(ui.api, book, sheet, settings());
    ui.changed();
    ui.toast('Solver model saved.');
    invalidate();
  });

  ui.action('#solver-calculate', async () => {
    if (pending) return;
    const controller = new AbortController();
    pending = controller;
    preview.replaceChildren();
    calculate.disabled = true;
    cancel.hidden = false;
    status.textContent = 'Solving…';
    try {
      if (!active()) throw new Error('Reopen Solver on the active worksheet.');
      const setup = settings();
      const revision = ui.revision();
      const result = await runAnalysis(book.save(), { kind: 'solver', sheetId, setup }, controller.signal);
      if (result.kind !== 'solver' || !active() || revision !== ui.revision()) {
        throw new Error('The workbook changed during calculation. Solve again.');
      }
      if (!('solution' in result)) {
        status.textContent = result.status === 'infeasible' ? 'The constraints have no feasible solution.'
          : result.status === 'unbounded' ? 'The objective is unbounded. Add constraints that limit it.'
          : 'Solver reached its calculation limit without a verified result.';
        return;
      }
      status.textContent = `${result.status === 'optimal' ? 'Optimal solution' : 'Feasible candidate'} · Objective ${displayNumber(result.solution.objective)}`;
      const address = ({ row, column }: { row: number; column: number }) => cellReference(row, column);
      preview.innerHTML = `
        <div class="pivot-scroll"><table aria-label="Solver candidate">
          <thead><tr><th>Changing cell</th><th>Before</th><th>After</th></tr></thead>
          <tbody>${result.variables.map(cell => `<tr><th>${address(cell)}</th><td>${displayNumber(cell.original)}</td><td>${displayNumber(cell.value)}</td></tr>`).join('')}</tbody>
        </table></div>
        <div class="pivot-actions solver-run-actions">
          <button id="solver-apply" class="primary">Apply solution</button>
          <button id="solver-report" class="quiet">Create answer report</button>
        </div>
        ${result.variables.length <= maxScenarioInputs ? '<label>Scenario name<input id="solver-scenario-name" maxlength="255"></label><button id="solver-scenario" class="quiet">Save solution as scenario</button>' : ''}
      `;

      const checkCurrent = () => {
        if (!active() || revision !== ui.revision()) throw new Error('The workbook changed after solving. Solve again before using this result.');
      };
      ui.action('#solver-apply', () => {
        checkCurrent();
        const permission = sheet.getWorksheetPermission();
        for (const { row, column } of result.variables) {
          verifyScenarioTarget(sheet, row, column);
          if (!permission.canEditCell(row, column)) throw new Error(`Cell ${cellReference(row, column)} is protected.`);
        }
        if (!applyWorksheetWrites(ui.api, sheet, result.variables.map(({ row, column, value }) => ({ kind: 'value', row, column, value })))) {
          throw new Error('The worksheet rejected the Solver solution.');
        }
        ui.dialog.close();
        ui.toast('Solver solution applied. Use Undo to restore the previous values.');
      });
      ui.action('#solver-report', () => {
        checkCurrent();
        ui.output('Solver answer report', [
          ['Objective', 'Before', 'After'], [setup.objective, result.initial, result.solution.objective], [],
          ['Changing cell', 'Before', 'After'],
          ...result.variables.map(variable => [address(variable), variable.original, variable.value]),
          [], ['Constraint cell', 'Value', 'Relation', 'Limit', 'Violation'],
          ...result.solution.activities.map(activity => [activity.label, activity.left, labels[activity.relation], activity.right, constraintViolation(activity)]),
        ]);
        ui.dialog.close();
        ui.toast('Solver answer report added to a new worksheet.');
      });
      if (result.variables.length <= maxScenarioInputs) ui.action('#solver-scenario', () => {
        checkCurrent();
        const name = ui.$<HTMLInputElement>('#solver-scenario-name').value.trim();
        const catalog = scenarioCatalog(sheet.getSheet().getSnapshot());
        if (!name || catalog.scenarios.some(scenario => scenarioKey(scenario.name) === scenarioKey(name))) throw new Error('Choose a new scenario name.');
        if (!book.getWorkbookPermission().canEdit() || !sheet.getWorksheetPermission().canEdit()) throw new Error('Scenarios require an editable worksheet.');
        const id = crypto.randomUUID();
        const inputs = setupChangingCells(ui.api, sheet, result.variables);
        saveScenarioCatalog(sheet, { ...catalog, currentId: id, scenarios: [...catalog.scenarios, { id, name, inputs, locked: true }] });
        ui.changed();
        invalidate();
        ui.toast('Solver solution saved as a scenario.');
      });
    } catch (reason) {
      status.textContent = controller.signal.aborted ? 'Calculation canceled.' : reason instanceof Error ? reason.message : String(reason);
    } finally {
      pending = undefined;
      calculate.disabled = false;
      cancel.hidden = true;
    }
  });
}
