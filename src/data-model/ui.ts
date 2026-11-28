import type { Scalar } from '../analytics';
import { createDataModel } from './engine';
import { emptyModel, key, type DataModel, type ModelField, type ModelMeasure, type ModelRelationship, type ModelReport, type ModelTable } from './spec';
import { tableHeaders } from './tables';

type Controls = {
  $: <T extends HTMLElement = HTMLElement>(selector: string) => T;
  action: (id: string, fn: () => void) => void;
  escape: (value: unknown) => string;
  panel: (title: string, body: string) => void;
  modal: (title: string, body: string) => void;
  closeModal: () => void;
  get: () => DataModel | undefined;
  save: (model: DataModel) => void;
  newTable: () => ModelTable;
  read: (table: ModelTable) => Scalar[][];
  sourceLabel: (table: ModelTable) => string;
  output: (rows: Scalar[][]) => void;
  uid: () => string;
};

export function showDataModel(ui: Controls, shownReport?: string) {
  const { $, action, escape, modal, get, save, sourceLabel, uid } = ui;
  const model = get() ?? emptyModel();
  const text = (id: string) => $<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>(id).value;
  const byTable = (id: string) => model.tables.find(table => table.id === id);
  const fieldLabel = (field: ModelField) => `${byTable(field.tableId)?.title ?? 'Missing table'}[${field.column}]`;
  const option = (id: string, label: string, selected = false) => `<option value="${escape(id)}"${selected ? ' selected' : ''}>${escape(label)}</option>`;
  const editButton = (kind: string, index: number, name: string) => `<button id="model-edit-${kind}-${index}" class="quiet">${escape(name)}</button>`;
  const report = model.reports.find(item => item.id === shownReport) ?? model.reports[0];
  ui.panel('Data model', `
    <section class="model-section">
      <h3>Tables</h3>
      ${model.tables.map((table, index) => `<div class="model-item">${editButton('table', index, table.title)}<small>${escape(sourceLabel(table))}</small></div>`).join('')}
      <button id="model-table-new" class="quiet full">＋ Table from selection</button>
    </section>
    ${model.tables.length ? `
      <section class="model-section">
        <h3>Relationships</h3>
        ${model.relationships.map((link, index) => editButton('relationship', index, `${fieldLabel(link.one)} → ${fieldLabel(link.many)}`)).join('')}
        ${model.tables.length > 1 ? '<button id="model-relationship-new" class="quiet full">＋ Relationship</button>' : '<p>Add a second table to define relationships.</p>'}
      </section>
      <section class="model-section">
        <h3>Measures</h3>
        ${model.measures.map((measure, index) => editButton('measure', index, measure.title)).join('')}
        <button id="model-measure-new" class="quiet full">＋ DAX measure</button>
      </section>` : '<p>Select a range whose first row contains column headers. Add it as a model table.</p>'}
    ${model.measures.length ? `
      <section class="model-section">
        <h3>Reports</h3>
        ${report ? `<label>Saved report<select id="model-report-select">${model.reports.map(item => option(item.id, item.title, item.id === report.id)).join('')}</select></label>
          <div id="model-report-preview"></div>
          <div class="pivot-actions">
            <button id="model-report-refresh" class="quiet">Refresh</button>
            <button id="model-report-edit" class="quiet">Edit report</button>
          </div>` : ''}
        <button id="model-report-new" class="primary full">＋ Model report</button>
      </section>` : ''}
  `);

  function submit(updated: DataModel, id?: string) {
    save(updated);
    ui.closeModal();
    showDataModel(ui, id ?? shownReport);
  }

  function form(title: string, body: string) {
    modal(title, body + '<p id="model-form-error" role="alert" hidden></p>');
  }

  function formAction(selector: string, callback: () => void) {
    action(selector, () => {
      const feedback = $('#model-form-error');
      feedback.hidden = true;
      try { callback(); }
      catch (reason) {
        feedback.textContent = reason instanceof Error ? reason.message : String(reason);
        feedback.hidden = false;
      }
    });
  }

  function tableDialog(table: ModelTable, existing: boolean) {
    form(existing ? 'Model table' : 'Add a model table', `
      <label>Name<input id="model-table-name" value="${escape(table.title)}" maxlength="100"${existing ? ' readonly' : ''}></label>
      <p>${escape(sourceLabel(table))}</p>
      <div class="pivot-actions">
        ${existing ? '<button id="model-table-replace" class="primary">Use current selection</button><button id="model-table-remove" class="quiet">Remove table</button>'
          : '<button id="model-table-save" class="primary">Add table</button>'}
      </div>
    `);
    if (existing) {
      formAction('#model-table-replace', () => {
        const { range, sheetId } = ui.newTable();
        const updated = { ...table, range, sheetId };
        const next = { ...model, tables: replace(model.tables, updated) };
        createDataModel(next, ui.read);
        submit(next);
      });
      formAction('#model-table-remove', () => {
        const references = (field: ModelField | null) => field?.tableId === table.id;
        if (model.relationships.some(link => references(link.one) || references(link.many))
          || model.reports.some(report => references(report.rows) || references(report.columns))) {
          throw new Error('Remove the relationships and report fields that use this table first.');
        }
        submit({ ...model, tables: model.tables.filter(item => item !== table) });
      });
      return;
    }
    formAction('#model-table-save', () => {
      const title = required(text('#model-table-name'), 'table name');
      tableHeaders(ui.read(table));
      const next = { ...model, tables: [...model.tables, { ...table, title }] };
      createDataModel(next, ui.read);
      submit(next);
    });
  }

  function relationshipDialog(link?: ModelRelationship) {
    form(link ? 'Edit relationship' : 'Add a relationship', `
      <label>One table<select id="model-one-table">${model.tables.map(table => option(table.id, table.title, table.id === (link?.one.tableId ?? model.tables[0].id))).join('')}</select></label>
      <label>Unique key column<select id="model-one-column"></select></label>
      <label>Many table<select id="model-many-table">${model.tables.map(table => option(table.id, table.title, table.id === (link?.many.tableId ?? model.tables[1].id))).join('')}</select></label>
      <label>Matching column<select id="model-many-column"></select></label>
      <p>Filters flow from the one table to the many table.</p>
      <div class="pivot-actions"><button id="model-link-save" class="primary">Save relationship</button>
        ${link ? '<button id="model-link-remove" class="quiet">Remove</button>' : ''}</div>
    `);
    function fill(side: 'one' | 'many', selected?: string) {
      const table = byTable(text(`#model-${side}-table`))!;
      $(`#model-${side}-column`).innerHTML = tableHeaders(ui.read(table)).map(name => option(name, name, key(name) === key(selected ?? ''))).join('');
    }
    for (const side of ['one', 'many'] as const) {
      $(`#model-${side}-table`).addEventListener('change', () => fill(side));
      fill(side, link?.[side].column);
    }
    formAction('#model-link-save', () => {
      const field = (side: 'one' | 'many') => ({ tableId: text(`#model-${side}-table`), column: text(`#model-${side}-column`) });
      const updated = { id: link?.id ?? uid(), one: field('one'), many: field('many') };
      const next = { ...model, relationships: replace(model.relationships, updated) };
      createDataModel(next, ui.read);
      submit(next);
    });
    if (link) formAction('#model-link-remove', () => submit({ ...model, relationships: model.relationships.filter(item => item !== link) }));
  }

  function measureDialog(measure?: ModelMeasure) {
    const table = model.tables[0];
    const example = `COUNTROWS('${table.title.replace(/'/g, "''")}')`;
    form(measure ? 'Edit DAX measure' : 'Add a DAX measure', `
      <label>Name<input id="model-measure-name" value="${escape(measure?.title ?? '')}" maxlength="100"></label>
      <label>DAX expression<textarea id="model-measure-expression" rows="4" maxlength="8192" spellcheck="false">${escape(measure?.expression ?? example)}</textarea></label>
      <div class="pivot-actions">
        <button id="model-measure-check" class="quiet">Evaluate total</button>
        <button id="model-measure-save" class="primary">Save measure</button>
        ${measure ? '<button id="model-measure-remove" class="quiet">Remove</button>' : ''}
      </div>
      <p id="model-measure-result" role="status"></p>
    `);
    const id = measure?.id ?? uid();
    function build() {
      const title = required(text('#model-measure-name'), 'measure name');
      if (model.measures.some(item => item.id !== id && key(item.title) === key(title))) throw new Error('This measure name is already in use.');
      const expression = required(text('#model-measure-expression'), 'DAX expression');
      const next = { ...model, measures: replace(model.measures, { id, title, expression }) };
      const result = createDataModel(next, ui.read).evaluateMeasure(id);
      return { next, result };
    }
    for (const actionId of ['check', 'save']) action(`#model-measure-${actionId}`, () => {
      try {
        const { next, result } = build();
        if (actionId === 'save') submit(next);
        else $('#model-measure-result').textContent = result === null ? 'Total: (blank)' : `Total: ${result}`;
      } catch (reason) {
        $('#model-measure-result').textContent = reason instanceof Error ? reason.message : String(reason);
      }
    });
    if (measure) formAction('#model-measure-remove', () => {
      if (model.reports.some(item => item.measures.includes(measure.id))) throw new Error('Remove this measure from its reports first.');
      submit({ ...model, measures: model.measures.filter(item => item !== measure) });
    });
  }

  function reportDialog(saved?: ModelReport) {
    const fields = model.tables.flatMap(table => tableHeaders(ui.read(table)).map(column => ({ tableId: table.id, column })));
    const groupOptions = (current: ModelField | null | undefined) => option('', 'None') + fields.map((field, index) =>
      option(String(index), fieldLabel(field), field.tableId === current?.tableId && key(field.column) === key(current.column))
    ).join('');
    form(saved ? 'Edit model report' : 'Add a model report', `
      <label>Name<input id="model-report-name" value="${escape(saved?.title ?? 'Model report')}" maxlength="100"></label>
      <label>Rows<select id="model-report-rows">${groupOptions(saved?.rows)}</select></label>
      <label>Columns<select id="model-report-columns">${groupOptions(saved?.columns)}</select></label>
      <fieldset class="model-measures"><legend>Measures</legend>${model.measures.map((measure, i) =>
        `<label class="checkbox-label"><input id="model-report-measure-${i}" type="checkbox"${(saved ? saved.measures.includes(measure.id) : i === 0) ? ' checked' : ''}> ${escape(measure.title)}</label>`
      ).join('')}</fieldset>
      <div class="pivot-actions"><button id="model-report-save" class="primary">Save report</button>
        ${saved ? '<button id="model-report-remove" class="quiet">Remove</button>' : ''}</div>
    `);
    formAction('#model-report-save', () => {
      const title = required(text('#model-report-name'), 'report name');
      const group = (id: string) => text(id) === '' ? null : fields[Number(text(id))];
      const rows = group('#model-report-rows');
      const columns = group('#model-report-columns');
      const measures = model.measures.filter((_measure, i) => $<HTMLInputElement>(`#model-report-measure-${i}`).checked).map(item => item.id);
      if (!measures.length) throw new Error('Choose at least one measure.');
      const updated = { id: saved?.id ?? uid(), title, rows, columns, measures };
      createDataModel(model, ui.read).report(updated);
      submit({ ...model, reports: replace(model.reports, updated) }, updated.id);
    });
    if (saved) formAction('#model-report-remove', () => submit({ ...model, reports: model.reports.filter(item => item !== saved) }));
  }

  action('#model-table-new', () => tableDialog(ui.newTable(), false));
  model.tables.forEach((table, index) => action(`#model-edit-table-${index}`, () => tableDialog(table, true)));
  model.relationships.forEach((link, index) => action(`#model-edit-relationship-${index}`, () => relationshipDialog(link)));
  model.measures.forEach((measure, index) => action(`#model-edit-measure-${index}`, () => measureDialog(measure)));
  if (model.tables.length > 1) action('#model-relationship-new', () => relationshipDialog());
  if (model.tables.length) action('#model-measure-new', () => measureDialog());
  if (model.measures.length) action('#model-report-new', () => reportDialog());
  if (!report) return;

  $('#model-report-select').addEventListener('change', () => showDataModel(ui, text('#model-report-select')));
  action('#model-report-refresh', () => showDataModel(ui, report.id));
  action('#model-report-edit', () => reportDialog(report));
  const preview = $('#model-report-preview');
  try {
    const table = createDataModel(model, ui.read).report(report);
    const cell = (tag: 'th' | 'td', value: Scalar) => `<${tag}>${escape(value ?? '')}</${tag}>`;
    preview.innerHTML = `
      <div class="pivot-scroll"><table aria-label="${escape(report.title)}">
        <thead><tr>${table[0].slice(0, 12).map(value => cell('th', value)).join('')}</tr></thead>
        <tbody>${table.slice(1, 31).map(row => `<tr>${row.slice(0, 12).map(value => cell('td', value)).join('')}</tr>`).join('')}</tbody>
      </table></div>
      ${table.length > 31 || table[0].length > 12 ? '<p>Showing the first 30 rows and 12 columns.</p>' : ''}
      <button id="model-report-output" class="quiet full">Copy to new sheet</button>
    `;
    action('#model-report-output', () => ui.output(createDataModel(get() ?? model, ui.read).report(report)));
  } catch (reason) {
    preview.textContent = reason instanceof Error ? reason.message : String(reason);
  }
}

function replace<T extends { id: string }>(items: T[], update: T): T[] {
  return items.some(item => item.id === update.id) ? items.map(item => item.id === update.id ? update : item) : [...items, update];
}

function required(value: string, label: string) {
  const cleaned = value.trim();
  if (!cleaned) throw new Error(`Enter a ${label}.`);
  return cleaned;
}
