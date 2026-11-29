import { numfmt, type DateSystem } from '@univerjs/core';
import type { Scalar } from './analytics';
import { pivotItems, selectedPivotItems, type PivotReportFilter } from './pivot';
import { isPivotDateOperator, isPivotDatePeriod, isPivotDateRange, pivotCalendarFormat, pivotDateOperators, pivotDatePeriods, pivotTimestampFormat, validPivotDateCondition, type PivotDateFilter } from './pivot-dates';
import { isPivotLabelOperator, isPivotLabelRange, pivotLabelOperators, type PivotLabelFilter } from './pivot-labels';
import { isPivotRank, isPivotRankLimit, isPivotValueOperator, isPivotValueRange, pivotValueOperators, type PivotMeasureSort, type PivotValueFilter } from './pivot-values';

type LabelOptions = {
  host: HTMLDetailsElement;
  labels: string[];
  filters: PivotLabelFilter[];
  axisFields: () => number[];
  escape: (value: unknown) => string;
};

export function bindPivotLabelFilters({ host, labels, filters, axisFields, escape }: LabelOptions) {
  const list = host.querySelector('div')!;
  const draft = new Map(filters.map(rule => [rule.field, { ...rule }]));
  const options = Object.entries(pivotLabelOperators).map(([operator, label]) => `<option value="${operator}">${label}</option>`).join('');
  const render = () => {
    const fields = [...new Set(axisFields())];
    host.hidden = fields.length === 0;
    list.innerHTML = fields.map(field => `<fieldset class="pivot-filter" data-label-field="${field}">
      <legend>${escape(labels[field])}</legend>
      <label>Condition<select><option value="">None</option>${options}</select></label>
      <label hidden>Text<input type="text" value="${escape(draft.get(field)?.text ?? '')}"></label>
      <label hidden>End text<input type="text" value="${escape(draft.get(field)?.end ?? '')}"></label>
    </fieldset>`).join('');
    list.querySelectorAll('fieldset').forEach((fieldset, index) => {
      const field = fields[index];
      const condition = fieldset.querySelector('select')!;
      const [text, end] = fieldset.querySelectorAll('input');
      const update = () => {
        const operator = condition.value;
        const active = isPivotLabelOperator(operator);
        const range = active && isPivotLabelRange(operator);
        text.closest('label')!.hidden = !active;
        end.closest('label')!.hidden = !range;
        if (active) draft.set(field, { field, operator, text: text.value, ...(range ? { end: end.value } : {}) });
        else draft.delete(field);
      };
      condition.value = draft.get(field)?.operator ?? '';
      condition.addEventListener('change', update);
      text.addEventListener('input', update);
      end.addEventListener('input', update);
      update();
    });
  };
  render();
  return {
    render,
    read() {
      const filters = [...new Set(axisFields())].flatMap(field => draft.get(field) ?? []);
      return filters.length ? filters : undefined;
    },
  };
}

type DateOptions = Omit<LabelOptions, 'filters'> & {
  filters: PivotDateFilter[];
  dateSystem: DateSystem;
};

export function bindPivotDateFilters({ host, labels, filters, axisFields, escape, dateSystem }: DateOptions) {
  const list = host.querySelector('div')!;
  const rules = new Map(filters.map(rule => [rule.field, { ...rule }]));
  const option = (key: string, label: string) => `<option value="${key}">${label}</option>`;
  const comparisons = Object.entries(pivotDateOperators).map(([key, label]) => option(key, label)).join('');
  const periods = Object.entries(pivotDatePeriods);
  const periodOptions = (recurring: boolean) => periods.filter(([, period]) => (period.unit === 'months') === recurring)
    .map(([key, period]) => option(key, period.label)).join('');
  const inputValue = (value: number | undefined, wholeDay: boolean) => !Number.isFinite(value) ? ''
    : numfmt.format(wholeDay ? pivotCalendarFormat : pivotTimestampFormat, value, { dateSystem, throws: false }).replace(' ', 'T');
  const serial = (input: HTMLInputElement) => numfmt.parseDate(input.value.replace('T', ' '), { dateSystem })?.v ?? NaN;
  const render = () => {
    const fields = [...new Set(axisFields())];
    host.hidden = !fields.length;
    list.innerHTML = fields.map(field => `<fieldset class="pivot-filter" data-date-field="${field}">
      <legend>${escape(labels[field])}</legend>
      <label>Condition<select><option value="">None</option><optgroup label="Compare dates">${comparisons}</optgroup>
        <optgroup label="Relative to today">${periodOptions(false)}</optgroup><optgroup label="Any year">${periodOptions(true)}</optgroup>
      </select></label>
      <label class="checkbox-label" hidden><input data-whole-day type="checkbox"> Match whole days</label>
      <label hidden>Date<input data-start step="0.001"></label>
      <label hidden>End date<input data-end step="0.001"></label>
      <label class="checkbox-label" hidden><input data-exclude-start type="checkbox"> Exclude the start</label>
    </fieldset>`).join('');
    list.querySelectorAll('fieldset').forEach((fieldset, index) => {
      const field = fields[index];
      const condition = fieldset.querySelector('select')!;
      const wholeDay = fieldset.querySelector<HTMLInputElement>('[data-whole-day]')!;
      const start = fieldset.querySelector<HTMLInputElement>('[data-start]')!;
      const end = fieldset.querySelector<HTMLInputElement>('[data-end]')!;
      const excludeStart = fieldset.querySelector<HTMLInputElement>('[data-exclude-start]')!;
      const rule = rules.get(field);
      const absolute = rule && 'value' in rule ? rule : undefined;
      wholeDay.checked = absolute?.wholeDay ?? true;
      excludeStart.checked = absolute?.excludeStart ?? false;
      condition.value = rule?.operator ?? '';
      const display = () => {
        const operator = condition.value;
        const active = isPivotDateOperator(operator);
        wholeDay.closest('label')!.hidden = start.closest('label')!.hidden = !active;
        end.closest('label')!.hidden = !(active && isPivotDateRange(operator));
        excludeStart.closest('label')!.hidden = operator !== 'dateBetween';
      };
      const writeInputs = (value: number | undefined, last: number | undefined) => {
        start.type = end.type = wholeDay.checked ? 'date' : 'datetime-local';
        start.value = inputValue(value, wholeDay.checked);
        end.value = inputValue(last, wholeDay.checked);
      };
      const update = () => {
        const operator = condition.value;
        if (isPivotDateOperator(operator)) {
          rules.set(field, { field, operator, value: serial(start), wholeDay: wholeDay.checked,
            ...(isPivotDateRange(operator) ? { end: serial(end) } : {}),
            ...(operator === 'dateBetween' && excludeStart.checked ? { excludeStart: true } : {}) });
        } else if (isPivotDatePeriod(operator)) rules.set(field, { field, operator });
        else rules.delete(field);
        display();
      };
      wholeDay.addEventListener('change', () => {
        writeInputs(serial(start), serial(end));
        update();
      });
      condition.addEventListener('change', update);
      excludeStart.addEventListener('change', update);
      start.addEventListener('input', update);
      end.addEventListener('input', update);
      writeInputs(absolute?.value, absolute?.end);
      display();
    });
  };
  render();
  return {
    render,
    read() {
      const filters = [...new Set(axisFields())].flatMap(field => rules.get(field) ?? []);
      for (const rule of filters) if ('value' in rule && !validPivotDateCondition(rule)) {
        host.open = true;
        throw new Error(`Enter a valid date${isPivotDateRange(rule.operator) ? ' range' : ''} for ${labels[rule.field]}.`);
      }
      return filters.length ? filters : undefined;
    },
  };
}

type ValueOptions = Omit<LabelOptions, 'filters'> & {
  filters: PivotValueFilter[];
  sorts: PivotMeasureSort[];
  measureNames: () => string[];
};

export function bindPivotValueFilters({ host, labels, filters, sorts, axisFields, measureNames, escape }: ValueOptions) {
  const list = host.querySelector('div')!;
  const rules = new Map(filters.map(rule => [rule.field, { ...rule }]));
  const sorting = new Map(sorts.map(sort => [sort.field, { ...sort }]));
  const conditions = Object.entries(pivotValueOperators).map(([key, caption]) => `<option value="${key}">${caption}</option>`).join('');
  const render = () => {
    const fields = [...new Set(axisFields())];
    host.hidden = !fields.length;
    const choices = measureNames().map((name, index) => `<option value="${index}">${escape(name)}</option>`).join('');
    list.innerHTML = fields.map(field => `<fieldset class="pivot-filter" data-value-filter-field="${field}">
      <legend>${escape(labels[field])}</legend>
      <label>Filter condition<select data-condition><option value="">None</option>${conditions}</select></label>
      <label hidden>Filter by value<select data-measure>${choices}</select></label>
      <label hidden>Rank<select data-bottom><option value="0">Top</option><option value="1">Bottom</option></select></label>
      <label hidden><span data-amount-label>Value</span><input data-amount type="number" step="any"></label>
      <label hidden>End value<input data-end type="number" step="any"></label>
      <label>Sort order<select data-sort><option value="">Source order</option>
        <option value="ascending">Smallest to largest</option><option value="descending">Largest to smallest</option>
      </select></label>
      <label hidden>Sort by value<select data-sort-measure>${choices}</select></label>
    </fieldset>`).join('');
    list.querySelectorAll('fieldset').forEach((fieldset, index) => {
      const field = fields[index];
      const select = (name: string) => fieldset.querySelector<HTMLSelectElement>(`[data-${name}]`)!;
      const getInput = (name: string) => fieldset.querySelector<HTMLInputElement>(`[data-${name}]`)!;
      const condition = select('condition'), measure = select('measure'), bottom = select('bottom');
      const amount = getInput('amount'), end = getInput('end');
      const order = select('sort'), sortMeasure = select('sort-measure');
      const rule = rules.get(field), sort = sorting.get(field);
      condition.value = rule?.operator ?? '';
      measure.value = String(rule?.measure ?? 0);
      bottom.value = rule?.bottom ? '1' : '0';
      amount.value = rule ? String(rule.value) : '';
      end.value = rule?.end === undefined ? '' : String(rule.end);
      order.value = sort?.direction ?? '';
      sortMeasure.value = String(sort?.measure ?? 0);
      const updateRule = () => {
        const operator = condition.value;
        const active = isPivotValueOperator(operator);
        const range = active && isPivotValueRange(operator);
        const rank = isPivotRank(operator);
        measure.closest('label')!.hidden = !active;
        bottom.closest('label')!.hidden = !rank;
        amount.closest('label')!.hidden = !active;
        end.closest('label')!.hidden = !range;
        fieldset.querySelector('[data-amount-label]')!.textContent = operator === 'count' ? 'Number of items'
          : operator === 'percent' ? 'Percent of total' : operator === 'sum' ? 'Cumulative sum' : 'Value';
        if (active) rules.set(field, { field, operator, measure: Number(measure.value), value: amount.valueAsNumber,
          ...(range ? { end: end.valueAsNumber } : {}), ...(rank && bottom.value === '1' ? { bottom: true } : {}) });
        else rules.delete(field);
      };
      const updateSort = () => {
        const direction = order.value;
        sortMeasure.closest('label')!.hidden = direction === '';
        if (direction === 'ascending' || direction === 'descending') sorting.set(field, { field, direction, measure: Number(sortMeasure.value) });
        else sorting.delete(field);
      };
      condition.addEventListener('change', () => {
        if (isPivotRank(condition.value) && !amount.value) amount.value = '10';
        updateRule();
      });
      for (const input of [measure, bottom]) input.addEventListener('change', updateRule);
      for (const input of [amount, end]) input.addEventListener('input', updateRule);
      for (const input of [order, sortMeasure]) input.addEventListener('change', updateSort);
      updateRule();
      updateSort();
    });
  };
  render();
  return {
    render,
    removeMeasure(index: number) {
      for (const draft of [rules, sorting]) for (const [field, rule] of draft) {
        if (rule.measure === index) draft.delete(field);
        else if (rule.measure > index) rule.measure--;
      }
    },
    read() {
      const fields = new Set(axisFields());
      const valueFilters = [...rules.values()].filter(rule => fields.has(rule.field));
      const measureSorts = [...sorting.values()].filter(sort => fields.has(sort.field));
      for (const rule of valueFilters) {
        if (isPivotRank(rule.operator) && !isPivotRankLimit(rule.operator, rule.value)) {
          if (rule.operator === 'count') throw new Error('Enter a nonnegative whole number of items.');
          if (rule.operator === 'percent') throw new Error('Enter a percentage from 0 to 100.');
          throw new Error('Enter a nonnegative cumulative sum.');
        }
        if (!Number.isFinite(rule.value) || isPivotValueRange(rule.operator) && !Number.isFinite(rule.end)) throw new Error('Enter a number for each value filter limit.');
      }
      return { valueFilters: valueFilters.length ? valueFilters : undefined, measureSorts: measureSorts.length ? measureSorts : undefined };
    },
  };
}

type Options = {
  host: HTMLElement;
  data: () => readonly Scalar[][];
  labels: string[];
  filters: PivotReportFilter[];
  occupiedFields: () => number[];
  displayNames: (index: number) => string[][];
  escape: (value: unknown) => string;
};

export function bindPivotFilters({ host, data, labels, filters, occupiedFields, displayNames, escape }: Options) {
  let draft = [...filters];
  const option = (index: number, label: string, selected: boolean) =>
    `<option value="${index}"${selected ? ' selected' : ''}>${escape(label)}</option>`;
  const textByColumn = new Map<number, Map<Scalar, string>>();
  const itemLabel = (field: number, value: Scalar) => {
    if (!textByColumn.has(field)) {
      const formatted = displayNames(field);
      const labels = new Map<Scalar, string>();
      data().forEach((row, r) => {
        const cell = row[field];
        if (r && cell !== null && cell !== '' && !labels.has(cell)) labels.set(cell, formatted[r]?.[0] || String(cell));
      });
      textByColumn.set(field, labels);
    }
    return value === null ? '(blank)' : textByColumn.get(field)?.get(value) ?? String(value);
  };
  const available = new Map<number, Scalar[]>();
  const values = (filter: PivotReportFilter) => {
    if (!available.has(filter.field)) available.set(filter.field, pivotItems(data(), filter.field));
    const items = available.get(filter.field)!;
    const selection = filter.selection;
    const retained = selection?.mode === 'one' ? [selection.value] : selection?.hidden ?? [];
    return retained.length ? [...new Set([...items, ...retained])] : items;
  };
  const replace = (index: number, filter: PivotReportFilter) => { draft = draft.map((value, i) => i === index ? filter : value); };

  function render() {
    const occupied = occupiedFields();
    const unused = labels.map((_label, index) => index).filter(index => !occupied.includes(index) && !draft.some(filter => filter.field === index));
    host.innerHTML = `
      <h2>Report filters</h2>
      ${draft.map((filter, index) => {
        const items = values(filter);
        return `
          <fieldset class="pivot-filter" data-pivot-filter="${index}">
            <legend>Filter ${index + 1}</legend>
            <label>Field<select data-filter-field>${[filter.field, ...unused].sort((a, b) => a - b).map(field =>
              option(field, labels[field], filter.field === field)).join('')}</select></label>
            ${items.length > 200 ? '<label>Find items<input type="search" data-filter-search></label>' : ''}
            <label>Items for ${escape(labels[filter.field])}<select multiple size="${Math.min(6, Math.max(2, items.length))}" data-filter-items></select></label>
            <p class="pivot-filter-status" data-filter-status></p>
            <div class="pivot-actions">
              <button type="button" class="quiet" data-filter-all>Select all</button>
              ${items.length > 200 ? '<button type="button" class="quiet" data-filter-none>Clear selection</button>' : ''}
              <button type="button" class="quiet" data-filter-remove>Remove filter</button>
            </div>
          </fieldset>
        `;
      }).join('')}
      ${draft.length ? '<p class="fineprint">Hold Ctrl or Command to select multiple items.</p>' : ''}
      <button type="button" class="quiet" data-filter-add${unused.length ? '' : ' disabled'}>＋ Add report filter</button>
    `;
    host.querySelector<HTMLButtonElement>('[data-filter-add]')!.addEventListener('click', () => {
      draft = [...draft, { field: unused[0] }];
      render();
      host.querySelector<HTMLSelectElement>(`[data-pivot-filter="${draft.length - 1}"] [data-filter-field]`)?.focus();
    });
    host.querySelectorAll<HTMLFieldSetElement>('[data-pivot-filter]').forEach((section, index) => {
      const filter = draft[index];
      const items = values(filter);
      const field = section.querySelector<HTMLSelectElement>('[data-filter-field]')!;
      const list = section.querySelector<HTMLSelectElement>('[data-filter-items]')!;
      const status = section.querySelector('[data-filter-status]')!;
      const search = section.querySelector<HTMLInputElement>('[data-filter-search]');
      const labels = items.map(value => itemLabel(filter.field, value));
      const selected = new Set(items.filter(selectedPivotItems(filter)));
      let matches = items.length;
      function updateStatus() {
        const summary = selected.size === items.length ? 'All items' : `${selected.size} of ${items.length} selected`;
        status.textContent = matches > list.options.length ? `${summary} · Showing the first ${list.options.length} matches` : summary;
      }
      function updateOptions() {
        const query = search?.value.trim().toLowerCase() ?? '';
        let count = 0;
        const options: string[] = [];
        labels.forEach((label, index) => {
          if (!label.toLowerCase().includes(query)) return;
          count++;
          if (options.length < 200) options.push(option(index, label, selected.has(items[index])));
        });
        matches = count;
        list.innerHTML = options.join('');
        updateStatus();
      }
      function saveItems() {
        const hidden = items.filter(value => !selected.has(value));
        replace(index, {
          field: filter.field,
          selection: hidden.length === 0 ? undefined : selected.size === 1
            ? { mode: 'one', value: [...selected][0] } : { mode: 'many', hidden },
        });
        updateStatus();
      }
      search?.addEventListener('input', updateOptions);
      updateOptions();
      field.addEventListener('change', () => {
        replace(index, { field: Number(field.value) });
        render();
        host.querySelector<HTMLSelectElement>(`[data-pivot-filter="${index}"] [data-filter-items]`)?.focus();
      });
      list.addEventListener('change', () => {
        for (const item of list.options) {
          const value = items[Number(item.value)];
          if (item.selected) selected.add(value);
          else selected.delete(value);
        }
        saveItems();
      });
      section.querySelector('[data-filter-all]')!.addEventListener('click', () => {
        for (const item of items) selected.add(item);
        saveItems();
        updateOptions();
      });
      section.querySelector('[data-filter-none]')?.addEventListener('click', () => {
        selected.clear();
        saveItems();
        updateOptions();
      });
      section.querySelector('[data-filter-remove]')!.addEventListener('click', () => {
        draft = draft.filter((_item, i) => i !== index);
        render();
        host.querySelector<HTMLButtonElement>('[data-filter-add]')?.focus();
      });
    });
  }

  render();
  return {
    render,
    read() {
      if (draft.some(filter => occupiedFields().includes(filter.field))) {
        throw new Error('Choose different fields for report filters and the Rows or Columns areas.');
      }
      if (draft.some(filter => filter.selection?.mode === 'many' && !values(filter).some(selectedPivotItems(filter)))) {
        throw new Error('Select at least one item in each report filter.');
      }
      return draft.length ? draft : undefined;
    },
  };
}
