import type { Scalar } from '../analytics';
import { parseDax, type DaxExpression } from './dax';
import { key, type DataModel, type ModelMeasure, type ModelReport, type ModelTable } from './spec';
import { loadTables, valueKey, type Column, type Table } from './tables';

type Filter = Column & { accepts: (value: Scalar) => boolean };
type Context = { filters: Filter[]; row: ReadonlyMap<Table, number> };
type Rows = { table: Table; indices: number[] };

const sameColumn = (a: Column, b: Column) => a.table === b.table && a.index === b.index;
const equal = (a: Scalar, b: Scalar) => valueKey(a) === valueKey(b);
const counting = new Set(['COUNT', 'COUNTA', 'COUNTBLANK', 'DISTINCTCOUNT', 'DISTINCTCOUNTNOBLANK']);
const aggregating = new Set(['SUM', 'AVERAGE', 'MIN', 'MAX', 'PRODUCT', ...counting]);
const iterating = new Set(['SUMX', 'AVERAGEX', 'MINX', 'MAXX', 'PRODUCTX', 'COUNTX', 'COUNTAX']);

function numeric(value: Scalar): number {
  if (value === null) return 0;
  if (typeof value === 'number') return value;
  if (typeof value === 'boolean') return Number(value);
  if (value.trim() && Number.isFinite(Number(value))) return Number(value);
  throw new Error('DAX expected a number.');
}

function checked(value: number): number {
  if (!Number.isFinite(value)) throw new Error('DAX result is not finite. Use DIVIDE to handle an empty or zero denominator.');
  return value;
}

function boolean(value: Scalar): boolean {
  if (value === null || typeof value === 'number' || typeof value === 'boolean') return Boolean(value);
  throw new Error('DAX expected a Boolean expression.');
}

function compare(a: Scalar, b: Scalar, operator: string): boolean {
  if (operator === '==') return equal(a, b);
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  if (typeof a !== typeof b) throw new Error('DAX cannot compare values of different types.');
  const left = valueKey(a)!;
  const right = valueKey(b)!;
  switch (operator) {
    case '=': return left === right;
    case '<>': return left !== right;
    case '<': return left < right;
    case '<=': return left <= right;
    case '>': return left > right;
    case '>=': return left >= right;
    default: throw new Error(`Unknown DAX comparison "${operator}".`);
  }
}

function arithmetic(left: Scalar, right: Scalar, operator: string): Scalar {
  if (operator === '&') return String(left ?? '') + String(right ?? '');
  if (left === null && right === null || operator === '*' && (left === null || right === null)) return null;
  const a = numeric(left);
  const b = numeric(right);
  switch (operator) {
    case '+': return checked(a + b);
    case '-': return checked(a - b);
    case '*': return checked(a * b);
    case '/': return left === null ? null : checked(a / b);
    case '^': return checked(a ** b);
    default: return compare(left, right, operator);
  }
}

function aggregate(name: string, values: Iterable<Scalar>): Scalar {
  if (name === 'DISTINCTCOUNT' || name === 'DISTINCTCOUNTNOBLANK') {
    const distinct = new Set<Scalar>();
    for (const value of values) if (value !== null || name === 'DISTINCTCOUNT') distinct.add(valueKey(value));
    return distinct.size || null;
  }
  let count = 0;
  let result = name === 'PRODUCT' || name === 'PRODUCTX' ? 1 : 0;
  for (const value of values) {
    if (name === 'COUNTBLANK') {
      if (value === null || value === '') count++;
      continue;
    }
    if (value === null) continue;
    if (name === 'COUNTA' || name === 'COUNTAX') { count++; continue; }
    if (name === 'COUNT' || name === 'COUNTX') {
      if (typeof value === 'boolean' && name === 'COUNT') throw new Error('Use COUNTA to count Boolean values.');
      if (typeof value !== 'boolean') count++;
      continue;
    }
    if (typeof value !== 'number') {
      if (name.endsWith('X')) continue;
      throw new Error(`${name} needs a numeric column.`);
    }
    if (name === 'MIN' || name === 'MINX') result = count ? Math.min(result, value) : value;
    else if (name === 'MAX' || name === 'MAXX') result = count ? Math.max(result, value) : value;
    else if (name === 'PRODUCT' || name === 'PRODUCTX') result *= value;
    else result += value;
    count++;
  }
  if (!count) return null;
  if (counting.has(name) || name === 'COUNTX' || name === 'COUNTAX') return count;
  return checked(name === 'AVERAGE' || name === 'AVERAGEX' ? result / count : result);
}

export function createDataModel(spec: DataModel, read: (source: ModelTable) => Scalar[][]) {
  const model = loadTables(spec, read);
  const byName = new Map(spec.measures.map(measure => [key(measure.title), measure]));
  const byId = new Map(spec.measures.map(measure => [measure.id, measure]));
  const parsed = new Map<string, DaxExpression>();
  const cache = new WeakMap<Filter[], Map<Table, number[]>>();
  const measuring = new Set<string>();
  const empty: Context = { filters: [], row: new Map() };
  let budget = 0;

  function spend(count = 1) {
    budget -= count;
    if (budget < 0) throw new Error('This DAX calculation exceeds the work limit. Reduce the report scope or simplify the measure.');
  }

  function visible(table: Table, filters: Filter[]): number[] {
    let memo = cache.get(filters);
    if (!memo) { memo = new Map(); cache.set(filters, memo); }
    const previous = memo.get(table);
    if (previous) return previous;
    const direct = filters.filter(filter => filter.table === table);
    const related = table.parents.map(link => ({
      link, rows: new Set(visible(link.parent.table, filters)),
    }));
    const rows: number[] = [];
    table.rows.forEach((row, index) => {
      spend(1 + direct.length + related.length);
      if (direct.every(filter => filter.accepts(row[filter.index] ?? null))
        && related.every(({ link, rows }) => rows.has(link.links[index]))) rows.push(index);
    });
    memo.set(table, rows);
    return rows;
  }

  function rowContext(context: Context, table: Table, row: number): Context {
    return { ...context, row: new Map(context.row).set(table, row) };
  }

  function transition(context: Context): Context {
    if (!context.row.size) return context;
    const filters = [...context.filters];
    for (const [table, index] of context.row) {
      table.headers.forEach((_header, column) => {
        const value = table.rows[index][column] ?? null;
        filters.push({ table, index: column, accepts: item => equal(value, item) });
      });
    }
    return { filters, row: empty.row };
  }

  function getColumn(expr: DaxExpression): Column {
    if (expr.kind !== 'field' || expr.table === undefined) throw new Error('DAX expected a qualified column such as Sales[Amount].');
    return model.getColumn(model.getTable(expr.table), expr.name);
  }

  function readColumn(column: Column, context: Context): Scalar {
    const row = context.row.get(column.table);
    if (row === undefined) throw new Error(`"${column.table.name}[${column.table.headers[column.index]}]" needs row context or an aggregation.`);
    return column.table.rows[row][column.index] ?? null;
  }

  function tableExpression(expr: DaxExpression, context: Context): Rows {
    if (expr.kind === 'table') {
      const table = model.getTable(expr.name);
      return { table, indices: visible(table, context.filters).filter(index => index < table.sourceRowCount) };
    }
    if (expr.kind === 'call' && expr.name === 'FILTER' && expr.args.length === 2) {
      const { table, indices } = tableExpression(expr.args[0], context);
      return { table, indices: indices.filter(row => boolean(evaluate(expr.args[1], rowContext(context, table, row)))) };
    }
    throw new Error('DAX expected a model table or FILTER(table, condition).');
  }

  function measure(definition: ModelMeasure, context: Context): Scalar {
    if (measuring.has(definition.id) || measuring.size >= 50) throw new Error(`Circular or deeply nested DAX measure "${definition.title}".`);
    const expression = parsed.get(definition.id) ?? parseDax(definition.expression);
    parsed.set(definition.id, expression);
    measuring.add(definition.id);
    try { return evaluate(expression, transition(context)); }
    finally { measuring.delete(definition.id); }
  }

  function calculate(args: DaxExpression[], context: Context) {
    let filters = transition(context).filters;
    const added: Filter[] = [];
    for (const argument of args.slice(1)) {
      if (argument.kind === 'call' && ['REMOVEFILTERS', 'ALL'].includes(argument.name)) {
        if (argument.args.length !== 1) throw new Error(`${argument.name} needs one table or column.`);
        const target = argument.args[0];
        if (target.kind === 'table') {
          const table = model.getTable(target.name);
          filters = filters.filter(filter => filter.table !== table);
        } else {
          const column = getColumn(target);
          filters = filters.filter(filter => !sameColumn(filter, column));
        }
        continue;
      }
      const keep = argument.kind === 'call' && argument.name === 'KEEPFILTERS';
      if (keep && argument.args.length !== 1) throw new Error('KEEPFILTERS needs one filter expression.');
      const condition = keep ? argument.args[0] : argument;
      if (condition.kind !== 'binary' || !['=', '==', '<>', '<', '<=', '>', '>='].includes(condition.operator)) {
        throw new Error('CALCULATE needs a column comparison or a filter modifier.');
      }
      const column = getColumn(condition.left);
      if (condition.right.kind !== 'value') throw new Error('This CALCULATE filter needs a literal comparison value.');
      const { operator, right } = condition;
      if (!keep) filters = filters.filter(filter => !sameColumn(filter, column));
      added.push({ ...column, accepts: value => compare(value, right.value, operator) });
    }
    return evaluate(args[0], { filters: [...filters, ...added], row: empty.row });
  }

  function call(name: string, args: DaxExpression[], context: Context): Scalar {
    const arity = (minimum: number, maximum = minimum) => {
      if (args.length < minimum || args.length > maximum) throw new Error(`Invalid argument count for ${name}.`);
    };
    const value = (index: number) => evaluate(args[index], context);
    if (aggregating.has(name)) {
      arity(1);
      const { table, index } = getColumn(args[0]);
      const rows = visible(table, context.filters).filter(row => row < table.sourceRowCount);
      spend(rows.length);
      return aggregate(name, rows.map(row => table.rows[row][index] ?? null));
    }
    if (iterating.has(name)) {
      arity(2);
      const { table, indices } = tableExpression(args[0], context);
      return aggregate(name, indices.map(row => evaluate(args[1], rowContext(context, table, row))));
    }
    switch (name) {
      case 'COUNTROWS': arity(1); return tableExpression(args[0], context).indices.length || null;
      case 'BLANK': arity(0); return null;
      case 'TRUE': arity(0); return true;
      case 'FALSE': arity(0); return false;
      case 'ISBLANK': arity(1); return value(0) === null;
      case 'NOT': arity(1); return !boolean(value(0));
      case 'IF': arity(2, 3); return boolean(value(0)) ? value(1) : args.length === 3 ? value(2) : null;
      case 'COALESCE': {
        arity(2, 64);
        for (const argument of args) {
          const result = evaluate(argument, context);
          if (result !== null) return result;
        }
        return null;
      }
      case 'DIVIDE': {
        arity(2, 3);
        const denominator = numeric(value(1));
        if (!denominator) return args.length === 3 ? value(2) : null;
        const numerator = value(0);
        return numerator === null ? null : checked(numeric(numerator) / denominator);
      }
      case 'RELATED': {
        arity(1);
        const column = getColumn(args[0]);
        const source = [...context.row].at(-1);
        if (!source) throw new Error('RELATED must be evaluated in row context.');
        if (source[0] === column.table) throw new Error('RELATED requires a column from a lookup table.');
        const row = model.related(source[0], source[1], column.table);
        if (row === undefined) throw new Error(`No many-to-one relationship reaches "${column.table.name}".`);
        return column.table.rows[row][column.index] ?? null;
      }
      case 'CALCULATE': arity(1, 64); return calculate(args, context);
      default: throw new Error(`DAX function "${name}" is unsupported.`);
    }
  }

  function evaluate(expr: DaxExpression, context: Context, depth = 0): Scalar {
    spend();
    if (depth >= 256) throw new Error('This DAX expression has too many nested operations.');
    switch (expr.kind) {
      case 'value': return expr.value;
      case 'table': throw new Error(`DAX expected a scalar expression. "${expr.name}" is a table name.`);
      case 'field': {
        if (expr.table !== undefined) return readColumn(getColumn(expr), context);
        const found = byName.get(key(expr.name));
        if (found) return measure(found, context);
        const local = [...context.row.keys()].at(-1);
        if (local) return readColumn(model.getColumn(local, expr.name), context);
        throw new Error(`DAX measure "[${expr.name}]" was not found.`);
      }
      case 'call': return call(expr.name, expr.args, context);
      case 'unary': {
        const value = evaluate(expr.value, context, depth + 1);
        if (expr.operator === '!') return !boolean(value);
        return value === null ? null : (expr.operator === '-' ? -1 : 1) * numeric(value);
      }
      case 'binary': {
        const left = evaluate(expr.left, context, depth + 1);
        if (expr.operator === '&&') return boolean(left) && boolean(evaluate(expr.right, context, depth + 1));
        if (expr.operator === '||') return boolean(left) || boolean(evaluate(expr.right, context, depth + 1));
        const right = evaluate(expr.right, context, depth + 1);
        return ['=', '==', '<>', '<', '<=', '>', '>='].includes(expr.operator)
          ? compare(left, right, expr.operator) : arithmetic(left, right, expr.operator);
      }
    }
  }

  function definition(id: string): ModelMeasure {
    const found = byId.get(id);
    if (!found) throw new Error('The report refers to a missing measure.');
    return found;
  }

  function evaluateMeasure(id: string) {
    budget = 4_000_000;
    return measure(definition(id), empty);
  }

  function report(spec: ModelReport): Scalar[][] {
    budget = 4_000_000;
    const measures = spec.measures.map(definition);
    const rowField = spec.rows ? model.field(spec.rows) : null;
    const columnField = spec.columns ? model.field(spec.columns) : null;
    function groupKeys(field: Column | null) {
      const values = new Map<Scalar, Scalar>();
      if (!field) return [null];
      for (const row of field.table.rows) {
        const value = row[field.index] ?? null;
        if (!values.has(valueKey(value))) values.set(valueKey(value), value);
      }
      return [...values.values()];
    }
    const rows = groupKeys(rowField);
    const columns = groupKeys(columnField);
    if ((rows.length + 1) * Math.max(1, columns.length + 1) * measures.length > 20_000) throw new Error('A model report can display at most 20,000 result cells.');
    const label = (value: Scalar) => value === null ? '(blank)' : String(value);
    const renderValues = (rowGroup?: Scalar, columnGroup?: Scalar) => {
      const filters: Filter[] = [];
      if (rowField && rowGroup !== undefined) filters.push({ ...rowField, accepts: value => equal(value, rowGroup) });
      if (columnField && columnGroup !== undefined) filters.push({ ...columnField, accepts: value => equal(value, columnGroup) });
      return measures.map(item => measure(item, { filters, row: empty.row }));
    };
    const headers = columnField
      ? [...columns.flatMap(group => measures.map(item => `${label(group)} · ${item.title}`)), ...measures.map(item => `Total · ${item.title}`)]
      : measures.map(item => item.title);
    const output: Scalar[][] = [[rowField ? rowField.table.headers[rowField.index] : '', ...headers]];
    if (rowField) {
      for (const group of rows) {
        const parts = columnField ? columns.flatMap(column => renderValues(group, column)) : [];
        const values = [...parts, ...renderValues(group)];
        if (values.some(value => value !== null)) output.push([group === null ? '(blank)' : group, ...values]);
      }
    }
    output.push(['Grand total', ...(columnField ? columns.flatMap(group => renderValues(undefined, group)) : []), ...renderValues()]);
    return output;
  }
  return { evaluateMeasure, report };
}
