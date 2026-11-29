import { DefaultSettings, Language, ResultKind, TaskUtils } from '@microsoft/powerquery-parser';
import { maxQueryCells, type Scalar } from './analytics';
import { decodeQueryBinary, maxQueryFileBytes, queryTextEncodings, readQueryCsv } from './queries/files';
import type { openQueryWorkbook, QueryWorkbookItem } from './queries/excel-file';
import { addQueryMonths, calendarDate, clockTime, convertQueryDate, isTemporal, millisecondsPerDay, queryDate, queryDuration, queryTemporalNumber, queryTemporalText, worksheetTemporalCell, type MDateKind, type MTemporal } from './queries/dates';
import type { QueryOutput } from './queries/load';
import { queryWebAddress, readQueryWeb, webRequestKey, type QueryWebRequest, type QueryWebResponse } from './queries/web';

import Ast = Language.Ast;

type MType = { kind: 'type'; name: string };
type MTableType = { kind: 'tableType'; columns: { name: string; type: string }[] };
type MBinary = { kind: 'binary'; bytes: Uint8Array; path: string };
type MTable = { kind: 'table'; columns: string[]; rows: Value[][] };
type MRecord = Map<string, () => Value>;
type MFunction = (args: Value[]) => Value;
type Value = Scalar | Value[] | MTable | MType | MTableType | MBinary | MTemporal | MRecord | MFunction;
type Environment = Map<string, () => Value>;

const maxEvaluations = 2_000_000;
const isScalar = (value: Value): value is Scalar => value === null || ['number', 'string', 'boolean'].includes(typeof value);

function scalarKey(value: Value): Scalar | MTemporal {
  if (isTemporal(value)) return value;
  if (!isScalar(value) || typeof value === 'number' && !Number.isFinite(value)) {
    throw new Error('Table keys and sort values must be scalar.');
  }
  return value;
}

function compareScalars(a: Value, b: Value) {
  const left = scalarKey(a);
  const right = scalarKey(b);
  if (left === right) return 0;
  if (left === null) return -1;
  if (right === null) return 1;
  if (isTemporal(left) && isTemporal(right) && left.kind === right.kind) {
    return Math.sign(left.milliseconds - right.milliseconds);
  }
  if (typeof left === 'number' && typeof right === 'number') return left < right ? -1 : 1;
  if (typeof left === 'string' && typeof right === 'string') return left < right ? -1 : 1;
  if (typeof left === 'boolean' && typeof right === 'boolean') return left ? 1 : -1;
  throw new Error('Sort values in the same column must have matching types.');
}

function checkTableSize(width: number, height: number) {
  if (width > maxQueryCells || width * height > maxQueryCells) throw new Error('This query exceeds the 250,000-cell table limit.');
}

function list(value: Value): Value[] {
  if (!Array.isArray(value)) throw new Error('Expected a list.');
  return value;
}

function record(value: Value): MRecord {
  if (!(value instanceof Map)) throw new Error('Expected a record.');
  return value;
}

function parsedJson(value: unknown, tick: (count?: number) => void): Value {
  tick();
  if (value === null || typeof value === 'string' || typeof value === 'boolean') return value;
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new Error('The JSON contains a number outside the supported range.');
    return value;
  }
  if (Array.isArray(value)) return value.map(item => parsedJson(item, tick));
  return new Map(Object.entries(value as Record<string, unknown>).map(([name, item]) => [name, () => parsedJson(item, tick)]));
}

function valueRecord(entries: readonly (readonly [string, Value])[]): MRecord {
  return new Map(entries.map(([name, value]) => [name, () => value]));
}

function errorRecord(reason: string, message: string | null, detail: Value = null, parameters: Value[] | null = null, code: string | null = null): MRecord {
  return valueRecord([
    ['Reason', reason], ['Message', message], ['Detail', detail], ['Message.Format', parameters === null ? null : message],
    ['Message.Parameters', parameters], ['ErrorCode', code],
  ]);
}

class QueryError extends Error {
  constructor(readonly data: MRecord) {
    const message = data.get('Message')?.();
    super(typeof message === 'string' && message ? message : 'The query raised an error.');
  }
}

class QueryBudgetError extends Error {}

function lazyEntry(name: string, evaluate: () => Value): () => Value {
  let outcome: { kind: 'ready'; value: Value } | { kind: 'failed'; reason: Error } | { kind: 'running' } | undefined;
  return () => {
    if (outcome?.kind === 'ready') return outcome.value;
    if (outcome?.kind === 'failed') throw outcome.reason;
    if (outcome?.kind === 'running') throw new Error(`Circular query reference "${name}".`);
    outcome = { kind: 'running' };
    try {
      const value = evaluate();
      outcome = { kind: 'ready', value };
      return value;
    } catch (reason) {
      outcome = reason instanceof Error ? { kind: 'failed', reason } : undefined;
      throw reason;
    }
  };
}

function tableType(value: Value | undefined): MTableType | undefined {
  return value && typeof value === 'object' && 'kind' in value && value.kind === 'tableType' ? value : undefined;
}

function text(value: Value): string {
  if (typeof value !== 'string') throw new Error('Expected text.');
  return value;
}

function number(value: Value): number {
  if (typeof value !== 'number') throw new Error('Expected a number.');
  return value;
}

function logical(value: Value): boolean {
  if (typeof value !== 'boolean') throw new Error('Expected a logical value.');
  return value;
}

function table(value: Value): MTable {
  if (!value || typeof value !== 'object' || !('kind' in value) || value.kind !== 'table') {
    throw new Error('Expected a table.');
  }
  return value;
}

function asBinary(value: Value): MBinary {
  if (!value || typeof value !== 'object' || !('kind' in value) || value.kind !== 'binary') throw new Error('Expected binary data.');
  return value;
}
const bytes = (value: Value) => asBinary(value).bytes;

function makeTable(columns: string[], rows: Value[][]): MTable {
  if (new Set(columns).size !== columns.length) throw new Error('Table column names must be unique.');
  checkTableSize(columns.length, rows.length);
  if (rows.some(row => row.length !== columns.length)) throw new Error('Table rows must match the column count.');
  return { kind: 'table', columns, rows };
}

function tableFromRows(
  data: Value[][], declared: Value | undefined, fallback: Value, extra: Value,
  tick: (count?: number) => void,
): MTable {
  const schema = tableType(declared)?.columns;
  const names = schema?.map(column => column.name) ?? (Array.isArray(declared) ? declared.map(text) : undefined);
  const width = names?.length ?? (typeof declared === 'number' ? declared : data.reduce((size, row) => Math.max(size, row.length), 0));
  if (declared != null && !names && typeof declared !== 'number' || !Number.isSafeInteger(width) || width < 0) {
    throw new Error('Expected a column count, list of names, or table type.');
  }
  const behavior = number(extra);
  if (![0, 1, 2].includes(behavior)) throw new Error('Choose an ExtraValues setting.');
  checkTableSize(width, data.length);
  tick(Math.max(1, width) * data.length);
  const columns = names ?? Array.from({ length: width }, (_, index) => `Column${index + 1}`);
  return makeTable(columns, data.map(row => {
    if (behavior === 1 && row.length > width) throw new Error(`A source row contains more than ${width} columns.`);
    return columns.map((_, index) => {
      const value = behavior === 0 && index === width - 1 && row.length > width ? row.slice(index) : index < row.length ? row[index] : fallback;
      return schema ? convert(value, schema[index].type) : value;
    });
  }));
}

function fromGrid(rows: Scalar[][], header: boolean): MTable {
  if (!rows.length || !rows[0].length) throw new Error('The source range is empty.');
  const columns = rows[0].map((value, index) => header && value !== null && value !== '' ? String(value) : `Column${index + 1}`);
  return makeTable(columns, header ? rows.slice(1) : rows);
}

function promoteHeaders(source: MTable, promoteAll: boolean): MTable {
  if (!source.rows.length) return source;
  const used = new Set<string>();
  const columns = source.rows[0].map((value, index) => {
    const eligible = typeof value === 'string' || typeof value === 'number' || promoteAll && typeof value === 'boolean';
    const base = eligible && value !== '' ? String(value) : source.columns[index];
    let candidate = base;
    for (let suffix = 1; used.has(candidate); suffix++) candidate = `${base}.${suffix}`;
    used.add(candidate);
    return candidate;
  });
  return makeTable(columns, source.rows.slice(1));
}

function indexOf(source: MTable, column: string): number {
  const index = source.columns.indexOf(column);
  if (index < 0) throw new Error(`Column "${column}" was not found.`);
  return index;
}

function project(source: MTable, columns: string[]): MTable {
  const indexes = columns.map(column => indexOf(source, column));
  return makeTable(columns, source.rows.map(row => indexes.map(index => row[index])));
}

function rowRecord(source: MTable, row: Value[]): MRecord {
  return new Map(source.columns.map((column, index) => [column, () => row[index]]));
}

function callable(value: Value): MFunction {
  if (typeof value !== 'function') throw new Error('Expected a function.');
  return value;
}

function typeName(value: Value): string {
  if (!value || typeof value !== 'object' || !('kind' in value) || value.kind !== 'type') {
    throw new Error('Expected a column type.');
  }
  return value.name;
}

function asQueryDate(value: Value, target: MDateKind, culture = 'en-US') {
  if (typeof value === 'number' || typeof value === 'string' || isTemporal(value) && value.kind !== 'duration') {
    return convertQueryDate(value, target, culture);
  }
  throw new Error(`Value cannot be converted to ${target}.`);
}

function valueKind(value: Value): string {
  if (value === null) return 'null';
  if (typeof value === 'number' || typeof value === 'function') return typeof value;
  if (typeof value === 'boolean') return 'logical';
  if (typeof value === 'string') return 'text';
  if (Array.isArray(value)) return 'list';
  if (value instanceof Map) return 'record';
  return value.kind === 'tableType' ? 'type' : value.kind;
}

function primitiveAssertion(node: Ast.TNode): Ast.TNullablePrimitiveType {
  if (node.kind !== Ast.NodeKind.PrimitiveType && node.kind !== Ast.NodeKind.NullablePrimitiveType) {
    throw new Error('Expected a primitive type assertion.');
  }
  return node;
}

function typeMatches(value: Value, declared: Ast.TNullablePrimitiveType): boolean {
  if (declared.kind === Ast.NodeKind.NullablePrimitiveType && value === null) return true;
  const name = (declared.kind === Ast.NodeKind.NullablePrimitiveType ? declared.paired : declared).primitiveTypeKind;
  return name === 'any' || (name === 'anynonnull' ? value !== null : valueKind(value) === name);
}

function assertMType(value: Value, declared: Ast.TNullablePrimitiveType | undefined, label: string): Value {
  if (declared && !typeMatches(value, declared)) {
    const name = declared.kind === Ast.NodeKind.NullablePrimitiveType ? 'nullable ' + declared.paired.primitiveTypeKind : declared.primitiveTypeKind;
    throw new Error(`${label} must have type ${name}.`);
  }
  return value;
}

function replaceText(value: Value, previous: Value, replacement: Value): Value {
  const oldText = text(previous);
  const newText = text(replacement);
  if (value === null) return null;
  const original = text(value);
  if (!oldText.length) throw new Error('Enter text to replace.');
  const growth = newText.length - oldText.length;
  if (growth > 0) {
    let length = original.length;
    for (let at = original.indexOf(oldText); at >= 0; at = original.indexOf(oldText, at + oldText.length)) {
      length += growth;
      if (length > maxQueryFileBytes) throw new Error('The replacement exceeds the query text size limit.');
    }
  }
  return original.replaceAll(oldText, () => newText);
}

function toNumber(value: Value): Scalar {
  if (isTemporal(value)) return queryTemporalNumber(value);
  if (value === null || typeof value === 'number') return value;
  if (typeof value === 'boolean') return value ? 1 : 0;
  if (typeof value === 'string' && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(value.trim())) {
    const converted = Number(value);
    if (Number.isFinite(converted)) return converted;
  }
  throw new Error('Value cannot be converted to a number.');
}

function convert(value: Value, type: string, culture = 'en-US'): Value {
  if (value === null) return null;
  switch (type) {
    case 'any': return value;
    case 'date':
    case 'datetime':
    case 'time': return asQueryDate(value, type, culture);
    case 'duration':
      if (isTemporal(value) && value.kind === 'duration') return value;
      if (typeof value === 'number') return queryDuration(value * millisecondsPerDay);
      break;
    case 'text':
      if (isTemporal(value)) return queryTemporalText(value);
      if (isScalar(value)) return String(value);
      break;
    case 'number': return toNumber(value);
    case 'Int64.Type': {
      const converted = toNumber(value);
      if (typeof converted !== 'number') break;
      const floor = Math.floor(converted);
      const rounded = converted - floor === 0.5
        ? floor + (Math.abs(floor % 2) === 1 ? 1 : 0) : Math.round(converted);
      if (Number.isSafeInteger(rounded)) return rounded;
      throw new Error('The Int64 value cannot be represented exactly.');
    }
    case 'logical':
      if (typeof value === 'boolean') return value;
      if (typeof value === 'number') return value !== 0;
      if (typeof value === 'string' && /^(true|false)$/i.test(value)) return value.toLowerCase() === 'true';
      break;
  }
  throw new Error(`Unsupported conversion to ${type}.`);
}

function decodeText(value: string): string {
  const escaped = value.slice(1, -1);
  return escaped.replace(/""|#\(([^)]*)\)/g, (match, sequence: string | undefined) => {
    if (match === '""') return '"';
    return (sequence ?? '').split(',').map(part => {
      const controls: Record<string, string> = { cr: '\r', lf: '\n', tab: '\t', '#': '#' };
      if (Object.hasOwn(controls, part)) return controls[part];
      if (/^(?:[\da-f]{4}|[\da-f]{8})$/i.test(part) && parseInt(part, 16) <= 0x10ffff) {
        return String.fromCodePoint(parseInt(part, 16));
      }
      throw new Error(`Unsupported text escape "${part}".`);
    }).join('');
  });
}

const identifier = (name: string) => name.startsWith('#"') ? decodeText(name.slice(1)) : name;
const argsOf = <T>(array: { elements: readonly { node: T }[] }): T[] => array.elements.map(item => item.node);

function valuesEqual(left: Value, right: Value): boolean {
  return left === right || isTemporal(left) && isTemporal(right)
    && left.kind === right.kind && left.milliseconds === right.milliseconds;
}

function temporalOperator(operator: string, left: Value, right: Value): Value {
  const a = isTemporal(left) ? left : undefined;
  const b = isTemporal(right) ? right : undefined;
  const sameKind = a && b && a.kind === b.kind;
  if (operator === '&' && a?.kind === 'date' && b?.kind === 'time') {
    return queryDate('datetime', a.milliseconds + b.milliseconds);
  }
  if (operator === '-' && sameKind) return queryDuration(a.milliseconds - b.milliseconds);
  if (operator === '+' && a?.kind === 'duration' && b?.kind === 'duration') {
    return queryDuration(a.milliseconds + b.milliseconds);
  }
  const calendar = a?.kind === 'duration' ? b : a;
  const duration = a?.kind === 'duration' ? a : b?.kind === 'duration' ? b : undefined;
  if (calendar && calendar.kind !== 'duration' && duration && (operator === '+' || operator === '-' && calendar === a)) {
    const time = calendar.milliseconds + (operator === '+' ? 1 : -1) * duration.milliseconds;
    if (calendar.kind === 'time') return queryDate('time', time - Math.floor(time / millisecondsPerDay) * millisecondsPerDay);
    const kind = calendar.kind === 'date' && time % millisecondsPerDay !== 0 ? 'datetime' : calendar.kind;
    return queryDate(kind, time);
  }
  if (operator === '*' && a?.kind === 'duration' && typeof right === 'number') return queryDuration(a.milliseconds * right);
  if (operator === '*' && b?.kind === 'duration' && typeof left === 'number') return queryDuration(left * b.milliseconds);
  if (operator === '/' && a?.kind === 'duration') {
    if (b?.kind === 'duration') return a.milliseconds / b.milliseconds;
    if (typeof right === 'number') return queryDuration(a.milliseconds / right);
  }
  if (sameKind) {
    switch (operator) {
      case '<': return a.milliseconds < b.milliseconds;
      case '<=': return a.milliseconds <= b.milliseconds;
      case '>': return a.milliseconds > b.milliseconds;
      case '>=': return a.milliseconds >= b.milliseconds;
    }
  }
  throw new Error(`Operator "${operator}" does not apply to these date, time, or duration values.`);
}

function binary(operator: string, left: Value, right: Value, tick: (count?: number) => void): Value {
  if (operator === '&') {
    if (Array.isArray(left) && Array.isArray(right)) {
      tick(left.length + right.length);
      return [...left, ...right];
    }
    if (left instanceof Map && right instanceof Map) {
      tick(left.size + right.size);
      return new Map([...left, ...right]);
    }
  }
  if (operator === 'and' || operator === 'or') {
    const a = left === null ? null : logical(left);
    const b = right === null ? null : logical(right);
    if (operator === 'and') return a === false || b === false ? false : a === true && b === true ? true : null;
    return a === true || b === true ? true : a === false && b === false ? false : null;
  }
  if ((!isScalar(left) && !isTemporal(left)) || (!isScalar(right) && !isTemporal(right))) {
    throw new Error(`Operator "${operator}" requires scalar values.`);
  }
  if (operator === '=') return valuesEqual(left, right);
  if (operator === '<>') return !valuesEqual(left, right);
  if (left === null || right === null) return null;
  if (isTemporal(left) || isTemporal(right)) return temporalOperator(operator, left, right);
  switch (operator) {
    case '&': return text(left) + text(right);
    case '+': return number(left) + number(right);
    case '-': return number(left) - number(right);
    case '*': return number(left) * number(right);
    case '/': return number(left) / number(right);
  }
  if (typeof left !== typeof right) throw new Error(`Cannot compare values of different types with "${operator}".`);
  switch (operator) {
    case '<': return left < right;
    case '<=': return left <= right;
    case '>': return left > right;
    case '>=': return left >= right;
    default: throw new Error(`Unsupported operator "${operator}".`);
  }
}

function field(base: Value, selector: Ast.FieldSelector): Value {
  const name = identifier(selector.content.literal);
  if (base instanceof Map) {
    const get = base.get(name);
    if (get) return get();
  } else {
    const source = table(base);
    const index = source.columns.indexOf(name);
    if (index >= 0) return source.rows.map(row => row[index]);
  }
  if (selector.optionalConstant) return null;
  throw new Error(`Field "${name}" was not found.`);
}

function item(base: Value, index: Value, optional: boolean): Value {
  if (typeof index === 'number' && Number.isSafeInteger(index) && index >= 0) {
    if (Array.isArray(base) && index < base.length) return base[index];
    if (!Array.isArray(base)) {
      const source = table(base);
      if (index < source.rows.length) return rowRecord(source, source.rows[index]);
    }
  } else if (index instanceof Map) {
    const source = table(base);
    const fields = Array.from(index, ([name, value]) => [indexOf(source, name), value()] as const);
    let match: Value[] | undefined;
    for (const row of source.rows) {
      if (!fields.every(([column, value]) => valuesEqual(row[column], value))) continue;
      if (match) throw new Error('The lookup matched more than one table row.');
      match = row;
    }
    if (match) return rowRecord(source, match);
  }
  if (optional) return null;
  throw new Error('The item was not found.');
}

function evaluator() {
  let remaining = maxEvaluations;
  const tick = (cost = 1) => {
    remaining -= cost;
    if (remaining < 0) throw new QueryBudgetError('This query exceeded its evaluation budget. Use a smaller source or simpler steps.');
  };

  function evaluate(node: Ast.TNode, environment: Environment): Value {
    tick();
    switch (node.kind) {
      case Ast.NodeKind.LiteralExpression:
        switch (node.literalKind) {
          case Ast.LiteralKind.Null: return null;
          case Ast.LiteralKind.Logical: return node.literal === 'true';
          case Ast.LiteralKind.Numeric: return Number(node.literal);
          case Ast.LiteralKind.Text: return decodeText(node.literal);
          default: throw new Error(`Unsupported literal ${node.literalKind}.`);
        }
      case Ast.NodeKind.IdentifierExpression: {
        if (node.inclusiveConstant) throw new Error('Recursive M bindings using @ are not supported yet.');
        const name = identifier(node.identifier.literal);
        const lookup = environment.get(name);
        if (!lookup) throw new Error(`Unknown Power Query name "${name}".`);
        return lookup();
      }
      case Ast.NodeKind.LetExpression: {
        const local = new Map(environment);
        const names = new Set<string>();
        for (const binding of argsOf(node.variableList)) {
          const name = identifier(binding.key.literal);
          if (names.has(name)) throw new Error(`Duplicate query binding "${name}".`);
          names.add(name);
          local.set(name, lazyEntry(name, () => {
            const bindingScope = new Map(local);
            const outer = environment.get(name);
            if (outer) bindingScope.set(name, outer);
            else bindingScope.delete(name);
            return evaluate(binding.value, bindingScope);
          }));
        }
        return evaluate(node.expression, local);
      }
      case Ast.NodeKind.ParenthesizedExpression: return evaluate(node.content, environment);
      case Ast.NodeKind.ListExpression: return argsOf(node.content).map(child => evaluate(child, environment));
      case Ast.NodeKind.RecordExpression:
        return new Map(argsOf(node.content).map(({ key, value }) => {
          const name = identifier(key.literal);
          return [name, lazyEntry(name, () => evaluate(value, environment))];
        }));
      case Ast.NodeKind.ErrorRaisingExpression: {
        const value = evaluate(node.paired, environment);
        throw new QueryError(typeof value === 'string' ? errorRecord('Expression.Error', value) : record(value));
      }
      case Ast.NodeKind.ErrorHandlingExpression: {
        let value: Value;
        try {
          value = evaluate(node.protectedExpression, environment);
        } catch (reason) {
          if (!(reason instanceof Error) || reason instanceof QueryBudgetError) throw reason;
          const details = reason instanceof QueryError ? reason.data : errorRecord('Expression.Error', reason.message);
          const handler = node.handler;
          if (!handler) return valueRecord([['HasError', true], ['Error', details]]);
          if (handler.kind === Ast.NodeKind.OtherwiseExpression) return evaluate(handler.paired, environment);
          const fn = handler.paired;
          const parameters = argsOf(fn.parameters.content);
          if (parameters.length > 1) throw new Error('M catch accepts at most one error parameter.');
          return callable(evaluate(fn, environment))(parameters.length ? [details] : []);
        }
        return node.handler ? value : valueRecord([['HasError', false], ['Value', value]]);
      }
      case Ast.NodeKind.IfExpression:
        return evaluate(logical(evaluate(node.condition, environment)) ? node.trueExpression : node.falseExpression, environment);
      case Ast.NodeKind.FunctionExpression: {
        const parameters = argsOf(node.parameters.content).map(parameter => ({
          name: identifier(parameter.name.literal),
          optional: Boolean(parameter.optionalConstant),
          type: parameter.parameterType?.paired,
        }));
        if (new Set(parameters.map(parameter => parameter.name)).size !== parameters.length) {
          throw new Error('Function parameter names must be unique.');
        }
        const required = parameters.filter(parameter => !parameter.optional).length;
        return (args: Value[]) => {
          if (args.length < required || args.length > parameters.length) throw new Error('The function received an incompatible number of arguments.');
          const scope = new Map(environment);
          for (const [index, parameter] of parameters.entries()) {
            const argument = index < args.length ? assertMType(args[index], parameter.type, `Argument "${parameter.name}"`) : null;
            scope.set(parameter.name, () => argument);
          }
          return assertMType(evaluate(node.expression, scope), node.functionReturnType?.paired, 'The function result');
        };
      }
      case Ast.NodeKind.EachExpression:
        return args => {
          if (args.length !== 1) throw new Error('An each expression requires one argument.');
          const scope = new Map(environment);
          scope.set('_', () => args[0]);
          return evaluate(node.paired, scope);
        };
      case Ast.NodeKind.TypePrimaryType:
        if (node.paired.kind === Ast.NodeKind.PrimitiveType) return { kind: 'type', name: node.paired.primitiveTypeKind };
        if (node.paired.kind === Ast.NodeKind.TableType && node.paired.rowType.kind === Ast.NodeKind.FieldSpecificationList) {
          const columns = argsOf(node.paired.rowType.content).map(({ name, fieldTypeSpecification }) => {
            const specification = fieldTypeSpecification?.fieldType;
            const type = specification?.kind === Ast.NodeKind.NullableType ? specification.paired : specification;
            if (type && type.kind !== Ast.NodeKind.PrimitiveType) throw new Error('Csv.Document table columns require primitive types.');
            return { name: identifier(name.literal), type: type?.primitiveTypeKind ?? 'any' };
          });
          return { kind: 'tableType', columns };
        }
        throw new Error('Only primitive column types are supported.');
      case Ast.NodeKind.FieldSelector: {
        const get = environment.get('_');
        if (!get) throw new Error('An implicit field must be inside an each expression.');
        return field(get(), node);
      }
      case Ast.NodeKind.RecursivePrimaryExpression: {
        let value = evaluate(node.head, environment);
        for (const operation of node.recursiveExpressions.elements) {
          if (operation.kind === Ast.NodeKind.InvokeExpression) {
            value = callable(value)(argsOf(operation.content).map(arg => evaluate(arg, environment)));
          } else if (operation.kind === Ast.NodeKind.FieldSelector) {
            value = field(value, operation);
          } else if (operation.kind === Ast.NodeKind.ItemAccessExpression) {
            value = item(value, evaluate(operation.content, environment), Boolean(operation.optionalConstant));
          } else {
            throw new Error(`Unsupported Power Query expression "${operation.kind}".`);
          }
        }
        return value;
      }
      case Ast.NodeKind.UnaryExpression: {
        let value = evaluate(node.typeExpression, environment);
        for (const operator of [...node.operators.elements].reverse()) {
          if (value === null && operator.constantKind !== 'not') continue;
          switch (operator.constantKind) {
            case '+': value = isTemporal(value) && value.kind === 'duration' ? value : number(value); break;
            case '-': value = isTemporal(value) && value.kind === 'duration' ? queryDuration(-value.milliseconds) : -number(value); break;
            case 'not': value = !logical(value); break;
          }
        }
        return value;
      }
      case Ast.NodeKind.AsExpression: return assertMType(evaluate(node.left, environment), primitiveAssertion(node.right), 'The value');
      case Ast.NodeKind.IsExpression: return typeMatches(evaluate(node.left, environment), primitiveAssertion(node.right));
      case Ast.NodeKind.NullCoalescingExpression: return evaluate(node.left, environment) ?? evaluate(node.right, environment);
      case Ast.NodeKind.ArithmeticExpression:
      case Ast.NodeKind.RelationalExpression:
      case Ast.NodeKind.EqualityExpression:
      case Ast.NodeKind.LogicalExpression: {
        const op = node.operatorConstant.constantKind;
        const left = evaluate(node.left, environment);
        if ((op === 'and' && left === false) || (op === 'or' && left === true)) return left;
        return binary(op, left, evaluate(node.right, environment), tick);
      }
      default: throw new Error(`Unsupported Power Query expression "${node.kind}".`);
    }
  }
  return { evaluate, tick };
}

export type WorkbookQuerySource = { load: () => Scalar[][]; hasHeader: boolean };
type WorkbookSources = ReadonlyMap<string, WorkbookQuerySource>;
type QuerySection = { active: string; members: ReadonlyMap<string, string> };
type ParsedQuery = Awaited<ReturnType<typeof TaskUtils.tryLexParse>>;
type WorkbookReader = Awaited<ReturnType<typeof openQueryWorkbook>>;
type QuerySources = {
  workbook: (binary: MBinary, infer: boolean) => QueryWorkbookItem[];
  web: (request: QueryWebRequest) => QueryWebResponse;
};
type QueryRequest = { kind: 'workbook'; source: MBinary; infer: boolean } | { kind: 'web'; request: QueryWebRequest; key: string };

class QuerySourceRequest {
  constructor(readonly details: QueryRequest) {}
}

type QuerySourceResult<T> = { value: T } | { error: QueryError };

async function readQuerySource<T>(read: () => Promise<T>, signal?: AbortSignal): Promise<QuerySourceResult<T>> {
  try { return { value: await read() }; }
  catch (reason) {
    signal?.throwIfAborted();
    if (!(reason instanceof Error)) throw reason;
    return { error: new QueryError(errorRecord('DataSource.Error', reason.message)) };
  }
}

function sourceValue<T>(result: QuerySourceResult<T>): T {
  if ('error' in result) throw result.error;
  return result.value;
}

class HeaderRecord extends Map<string, () => Value> {
  override get(field: string) { return super.get(field.toLowerCase()); }
  override has(field: string) { return super.has(field.toLowerCase()); }
}
export async function readPowerQuerySection(source: string) {
  const parsed = await TaskUtils.tryLexParse(DefaultSettings, source);
  if (parsed.resultKind !== ResultKind.Ok || parsed.ast.kind !== Ast.NodeKind.Section) {
    throw new Error('The Excel Power Query section is invalid.');
  }
  return parsed.ast.sectionMembers.elements.map(member => {
    const expression = member.namePairedExpression;
    const { positionStart, positionEnd } = expression.value.tokenRange;
    return { name: identifier(expression.key.literal), source: source.slice(positionStart.codeUnit, positionEnd.codeUnit), shared: Boolean(member.sharedConstant) };
  });
}

export async function evaluatePowerQuery(
  source: string, rows: Scalar[][], hasHeader: boolean, workbookSources: WorkbookSources = new Map(),
  section?: QuerySection, files: ReadonlyMap<string, Uint8Array> = new Map(),
  { signal, date1904 = false }: { signal?: AbortSignal; date1904?: boolean } = {},
): Promise<QueryOutput> {
  if (source.length > 65_536) throw new Error('Power Query source must be at most 65,536 characters.');
  const parsed = await TaskUtils.tryLexParse(DefaultSettings, source);
  if (parsed.resultKind !== ResultKind.Ok) throw new Error(parsed.error.message);
  const members = section ? await Promise.all([...section.members].map(async ([name, expression]) =>
    [name, name === section.active ? parsed : await TaskUtils.tryLexParse(DefaultSettings, expression)] as const)) : [];
  const workbooks = new WeakMap<Uint8Array, {
    reader: QuerySourceResult<WorkbookReader>;
    items: Map<boolean, QuerySourceResult<QueryWorkbookItem[]>>;
  }>();
  const web = new Map<string, QuerySourceResult<QueryWebResponse>>();
  const sources: QuerySources = {
    workbook(source, infer) {
      const workbook = workbooks.get(source.bytes);
      if (workbook && 'error' in workbook.reader) throw workbook.reader.error;
      const items = workbook?.items.get(infer);
      if (!items) throw new QuerySourceRequest({ kind: 'workbook', source, infer });
      return sourceValue(items);
    },
    web(request) {
      const key = webRequestKey(request);
      const response = web.get(key);
      if (!response) throw new QuerySourceRequest({ kind: 'web', request, key });
      return sourceValue(response);
    },
  };
  const engine = evaluator();
  // Evaluation is pure. Materialize each requested source once, then replay
  // the expression with the same input and the remaining evaluation budget.
  for (;;) {
    signal?.throwIfAborted();
    try {
      return evaluateParsedQuery(parsed.ast, rows, hasHeader, workbookSources, members, section?.active, files, sources, engine, date1904);
    } catch (reason) {
      if (!(reason instanceof QuerySourceRequest)) throw reason;
      const details = reason.details;
      if (details.kind === 'web') {
        web.set(details.key, await readQuerySource(() => readQueryWeb(details.request, signal), signal));
        continue;
      }
      const { bytes, path } = details.source;
      let workbook = workbooks.get(bytes);
      if (!workbook) {
        const reader = await readQuerySource(async () => {
          if (!bytes.byteLength) throw new Error('Excel.Workbook cannot open an empty file.');
          const { openQueryWorkbook } = await import('./queries/excel-file');
          return openQueryWorkbook(bytes, path);
        }, signal);
        workbook = { reader, items: new Map() };
        workbooks.set(bytes, workbook);
      }
      if ('value' in workbook.reader) {
        const read = workbook.reader.value;
        workbook.items.set(details.infer, await readQuerySource(() => read(details.infer), signal));
      }
    }
  }
}

function evaluateParsedQuery(
  ast: Ast.TNode, rows: Scalar[][], hasHeader: boolean, workbookSources: WorkbookSources,
  members: ReadonlyArray<readonly [string, ParsedQuery]>, active: string | undefined, files: ReadonlyMap<string, Uint8Array>,
  sources: QuerySources, { evaluate, tick }: ReturnType<typeof evaluator>, date1904: boolean,
): QueryOutput {
  const env: Environment = new Map();
  const metadata = new WeakMap<object, MRecord>();
  env.set('Source', () => fromGrid(rows, hasHeader));
  env.set('Int64.Type', () => ({ kind: 'type', name: 'Int64.Type' }));
  const csvStyles = {
    'CsvStyle.QuoteAfterDelimiter': 0, 'CsvStyle.QuoteAlways': 1, 'QuoteStyle.Csv': 0, 'QuoteStyle.None': 1,
    'ExtraValues.List': 0, 'ExtraValues.Error': 1, 'ExtraValues.Ignore': 2,
    'MissingField.Error': 0, 'MissingField.Ignore': 1, 'MissingField.UseNull': 2,
  };
  for (const [name, value] of Object.entries({ ...queryTextEncodings, ...csvStyles })) env.set(name, () => value);

  const bind = (name: string, allowedArgs: number | [number, number], fn: MFunction) => {
    const [min, max] = typeof allowedArgs === 'number' ? [allowedArgs, allowedArgs] : allowedArgs;
    env.set(name, () => (args: Value[]) => {
      tick();
      if (args.length < min || args.length > max) {
        const count = min === max ? String(min) : `${min} to ${max}`;
        throw new Error(`${name} requires ${count} argument(s) in Clearcell.`);
      }
      return fn(args);
    });
  };
  bind('Error.Record', [1, 5], ([reason, message, detail, parameters, code]) =>
    errorRecord(text(reason), message == null ? null : text(message), detail, parameters == null ? null : list(parameters), code == null ? null : text(code)));
  bind('#table', 2, ([headers, data]) => {
    const schema = tableType(headers)?.columns;
    const rows = list(data).map(list);
    const columns = schema?.map(column => column.name) ?? list(headers).map(text);
    const result = makeTable(columns, rows);
    if (schema) result.rows = rows.map(row => row.map((value, index) => convert(value, schema[index].type)));
    return result;
  });
  bind('File.Contents', [1, 2], ([path, options]) => {
    const name = text(path);
    if (options != null && !(options instanceof Map)) throw new Error('File.Contents options must be a record.');
    const file = files.get(name);
    if (!file) throw new Error(`Attach a file for “${name}” in Local query files to run File.Contents.`);
    if (file.byteLength > maxQueryFileBytes) throw new Error('A local query file may be at most 32 MiB.');
    return { kind: 'binary', path: name, bytes: file };
  });
  bind('Binary.Buffer', 1, ([input]) => asBinary(input));
  bind('Binary.Length', 1, ([input]) => bytes(input).byteLength);
  bind('#date', 3, ([y, m, d]) => calendarDate(number(y), number(m), number(d)));
  bind('#time', 3, ([h, m, s]) => clockTime(number(h), number(m), number(s)));
  bind('#datetime', 6, ([year, month, day, hour, minute, second]) => {
    const date = calendarDate(number(year), number(month), number(day));
    if (number(hour) === 24) throw new Error('A datetime hour must be between 0 and 23.');
    const time = clockTime(number(hour), number(minute), number(second));
    return queryDate('datetime', date.milliseconds + time.milliseconds);
  });
  bind('#duration', 4, ([days, hours, minutes, seconds]) =>
    queryDuration((((number(days) * 24 + number(hours)) * 60 + number(minutes)) * 60 + number(seconds)) * 1000));
  for (const [prefix, kind] of [['Date', 'date'], ['DateTime', 'datetime'], ['Time', 'time']] as const) {
    bind(`${prefix}.From`, [1, 2], ([value, culture]) => value === null ? null
      : asQueryDate(value, kind, culture == null ? undefined : text(culture)));
  }
  const dateParts = {
    Year: (date: Date) => date.getUTCFullYear(),
    Month: (date: Date) => date.getUTCMonth() + 1,
    Day: (date: Date) => date.getUTCDate(),
    QuarterOfYear: (date: Date) => Math.floor(date.getUTCMonth() / 3) + 1,
  };
  for (const [name, get] of Object.entries(dateParts)) {
    bind(`Date.${name}`, 1, ([value]) => value === null ? null : get(new Date(asQueryDate(value, 'date').milliseconds)));
  }
  for (const [name, unit, cycle] of [['Hour', 3_600_000, 24], ['Minute', 60_000, 60], ['Second', 1000, 60]] as const) {
    bind(`Time.${name}`, 1, ([value]) => {
      if (value === null) return null;
      const elapsed = asQueryDate(value, 'time').milliseconds;
      if (name === 'Hour') return Math.floor(elapsed / unit);
      const part = elapsed / unit % cycle;
      return name === 'Second' ? part : Math.floor(part);
    });
  }
  for (const [name, months] of [['AddMonths', 1], ['AddQuarters', 3], ['AddYears', 12]] as const) {
    bind(`Date.${name}`, 2, ([value, count]) => {
      if (value === null) return null;
      const date = isTemporal(value) && value.kind === 'datetime' ? value : asQueryDate(value, 'date');
      return addQueryMonths(date, number(count) * months);
    });
  }
  for (const [name, days] of [['AddDays', 1], ['AddWeeks', 7]] as const) {
    bind(`Date.${name}`, 2, ([value, count]) => {
      if (value === null) return null;
      const date = isTemporal(value) && value.kind === 'datetime' ? value : asQueryDate(value, 'date');
      const offset = number(count) * days;
      if (!Number.isSafeInteger(offset)) throw new Error('Expected a whole number of days.');
      return queryDate(date.kind, date.milliseconds + offset * millisecondsPerDay);
    });
  }
  for (const [name, unit] of [['Days', millisecondsPerDay], ['Hours', 3_600_000], ['Minutes', 60_000], ['Seconds', 1000]] as const) {
    bind(`Duration.Total${name}`, 1, ([value]) => {
      if (value === null) return null;
      if (!isTemporal(value) || value.kind !== 'duration') throw new Error('Expected a duration.');
      return value.milliseconds / unit;
    });
  }
  const webOptions = new Set(['RelativePath', 'Query', 'Headers', 'Timeout', 'ManualStatusHandling']);
  for (const [name, method] of [['Web.Contents', 'GET'], ['Web.Headers', 'HEAD']] as const) {
    bind(name, [1, 2], ([input, options]) => {
      const optionsRecord = options == null ? undefined : record(options);
      for (const key of optionsRecord?.keys() ?? []) if (!webOptions.has(key)) throw new Error(`${name} does not support the ${key} option.`);
      const get = (key: string) => optionsRecord?.get(key)?.() ?? null;
      const textFields = (key: string) => {
        const data = get(key);
        return data === null ? [] : [...record(data)].map(([key, value]) => [key, text(value())] as [string, string]);
      };
      const relative = get('RelativePath');
      const address = queryWebAddress(text(input), relative === null ? undefined : text(relative), textFields('Query'));
      const requestedTimeout = get('Timeout');
      const timeout = requestedTimeout === null ? 100_000
        : typeof requestedTimeout === 'object' && 'kind' in requestedTimeout && requestedTimeout.kind === 'duration'
          ? Math.ceil(requestedTimeout.milliseconds) : NaN;
      if (!Number.isSafeInteger(timeout) || timeout < 1 || timeout > 2_147_483_647) throw new Error('Choose a positive supported duration for the web query timeout.');
      const manual = get('ManualStatusHandling');
      const statuses = manual === null ? [] : [...new Set(list(manual).map(number))].sort((a, b) => a - b);
      if (statuses.some(status => !Number.isInteger(status) || status < 100 || status > 599)) {
        throw new Error('ManualStatusHandling requires HTTP status codes.');
      }
      const response = sources.web({ address, method, headers: new Headers(textFields('Headers')), timeout, statuses });
      const headers = new HeaderRecord([...response.headers].map(([header, value]) => [header, () => value]));
      const output: MBinary | MRecord = method === 'HEAD' ? headers : { kind: 'binary', bytes: response.bytes, path: address };
      metadata.set(output, new Map<string, () => Value>([['Response.Status', () => response.status], ['Headers', () => headers]]));
      return output;
    });
  }
  bind('Value.Metadata', 1, ([input]) => input && typeof input === 'object' ? metadata.get(input) ?? new Map() : new Map());
  bind('Text.FromBinary', [1, 2], ([input, encoding]) => input === null ? null
    : decodeQueryBinary(bytes(input), encoding == null ? undefined : number(encoding)));
  bind('Excel.Workbook', [1, 3], ([input, header, delay]) => {
    const options = header instanceof Map ? header : undefined;
    if (options && delay != null) throw new Error('Use Excel.Workbook options or positional settings.');
    const get = (name: string) => options?.get(name)?.();
    const headers = logical((options ? get('UseHeaders') : header) ?? false);
    logical(get('DelayTypes') ?? delay ?? false);
    const infer = logical(get('InferSheetDimensions') ?? false);
    const items = sources.workbook(asBinary(input), infer);
    const rows: Value[][] = items.map(item => {
      let cached: MTable | undefined;
      const load = () => {
        if (cached) return cached;
        const grid = item.load();
        if (!grid.length) return cached = makeTable([], []);
        tick(grid.length * grid[0].length);
        const sheet = fromGrid(grid, item.headers);
        return cached = headers && !item.headers ? promoteHeaders(sheet, true) : sheet;
      };
      const data: MTable = { kind: 'table', get columns() { return load().columns; }, get rows() { return load().rows; } };
      return [item.name, data, item.name, item.kind, item.hidden];
    });
    return makeTable(['Name', 'Data', 'Item', 'Kind', 'Hidden'], rows);
  });
  bind('Csv.Document', [1, 5], ([input, option, delimiterArg, extraArg, encodingArg]) => {
    const record = option instanceof Map ? option : undefined;
    if (record && (delimiterArg != null || extraArg != null || encodingArg != null)) {
      throw new Error('Use Csv.Document options or positional settings.');
    }
    const get = (name: string) => record?.get(name)?.();
    const columns = record ? get('Columns') : option;
    const encoding = get('Encoding') ?? encodingArg;
    const delimiter = get('Delimiter') ?? delimiterArg ?? ',';
    const extra = number(get('ExtraValues') ?? extraArg ?? 2);
    const quoteStyle = number(get('QuoteStyle') ?? 0);
    const csvStyle = number(get('CsvStyle') ?? 0);
    if (csvStyle !== 0 || ![0, 1].includes(quoteStyle) || ![0, 1, 2].includes(extra)) {
      throw new Error('Csv.Document has an unsupported quote style or extra-values setting.');
    }
    const schema = tableType(columns)?.columns;
    let declared: number | string[] | undefined;
    if (schema) declared = schema.map(column => column.name);
    else if (Array.isArray(columns)) declared = columns.map(text);
    else if (columns != null) declared = number(columns);
    const value = typeof input === 'string' ? input : decodeQueryBinary(bytes(input), encoding == null ? undefined : number(encoding));
    const csv = readQueryCsv(value, {
      columns: declared, delimiter: Array.isArray(delimiter) ? delimiter.map(text).join('') : text(delimiter),
      extra, quotedLineBreaks: quoteStyle === 0,
    });
    tick(Math.max(1, csv.names.length) * csv.data.length);
    const values = schema ? csv.data.map(row => row.map((value, index) => convert(value, schema[index].type))) : csv.data;
    return makeTable(csv.names, values);
  });
  bind('Json.Document', [1, 2], ([input, encoding]) => {
    const content = typeof input === 'string' ? input : decodeQueryBinary(bytes(input), encoding == null ? 65001 : number(encoding));
    let value: unknown;
    try { value = JSON.parse(content.replace(/^\ufeff/, '')) as unknown; }
    catch { throw new Error('Json.Document expected valid JSON.'); }
    return parsedJson(value, tick);
  });
  bind('Excel.CurrentWorkbook', 0, () => {
    const sources = Array.from(workbookSources, ([name, source]) => {
      const content: MTable = {
        kind: 'table',
        get columns() { return materialize().columns; },
        get rows() { return materialize().rows; },
      };
      let cached: MTable | undefined;
      function materialize() { return cached ??= fromGrid(source.load(), source.hasHeader); }
      return [name, content];
    });
    return makeTable(['Name', 'Content'], sources);
  });
  bind('Table.PromoteHeaders', [1, 2], ([input, options]) => {
    const source = table(input);
    if (!source.rows.length) return source;
    if (options !== undefined && !(options instanceof Map)) throw new Error('Expected a record of header promotion options.');
    return promoteHeaders(source, options?.get('PromoteAllScalars')?.() === true);
  });
  bind('Table.SelectRows', 2, ([input, predicate]) => {
    const source = table(input);
    const check = callable(predicate);
    tick(source.rows.length * Math.max(1, source.columns.length));
    return makeTable(source.columns, source.rows.filter(row => {
      const selected = check([rowRecord(source, row)]);
      return selected !== null && logical(selected);
    }));
  });
  bind('Table.SelectColumns', 2, ([input, columns]) => project(table(input), typeof columns === 'string' ? [columns] : list(columns).map(text)));
  bind('Table.RemoveColumns', 2, ([input, columns]) => {
    const source = table(input);
    const removed = typeof columns === 'string' ? [columns] : list(columns).map(text);
    removed.forEach(column => indexOf(source, column));
    return project(source, source.columns.filter(column => !removed.includes(column)));
  });
  bind('Table.RenameColumns', 2, ([input, changes]) => {
    const source = table(input);
    const columns = [...source.columns];
    const steps = list(changes);
    const pairs = typeof steps[0] === 'string' ? [steps] : steps.map(list);
    for (const pair of pairs) {
      if (pair.length !== 2) throw new Error('Each rename needs the old and new column names.');
      const column = columns.indexOf(text(pair[0]));
      if (column < 0) throw new Error(`Column "${text(pair[0])}" was not found.`);
      columns[column] = text(pair[1]);
    }
    return makeTable(columns, source.rows);
  });
  bind('Table.TransformColumnTypes', [2, 3], ([input, transformations, options]) => {
    const source = table(input);
    const culture = options instanceof Map ? options.get('Culture')?.() : options;
    const targets = new Map<number, string>();
    for (const change of list(transformations).map(list)) {
      if (change.length !== 2) throw new Error('Each type conversion needs a column name and a type.');
      targets.set(indexOf(source, text(change[0])), typeName(change[1]));
    }
    tick(source.columns.length * source.rows.length);
    return makeTable(source.columns, source.rows.map(row => row.map((value, column) =>
      targets.has(column) ? convert(value, targets.get(column)!, culture == null ? undefined : text(culture)) : value)));
  });
  bind('Table.TransformColumns', 2, ([input, transformations]) => {
    const source = table(input);
    const targets = new Map<number, (value: Value) => Value>();
    const steps = list(transformations);
    const pairs = typeof steps[0] === 'string' ? [steps] : steps.map(list);
    for (const change of pairs) {
      if (change.length < 2 || change.length > 3) throw new Error('Each transformation needs a column name and a function.');
      const fn = callable(change[1]);
      const type = change.length === 3 ? typeName(change[2]) : 'any';
      targets.set(indexOf(source, text(change[0])), value => convert(fn([value]), type));
    }
    tick(source.columns.length * source.rows.length);
    return makeTable(source.columns, source.rows.map(row => row.map((value, column) => {
      const apply = targets.get(column);
      return apply ? apply(value) : value;
    })));
  });
  for (const [name, upwards] of [['Table.FillDown', false], ['Table.FillUp', true]] as const) {
    bind(name, 2, ([input, selected]) => {
      const source = table(input);
      const indexes = [...new Set(list(selected).map(name => indexOf(source, text(name))))];
      if (!indexes.length) return source;
      tick(source.rows.length * source.columns.length);
      const rows = source.rows.map(row => [...row]);
      const previous = new Array<Value>(indexes.length).fill(null);
      for (let offset = 0; offset < rows.length; offset++) {
        const row = rows[upwards ? rows.length - offset - 1 : offset];
        for (const [slot, column] of indexes.entries()) {
          if (row[column] === null) row[column] = previous[slot];
          else previous[slot] = row[column];
        }
      }
      return makeTable(source.columns, rows);
    });
  }
  bind('Table.ReplaceValue', 5, ([input, oldValue, newValue, replacer, selected]) => {
    const source = table(input);
    const apply = callable(replacer);
    const columns = new Set(list(selected).map(name => indexOf(source, text(name))));
    if (!columns.size) return source;
    tick(source.rows.length * source.columns.length);
    return makeTable(source.columns, source.rows.map(row => {
      const context = typeof oldValue === 'function' || typeof newValue === 'function' ? [rowRecord(source, row)] : [];
      const previous = typeof oldValue === 'function' ? oldValue(context) : oldValue;
      const next = typeof newValue === 'function' ? newValue(context) : newValue;
      return row.map((value, column) => columns.has(column) ? apply([value, previous, next]) : value);
    }));
  });
  bind('Table.AddColumn', 3, ([input, name, compute]) => {
    const source = table(input);
    const evaluateColumn = callable(compute);
    const columns = [...source.columns, text(name)];
    tick(columns.length * source.rows.length);
    checkTableSize(columns.length, source.rows.length);
    return makeTable(columns, source.rows.map(row => [...row, evaluateColumn([rowRecord(source, row)])]));
  });
  bind('Table.RowCount', 1, ([input]) => table(input).rows.length);
  bind('Table.FirstN', 2, ([input, count]) => {
    const source = table(input);
    const n = number(count);
    if (!Number.isSafeInteger(n) || n < 0) throw new Error('Row count must be a nonnegative integer.');
    return makeTable(source.columns, source.rows.slice(0, n));
  });
  for (const [name, value] of Object.entries({ 'Order.Ascending': 0, 'Order.Descending': 1, 'GroupKind.Local': 0, 'GroupKind.Global': 1,
    'JoinKind.Inner': 0, 'JoinKind.LeftOuter': 1, 'JoinKind.RightOuter': 2, 'JoinKind.FullOuter': 3,
    'JoinKind.LeftAnti': 4, 'JoinKind.RightAnti': 5, 'JoinKind.LeftSemi': 6, 'JoinKind.RightSemi': 7, 'JoinAlgorithm.Dynamic': 0 })) {
    env.set(name, () => value);
  }

  const columnNames = (value: Value) => typeof value === 'string' ? [value] : list(value).map(text);
  const keyOf = (row: Value[], indexes: number[]) => JSON.stringify(indexes.map(index => scalarKey(row[index])));
  const joinIndexes = (left: MTable, leftKey: Value, right: MTable, rightKey: Value) => {
    const lhs = columnNames(leftKey).map(name => indexOf(left, name));
    const rhs = columnNames(rightKey).map(name => indexOf(right, name));
    if (!lhs.length || lhs.length !== rhs.length) throw new Error('Join keys must have matching columns.');
    return { lhs, rhs };
  };
  function rowsByKey(source: MTable, indexes: number[]) {
    const matches = new Map<string, Value[][]>();
    tick(source.rows.length * indexes.length);
    for (const row of source.rows) {
      const key = keyOf(row, indexes);
      const previous = matches.get(key);
      if (previous) previous.push(row);
      else matches.set(key, [row]);
    }
    return matches;
  }
  bind('Table.PrefixColumns', 2, ([input, prefix]) => {
    const source = table(input);
    const name = text(prefix);
    return makeTable(source.columns.map(column => `${name}.${column}`), source.rows);
  });
  for (const [name, invert] of [['Table.Unpivot', false], ['Table.UnpivotOtherColumns', true]] as const) {
    bind(name, 4, ([input, selected, attribute, value]) => {
      const source = table(input);
      const chosen = list(selected).map(column => indexOf(source, text(column)));
      const selectedIndexes = new Set(chosen);
      if (chosen.length !== selectedIndexes.size) throw new Error('Select each column once to unpivot.');
      const remaining = source.columns.flatMap((_, index) => selectedIndexes.has(index) ? [] : [index]);
      const fixed = invert ? chosen : remaining;
      const changed = invert ? remaining : chosen;
      const columns = [...fixed.map(index => source.columns[index]), text(attribute), text(value)];
      const rows: Value[][] = [];
      tick(source.rows.length * Math.max(1, changed.length));
      for (const row of source.rows) {
        for (const index of changed) {
          if (row[index] === null) continue;
          checkTableSize(columns.length, rows.length + 1);
          tick(columns.length);
          rows.push([...fixed.map(index => row[index]), source.columns[index], row[index]]);
        }
      }
      return makeTable(columns, rows);
    });
  }
  bind('Table.Pivot', [4, 5], ([input, requested, attribute, value, aggregation]) => {
    const source = table(input);
    const attributeIndex = indexOf(source, text(attribute));
    const valueIndex = indexOf(source, text(value));
    if (attributeIndex === valueIndex) throw new Error('Use different columns for the pivot attributes and values.');
    const keys = source.columns.flatMap((_, index) => index === attributeIndex || index === valueIndex ? [] : [index]);
    const names = list(requested).map(text);
    const columns = [...keys.map(index => source.columns[index]), ...names];
    checkTableSize(columns.length, 0);
    const destination = new Map(names.map((name, index) => [name, index]));
    const groups = new Map<string, { fields: Value[]; values: Map<number, Value[]> }>();
    const aggregate = aggregation == null ? undefined : callable(aggregation);
    for (const row of source.rows) {
      tick(keys.length + 1);
      const key = keyOf(row, keys);
      let group = groups.get(key);
      if (!group) {
        checkTableSize(columns.length, groups.size + 1);
        group = { fields: keys.map(index => row[index]), values: new Map() };
        groups.set(key, group);
      }
      const label = row[attributeIndex];
      const index = label === null ? undefined : destination.get(text(label));
      if (index === undefined) continue;
      const items = group.values.get(index);
      if (!items) group.values.set(index, [row[valueIndex]]);
      else {
        if (!aggregate) throw new Error(`More than one value matched the pivot column "${names[index]}". Choose an aggregation function.`);
        items.push(row[valueIndex]);
      }
    }
    tick(columns.length * groups.size);
    return makeTable(columns, [...groups.values()].map(group => [
      ...group.fields,
      ...names.map((_, index) => {
        const values = group.values.get(index);
        if (!values) return null;
        return aggregate ? aggregate([values]) : values[0];
      }),
    ]));
  });
  bind('Table.Combine', [1, 2], ([input, requested]) => {
    const sources = list(input).map(table);
    const columns = requested === undefined ? [...new Set(sources.flatMap(source => source.columns))] : columnNames(requested);
    const rowCount = sources.reduce((count, source) => count + source.rows.length, 0);
    checkTableSize(columns.length, rowCount);
    tick(columns.length * rowCount);
    const combined = sources.flatMap(source => {
      const indexes = columns.map(column => source.columns.indexOf(column));
      return source.rows.map(row => indexes.map(index => row[index] ?? null));
    });
    return makeTable(columns, combined);
  });
  bind('Table.Distinct', [1, 2], ([input, criteria]) => {
    const source = table(input);
    const indexes = (criteria === undefined ? source.columns : columnNames(criteria)).map(column => indexOf(source, column));
    tick(source.rows.length * Math.max(1, indexes.length));
    const keys = new Set<string>();
    return makeTable(source.columns, source.rows.filter(row => {
      const key = keyOf(row, indexes);
      if (keys.has(key)) return false;
      keys.add(key);
      return true;
    }));
  });
  bind('Table.Sort', 2, ([input, criteria]) => {
    const source = table(input);
    const listValue = typeof criteria === 'string' ? [criteria] : list(criteria);
    const descriptors = typeof listValue[0] === 'string' && typeof listValue[1] === 'number' ? [listValue] : listValue;
    const ordering = descriptors.map(descriptor => {
      const [column, order = 0] = typeof descriptor === 'string' ? [descriptor] : list(descriptor);
      if (order !== 0 && order !== 1) throw new Error('Choose Order.Ascending or Order.Descending.');
      return { index: indexOf(source, text(column)), direction: order === 0 ? 1 : -1 };
    });
    const sorted = [...source.rows].sort((a, b) => {
      tick(ordering.length);
      for (const { index, direction } of ordering) {
        const relation = compareScalars(a[index], b[index]);
        if (relation !== 0) return direction * relation;
      }
      return 0;
    });
    return makeTable(source.columns, sorted);
  });
  bind('Table.Group', [3, 4], ([input, grouping, aggregations, kind]) => {
    const source = table(input);
    const keys = columnNames(grouping);
    const indexes = keys.map(column => indexOf(source, column));
    const items = list(aggregations);
    const specs = (typeof items[0] === 'string' ? [items] : items.map(list)).map(spec => {
      if (spec.length < 2 || spec.length > 3) throw new Error('Each group aggregate needs a name and a function.');
      return { name: text(spec[0]), fn: callable(spec[1]), type: spec.length === 3 ? typeName(spec[2]) : 'any' };
    });
    const mode = kind ?? 1;
    if (mode !== 0 && mode !== 1) throw new Error('Choose GroupKind.Local or GroupKind.Global.');
    const local = mode === 0;
    const output: Value[][][] = [];
    const groups = new Map<string, Value[][]>();
    let previous: string | undefined;
    for (const row of source.rows) {
      tick(Math.max(1, indexes.length));
      const key = keyOf(row, indexes);
      let group = local && previous !== key ? undefined : groups.get(key);
      if (!group) {
        group = [];
        groups.set(key, group);
        output.push(group);
      }
      group.push(row);
      previous = key;
    }
    const columns = [...keys, ...specs.map(spec => spec.name)];
    checkTableSize(columns.length, output.length);
    return makeTable(columns, output.map(rows => {
      const sourceGroup = makeTable(source.columns, rows);
      tick(specs.length);
      return [...indexes.map(index => rows[0][index]), ...specs.map(({ fn, type }) => convert(fn([sourceGroup]), type))];
    }));
  });
  bind('Table.Join', [4, 7], ([left, leftKey, right, rightKey, kind, algorithm, comparers]) => {
    const lhs = table(left);
    const rhs = table(right);
    const keys = joinIndexes(lhs, leftKey, rhs, rightKey);
    const mode = kind == null ? 0 : number(kind);
    if (!Number.isInteger(mode) || mode < 0 || mode > 7) throw new Error('Choose a valid join kind.');
    if (algorithm != null && algorithm !== 0 || comparers != null) {
      throw new Error('Table.Join supports the default join algorithm and key comparison.');
    }
    const fromRight = mode === 2 || mode === 5 || mode === 7;
    const source = fromRight ? rhs : lhs;
    const sourceKeys = fromRight ? keys.rhs : keys.lhs;
    const indexedKeys = fromRight ? keys.lhs : keys.rhs;
    const indexed = rowsByKey(fromRight ? lhs : rhs, indexedKeys);
    tick(source.rows.length * sourceKeys.length);
    if (mode >= 4) {
      const keepMatches = mode === 6 || mode === 7;
      return makeTable(source.columns, source.rows.filter(row => indexed.has(keyOf(row, sourceKeys)) === keepMatches));
    }

    const shared = new Map<number, number>();
    for (const [position, column] of keys.lhs.entries()) {
      const other = keys.rhs[position];
      if (lhs.columns[column] === rhs.columns[other]) shared.set(column, other);
    }
    const sharedRight = new Set(shared.values());
    const additional = rhs.columns.flatMap((_, column) => sharedRight.has(column) ? [] : [column]);
    const columns = [...lhs.columns, ...additional.map(column => rhs.columns[column])];
    if (new Set(columns).size !== columns.length) throw new Error('Rename or prefix duplicate join columns before joining.');
    const output: Value[][] = [];
    const append = (leftRow?: Value[], rightRow?: Value[]) => {
      checkTableSize(columns.length, output.length + 1);
      tick(columns.length);
      const leftValues = leftRow ?? lhs.columns.map((_, column) => {
        const sharedIndex = shared.get(column);
        return sharedIndex === undefined ? null : rightRow?.[sharedIndex] ?? null;
      });
      output.push([...leftValues, ...additional.map(column => rightRow?.[column] ?? null)]);
    };

    const unmatchedRight = mode === 3 ? new Set(indexed.keys()) : undefined;
    for (const row of source.rows) {
      const key = keyOf(row, sourceKeys);
      const matches = indexed.get(key);
      if (matches) {
        unmatchedRight?.delete(key);
        for (const match of matches) {
          if (fromRight) append(match, row);
          else append(row, match);
        }
      } else if (fromRight) append(undefined, row);
      else if (mode !== 0) append(row);
    }
    if (unmatchedRight) {
      tick(rhs.rows.length * keys.rhs.length);
      for (const row of rhs.rows) if (unmatchedRight.has(keyOf(row, keys.rhs))) append(undefined, row);
    }
    return makeTable(columns, output);
  });
  bind('Table.NestedJoin', [5, 6], ([left, leftKey, right, rightKey, column, kind]) => {
    const lhs = table(left);
    const rhs = table(right);
    const { lhs: leftIndexes, rhs: rightIndexes } = joinIndexes(lhs, leftKey, rhs, rightKey);
    const mode = kind ?? 1;
    if (![0, 1, 4, 6].includes(number(mode))) throw new Error('Supported nested joins are Inner, LeftOuter, LeftAnti, and LeftSemi.');
    const matches = rowsByKey(rhs, rightIndexes);
    tick(lhs.rows.length * leftIndexes.length);
    const rightTables = new Map([...matches].map(([key, rows]) => [key, makeTable(rhs.columns, rows)]));
    const emptyRight = makeTable(rhs.columns, []);
    const columns = [...lhs.columns, text(column)];
    const joined: Value[][] = [];
    for (const row of lhs.rows) {
      const match = rightTables.get(keyOf(row, leftIndexes));
      if (mode === 4 ? match : mode !== 1 && !match) continue;
      checkTableSize(columns.length, joined.length + 1);
      joined.push([...row, match ?? emptyRight]);
    }
    return makeTable(columns, joined);
  });
  bind('Table.ExpandTableColumn', [3, 4], ([input, nestedColumn, selected, renamed]) => {
    const source = table(input);
    const index = indexOf(source, text(nestedColumn));
    const columns = columnNames(selected);
    const aliases = renamed === undefined ? columns : columnNames(renamed);
    if (columns.length !== aliases.length) throw new Error('Every expanded column must have one output name.');
    const expanded = [...source.columns.slice(0, index), ...aliases, ...source.columns.slice(index + 1)];
    const rows: Value[][] = [];
    for (const row of source.rows) {
      const nested = table(row[index]);
      const indexes = columns.map(name => indexOf(nested, name));
      const before = row.slice(0, index);
      const after = row.slice(index + 1);
      const rowCount = Math.max(1, nested.rows.length);
      checkTableSize(expanded.length, rows.length + rowCount);
      tick(rowCount * expanded.length);
      for (const entry of nested.rows.length ? nested.rows : [null]) rows.push([...before, ...indexes.map(column => entry?.[column] ?? null), ...after]);
    }
    return makeTable(expanded, rows);
  });
  bind('Table.FromRecords', [1, 3], ([input, columns, missing]) => {
    const rows = list(input).map(record);
    const schema = tableType(columns)?.columns;
    const inferred = new Set<string>();
    if (columns == null) for (const row of rows) {
      tick(row.size);
      for (const field of row.keys()) inferred.add(field);
      checkTableSize(inferred.size, rows.length);
    }
    const names = schema?.map(column => column.name) ?? (columns == null ? [...inferred] : columnNames(columns));
    const behavior = missing ?? 0;
    if (behavior !== 0 && behavior !== 2) throw new Error('Table.FromRecords supports MissingField.Error and MissingField.UseNull.');
    checkTableSize(names.length, rows.length);
    tick(Math.max(1, names.length) * rows.length);
    return makeTable(names, rows.map(row => names.map((name, index) => {
      const get = row.get(name);
      if (!get && behavior === 0) throw new Error(`Field "${name}" was not found in a source record.`);
      const value = get?.() ?? null;
      return schema ? convert(value, schema[index].type) : value;
    })));
  });
  bind('Table.FromRows', [1, 2], ([input, columns]) => tableFromRows(list(input).map(list), columns, null, 1, tick));
  bind('Splitter.SplitByNothing', 0, () => ([value]) => [value]);
  bind('Table.FromList', [1, 5], ([input, splitter, columns, fallback, extra]) => {
    const split = splitter == null ? ([value]: Value[]) => text(value).split(',') : callable(splitter);
    const values = list(input);
    tick(values.length);
    return tableFromRows(values.map(value => list(split([value]))), columns, fallback ?? null, extra ?? 1, tick);
  });
  bind('Table.ExpandRecordColumn', [3, 4], ([input, nestedColumn, selected, renamed]) => {
    const source = table(input);
    const index = indexOf(source, text(nestedColumn));
    const names = columnNames(selected);
    const aliases = renamed == null ? names : columnNames(renamed);
    if (aliases.length !== names.length) throw new Error('Every expanded field needs one output column name.');
    const columns = [...source.columns.slice(0, index), ...aliases, ...source.columns.slice(index + 1)];
    checkTableSize(columns.length, source.rows.length);
    tick(Math.max(1, columns.length) * source.rows.length);
    return makeTable(columns, source.rows.map(row => {
      const value = row[index];
      const object = value === null ? undefined : record(value);
      return [...row.slice(0, index), ...names.map(name => object?.get(name)?.() ?? null), ...row.slice(index + 1)];
    }));
  });
  bind('Table.ExpandListColumn', 2, ([input, column]) => {
    const source = table(input);
    const index = indexOf(source, text(column));
    const rows: Value[][] = [];
    for (const row of source.rows) {
      const value = row[index];
      const items = value === null ? [null] : Array.isArray(value) ? value : (() => {
        const nested = table(value);
        return nested.rows.map(child => rowRecord(nested, child));
      })();
      checkTableSize(source.columns.length, rows.length + items.length);
      tick(source.columns.length * items.length);
      const left = row.slice(0, index), right = row.slice(index + 1);
      for (const item of items) rows.push([...left, item, ...right]);
    }
    return makeTable(source.columns, rows);
  });
  bind('Record.Field', 2, ([input, field]) => {
    const name = text(field);
    const get = record(input).get(name);
    if (!get) throw new Error(`Field "${name}" was not found.`);
    return get();
  });
  bind('Record.FieldOrDefault', [2, 3], ([input, field, fallback]) => {
    const get = record(input).get(text(field));
    return get ? get() : fallback ?? null;
  });
  bind('Record.FieldNames', 1, ([input]) => [...record(input).keys()]);
  bind('Record.FieldValues', 1, ([input]) => [...record(input).values()].map(get => get()));
  bind('Record.HasFields', 2, ([input, fields]) => {
    const source = record(input);
    return columnNames(fields).every(name => source.has(name));
  });
  bind('Record.ToTable', 1, ([input]) => makeTable(['Name', 'Value'], [...record(input)].map(([name, get]) => [name, get()])));

  bind('List.Count', 1, ([input]) => list(input).length);
  bind('List.NonNullCount', 1, ([input]) => list(input).filter(value => value !== null).length);
  bind('List.RemoveNulls', 1, ([input]) => list(input).filter(value => value !== null));
  bind('List.First', [1, 2], ([input, fallback]) => {
    const values = list(input);
    return values.length ? values[0] : fallback ?? null;
  });
  bind('List.Last', [1, 2], ([input, fallback]) => {
    const values = list(input);
    return values.length ? values.at(-1)! : fallback ?? null;
  });
  bind('List.Transform', 2, ([input, transform]) => {
    const apply = callable(transform);
    return list(input).map(value => { tick(); return apply([value]); });
  });
  bind('List.Select', 2, ([input, predicate]) => {
    const test = callable(predicate);
    return list(input).filter(value => { tick(); const match = test([value]); return match !== null && logical(match); });
  });
  bind('List.ReplaceValue', 4, ([input, oldValue, newValue, replacer]) => {
    const apply = callable(replacer);
    const elements = list(input);
    tick(elements.length);
    return elements.map(value => apply([value, oldValue, newValue]));
  });
  bind('List.Distinct', [1, 2], ([input, criteria]) => {
    const seen = new Set<string>();
    const select = criteria == null ? undefined : callable(criteria);
    return list(input).filter(value => {
      tick();
      const key = JSON.stringify(scalarKey(select ? select([value]) : value));
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  });
  for (const [name, direction] of [['List.Max', 1], ['List.Min', -1]] as const) {
    bind(name, [1, 4], ([input, fallback, criteria, includeNulls]) => {
      const select = criteria == null ? undefined : callable(criteria);
      const allowNull = includeNulls == null || logical(includeNulls);
      let selected: { value: Value; key: Value } | undefined;
      for (const value of list(input)) {
        tick();
        if (value === null && !allowNull) continue;
        const key = select ? select([value]) : value;
        if (!selected || compareScalars(key, selected.key) * direction > 0) selected = { value, key };
      }
      return selected ? selected.value : fallback ?? null;
    });
  }
  for (const name of ['List.Sum', 'List.Average'] as const) bind(name, 1, ([input]) => {
    const values = list(input).filter(value => value !== null);
    tick(values.length);
    if (!values.length) return null;
    const total = values.reduce<number>((sum, value) => sum + number(value), 0);
    return name === 'List.Sum' ? total : total / values.length;
  });

  bind('Replacer.ReplaceValue', 3, ([value, oldValue, newValue]) => valuesEqual(value, oldValue) ? newValue : value);
  for (const name of ['Replacer.ReplaceText', 'Text.Replace']) {
    bind(name, 3, ([value, oldValue, newValue]) => replaceText(value, oldValue, newValue));
  }
  bind('Text.Length', 1, ([value]) => value === null ? null : text(value).length);
  bind('Text.Repeat', 2, ([value, count]) => {
    const repetitions = number(count);
    if (!Number.isSafeInteger(repetitions) || repetitions < 0) throw new Error('Choose a nonnegative number of repetitions.');
    if (value === null) return null;
    const original = text(value);
    if (original.length * repetitions > maxQueryFileBytes) throw new Error('The repeated text exceeds the query text size limit.');
    return original.repeat(repetitions);
  });
  bind('Text.Trim', 1, ([value]) => value === null ? null : text(value).trim());
  bind('Text.Upper', 1, ([value]) => value === null ? null : text(value).toUpperCase());
  bind('Text.Lower', 1, ([value]) => value === null ? null : text(value).toLowerCase());
  bind('Text.From', 1, ([value]) => convert(value, 'text'));
  bind('Text.Combine', [1, 2], ([input, separator]) => {
    const values = list(input).filter(value => value !== null).map(text);
    tick(values.length);
    const joiner = separator == null ? '' : text(separator);
    const length = values.reduce((total, value) => total + value.length, Math.max(0, values.length - 1) * joiner.length);
    if (length > maxQueryFileBytes) throw new Error('The resulting text exceeds the query size limit.');
    return values.join(joiner);
  });
  bind('Number.From', 1, ([value]) => toNumber(value));

  for (const [name, member] of members) {
    env.set(name, lazyEntry(name, () => {
      if (member.resultKind !== ResultKind.Ok) throw new Error(member.error.message);
      return evaluate(member.ast, env);
    }));
  }
  const execute = active !== undefined ? env.get(active) : undefined;
  const output = table(execute ? execute() : evaluate(ast, env));
  if (!output.columns.length) throw new Error('The result has no columns.');
  const formats: Record<number, Record<number, string>> = {};
  const contents = output.rows.map((row, index) => row.map((cell, column) => {
    if (isTemporal(cell)) {
      const { value, format } = worksheetTemporalCell(cell, date1904);
      (formats[index + 1] ??= {})[column] = format;
      return value;
    }
    if (!isScalar(cell)) throw new Error('Expand lists, records, and tables into scalar columns before copying into a sheet.');
    if (typeof cell === 'number' && !Number.isFinite(cell)) throw new Error('The result contains a non-finite number.');
    return cell;
  }));
  const result = [output.columns, ...contents];
  return Object.keys(formats).length ? { rows: result, numberFormat: (row, column) => formats[row]?.[column] } : { rows: result };
}
