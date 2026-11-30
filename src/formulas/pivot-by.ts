import {
  ArrayValueObject, type BaseAstNode, BaseFunction, BaseReferenceObject, BaseValueObject, ErrorType, ErrorValueObject,
  type FunctionVariantType, type IFunctionService, LambdaValueObjectObject, NullValueObject, StringValueObject,
} from '@univerjs/engine-formula';
import { pivotReducerNames } from './excel-syntax';

type Input = { rows: number; columns: number; at: (row: number, column: number) => BaseValueObject };
type Group = { path: BaseValueObject[]; parent?: Group; children: Map<string, Group> };
type Aggregate = { name: string; relative: boolean; run: (values: ArrayValueObject, total: ArrayValueObject) => BaseValueObject };
type Bucket = { records: number[]; results: Map<string, BaseValueObject> };
type Buckets = Map<Group, Map<Group, Bucket>>;
const empty = StringValueObject.create('');
const invalid = () => ErrorValueObject.create(ErrorType.VALUE);
const text = (value: string) => StringValueObject.create(value);
const group = (path: BaseValueObject[] = [], parent?: Group): Group => ({ path, parent, children: new Map() });
const pivotCollator = new Intl.Collator('en-US', { sensitivity: 'accent' });

function matrix(value: FunctionVariantType | null | undefined): Input | ErrorValueObject | undefined {
  const source = value instanceof BaseReferenceObject ? value.toArrayValueObject() : value;
  if (!source || source.isNull()) return undefined;
  if (source instanceof ErrorValueObject) return source;
  if (source instanceof ArrayValueObject) return {
    rows: source.getRowCount(), columns: source.getColumnCount(), at: (row, column) => source.get(row, column) ?? NullValueObject.create(),
  };
  return { rows: 1, columns: 1, at: () => source };
}

function numericOptions(value: FunctionVariantType | null | undefined, vector = false) {
  const input = matrix(value);
  if (!input || input instanceof ErrorValueObject) return input;
  if (input.rows !== 1 && input.columns !== 1 || !vector && input.rows * input.columns !== 1) return invalid();
  const result: number[] = [];
  for (let index = 0; index < input.rows * input.columns; index++) {
    const item = input.at(input.rows === 1 ? 0 : index, input.columns === 1 ? 0 : index);
    if (item instanceof ErrorValueObject) return item;
    if (!item.isNumber() || !Number.isInteger(item.getValue())) return invalid();
    result.push(Number(item.getValue()));
  }
  return result;
}

function addPath(root: Group, input: Input | undefined, index: number) {
  const result = [root];
  let parent = root;
  for (let field = 0; field < (input?.columns ?? 0); field++) {
    const value = input!.at(index, field);
    if (value instanceof ErrorValueObject) return value;
    const key = value.isNull() ? 'blank' : JSON.stringify([typeof value.getValue(), value.isString() ? String(value.getValue()).toLowerCase() : value.getValue()]);
    let child = parent.children.get(key);
    if (!child) parent.children.set(key, child = group([...parent.path, value.isNull() ? empty : value], parent));
    result.push(child);
    parent = child;
  }
  return result;
}

function orderedAxis(root: Group, fields: number, depth: number, sort: number[], measure: (group: Group, index: number) => BaseValueObject) {
  if (!fields) return [root];
  const output: Group[] = [];
  const displayed = (entry: Group) => entry.path.length === fields || entry.path.length < Math.abs(depth);
  const visit = (entry: Group) => {
    if (depth < 0 && displayed(entry)) output.push(entry);
    const field = entry.path.length + 1;
    const sortDetails = depth >= -1 || field < Math.abs(depth);
    const order = sort.find(sign => Math.abs(sign) === field || sortDetails && Math.abs(sign) > fields) ?? field;
    const selected = Math.abs(order);
    const rank = (value: BaseValueObject) => value.isNumber() ? 0 : value.isString() ? 1 : value.isBoolean() ? 2 : 3;
    const compare = (a: BaseValueObject, b: BaseValueObject) => rank(a) - rank(b)
      || (a.isNumber() && b.isNumber() ? Number(a.getValue()) - Number(b.getValue()) : pivotCollator.compare(String(a.getValue()), String(b.getValue())));
    const sorted = [...entry.children.values()].sort((a, b) => (order < 0 ? -1 : 1) * (selected > fields
      ? compare(measure(a, selected - fields - 1), measure(b, selected - fields - 1))
      : compare(a.path[field - 1], b.path[field - 1]))
      || compare(a.path[field - 1], b.path[field - 1]));
    sorted.forEach(visit);
    if (depth >= 0 && displayed(entry)) output.push(entry);
  };
  visit(root);
  return output;
}

function labels(entry: Group, fields: number, depth: number) {
  return Array.from({ length: fields }, (_, index) => entry.path[index]
    ?? (!index && !entry.parent ? text(Math.abs(depth) > 1 ? 'Grand Total' : 'Total') : empty));
}

function array(values: BaseValueObject[][]) {
  return ArrayValueObject.create({
    calculateValueList: values, rowCount: values.length, columnCount: values[0]?.length ?? 0,
    unitId: '', sheetId: '', row: -1, column: -1,
  });
}

export class PivotByFunction extends BaseFunction {
  override minParams = 4;
  override maxParams = 11;
  override needsAstChildren = true;
  override needsReferenceObject = true;
  override needsSheetRowColumnCount = true;

  constructor(private readonly functions: IFunctionService) { super('PIVOTBY'); }

  private reducer(node: BaseAstNode, get: Parameters<BaseFunction['calculateAst']>[1]): Aggregate | undefined {
    const name = node.getToken().trim().toUpperCase().replace(/^_XLETA\./, '');
    const executor = pivotReducerNames.has(name) ? this.functions.getExecutor(name) : undefined;
    if (executor) {
      return { name, relative: name === 'PERCENTOF', run: (values, total) => {
        const result = name === 'PERCENTOF' ? executor.calculate(values, total) : executor.calculate(values);
        return result instanceof BaseValueObject ? result : invalid();
      } };
    }
    const lambda = get(node);
    if (!(lambda instanceof LambdaValueObjectObject)) return undefined;
    const arity = lambda.getLambdaPrivacyVarKeys().length;
    if (arity !== 1 && arity !== 2) return undefined;
    return { name: 'LAMBDA', relative: arity === 2, run: (values, total) => {
      const result = arity === 2 ? lambda.execute(values, total) : lambda.execute(values);
      return result instanceof BaseValueObject ? result : invalid();
    } };
  }

  override calculateAst(children: BaseAstNode[], get: Parameters<BaseFunction['calculateAst']>[1]) {
    const variant = (index: number) => children[index] ? get(children[index]) ?? undefined : undefined;
    const rowFields = matrix(variant(0)), colFields = matrix(variant(1)), values = matrix(variant(2)), filter = matrix(variant(9));
    if (rowFields instanceof ErrorValueObject) return rowFields;
    if (colFields instanceof ErrorValueObject) return colFields;
    if (values instanceof ErrorValueObject) return values;
    if (filter instanceof ErrorValueObject) return filter;
    if (!values || (!rowFields && !colFields)) return invalid();
    if (!values.rows || !values.columns || [rowFields, colFields].some(field => field && (field.rows !== values.rows || !field.columns))) return invalid();

    const combine = children[3].getToken().toUpperCase().replace(/^_XLFN\./, '');
    const reducerNodes = combine === 'HSTACK' || combine === 'VSTACK' ? children[3].getChildren() : [children[3]];
    const reducers = reducerNodes.map(node => this.reducer(node, get));
    if (!reducers.length || reducers.some(reducer => !reducer)) return invalid();
    const aggregators = reducers as Aggregate[];
    const rowCount = rowFields?.columns ?? 0, colCount = colFields?.columns ?? 0;
    const options = [4, 5, 6, 7, 8, 10].map(index => numericOptions(variant(index), index === 6 || index === 8));
    const optionError = options.find(value => value instanceof ErrorValueObject);
    if (optionError instanceof ErrorValueObject) return optionError;
    const [headersArg, rowDepthArg, rowSort = [], colDepthArg, colSort = [], relativeArg] = options as (number[] | undefined)[];
    const headers = headersArg?.[0], relative = relativeArg?.[0] ?? 0;
    // Sorting by an aggregate includes the hierarchy totals used to order the groups.
    const rowDepth = rowDepthArg?.[0] ?? (rowSort.some(index => Math.abs(index) > rowCount) ? rowCount : 1);
    const colDepth = colDepthArg?.[0] ?? (colSort.some(index => Math.abs(index) > colCount) ? colCount : 1);
    if (headers !== undefined && (headers < 0 || headers > 3) || relative < 0 || relative > 4
      || Math.abs(rowDepth) > Math.max(1, rowCount) || Math.abs(colDepth) > Math.max(1, colCount)) return invalid();
    const sortValid = (sort: number[], fields: number) => sort.every(index => index !== 0 && Math.abs(index) <= fields + values.columns
      && (sort.length === 1 || Math.abs(index) <= fields));
    if (!sortValid(rowSort, rowCount) || !sortValid(colSort, colCount)) return invalid();

    const inputHeaders = headers === 1 || headers === 3 || (headers === undefined && values.rows > 1 && values.at(0, 0).isString() && values.at(1, 0).isNumber());
    const showHeaders = headers === 2 || headers === 3;
    const start = inputHeaders ? 1 : 0;
    if (filter && (filter.columns !== 1 || filter.rows !== values.rows && filter.rows !== values.rows - start)) return invalid();
    const rowRoot = group(), colRoot = group();
    const buckets: Buckets = new Map();
    for (let index = start; index < values.rows; index++) {
      if (filter) {
        const include = filter.at(index - (filter.rows === values.rows ? 0 : start), 0);
        if (include instanceof ErrorValueObject) return include;
        if (include.isNull() || (include.isBoolean() || include.isNumber()) && !include.getValue()) continue;
        if (!include.isBoolean() && !include.isNumber()) return invalid();
      }
      const rows = addPath(rowRoot, rowFields, index), cols = addPath(colRoot, colFields, index);
      if (rows instanceof ErrorValueObject) return rows;
      if (cols instanceof ErrorValueObject) return cols;
      for (const row of rows) {
        let line = buckets.get(row);
        if (!line) buckets.set(row, line = new Map());
        for (const column of cols) {
          let cell = line.get(column);
          if (!cell) line.set(column, cell = { records: [], results: new Map() });
          cell.records.push(index);
        }
      }
    }
    if (!buckets.size) return ErrorValueObject.create(ErrorType.CALC);

    const getBucket = (row: Group, column: Group) => buckets.get(row)?.get(column);
    const vector = (records: number[], field: number) => array(records.map(index => [values.at(index, field)]));
    const measure = (row: Group, column: Group, field: number, aggregator: Aggregate, aggregateIndex: number) => {
      const cell = getBucket(row, column);
      if (!cell) return empty;
      const key = field + ':' + aggregateIndex;
      const previous = cell.results.get(key);
      if (previous) return previous;
      const denominator = relative === 0 ? getBucket(rowRoot, column)
        : relative === 1 ? getBucket(row, colRoot)
          : relative === 2 ? getBucket(rowRoot, colRoot)
            : relative === 3 ? getBucket(row, column.parent ?? column) : getBucket(row.parent ?? row, column);
      const data = vector(cell.records, field);
      const result = aggregator.run(data, aggregator.relative && denominator !== cell ? vector(denominator?.records ?? [], field) : data);
      const scalar = result.isArray() || result.isLambda() ? ErrorValueObject.create(ErrorType.CALC) : result;
      cell.results.set(key, scalar);
      return scalar;
    };
    const rows = orderedAxis(rowRoot, rowCount, rowDepth, rowSort, (row, field) => measure(row, colRoot, field, aggregators[0], 0));
    const cols = orderedAxis(colRoot, colCount, colDepth, colSort, (column, field) => measure(rowRoot, column, field, aggregators[0], 0));
    const useRows = combine === 'VSTACK' && aggregators.length > 1;
    const horizontal = useRows ? [aggregators[0]] : aggregators;
    const columnCount = rowCount + Number(useRows) + cols.length * values.columns * horizontal.length;
    const reportRows = colCount + Number(showHeaders && colCount > 0) + Number(showHeaders)
      + Number(horizontal.length > 1) + rows.length * (useRows ? aggregators.length : 1);
    if (columnCount + this.column > this._columnCount || reportRows + this.row > this._rowCount) return ErrorValueObject.create(ErrorType.SPILL);
    const rowHeading = (name: string, field: number, input?: Input) => inputHeaders && input ? input.at(0, field) : text(name + ' ' + (field + 1));
    const layout = cols.flatMap(column => Array.from({ length: values.columns }, (_, field) => horizontal.map((_, reducer) => ({ column, field, reducer }))).flat());
    const output: BaseValueObject[][] = [];
    const prefix = (at: (index: number) => BaseValueObject = () => empty) => Array.from({ length: rowCount }, (_, index) => at(index));
    const prefixWithReducer = (at?: (index: number) => BaseValueObject) => [...prefix(at), ...(useRows ? [empty] : [])];
    if (colCount && showHeaders) {
      output.push([...prefixWithReducer(), ...layout.map((_, index) => index < colCount ? rowHeading('Column', index, colFields) : empty)]);
    }
    for (let level = 0; level < colCount; level++) {
      output.push([...prefixWithReducer(), ...layout.map(item => labels(item.column, colCount, colDepth)[level])]);
    }
    if (horizontal.length > 1) output.push([...prefixWithReducer(), ...layout.map(({ reducer }) => text(horizontal[reducer].name))]);
    if (showHeaders) output.push([
      ...prefixWithReducer(index => rowHeading('Row', index, rowFields)),
      ...layout.map(({ field }) => rowHeading('Value', field, values)),
    ]);
    for (const row of rows) {
      const display = labels(row, rowCount, rowDepth);
      for (const [verticalIndex, reducer] of (useRows ? aggregators : horizontal.slice(0, 1)).entries()) {
        output.push([...display, ...(useRows ? [text(reducer.name)] : []), ...layout.map(item => {
          const index = useRows ? verticalIndex : item.reducer;
          if (colCount && values.columns > 1 && item.column === colRoot) return empty;
          return measure(row, item.column, item.field, aggregators[index], index);
        })]);
      }
    }
    return array(output);
  }
}
