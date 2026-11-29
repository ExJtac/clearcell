import { Inject, Injector, Plugin, UniverInstanceType, type IRange } from '@univerjs/core';
import { ArrayValueObject, BaseFunction, BaseReferenceObject, type BaseValueObject, ErrorType, ErrorValueObject, FUNCTION_NAMES_LOOKUP, IFunctionService, NumberValueObject } from '@univerjs/engine-formula';
import type { Scalar } from '../analytics';
import { pivotLookupPosition, type PivotLookup } from '../pivot-lookup';

type Argument = BaseValueObject | BaseReferenceObject;
type Report = { range: IRange; lookup: PivotLookup };
type ResolveReport = (unitId: string, sheetId: string, anchor: IRange) => Report | undefined;
const functionName = FUNCTION_NAMES_LOOKUP.GETPIVOTDATA;

function argumentValue(value: Argument) {
  if (!(value instanceof BaseReferenceObject)) return value;
  return value.getRowCount() === 1 && value.getColumnCount() === 1 ? value.getCellByPosition() : value.toArrayValueObject();
}

class GetPivotDataFunction extends BaseFunction {
  override minParams = 2;
  override maxParams = 254;
  override needsReferenceObject = true;

  constructor(private readonly resolve: ResolveReport, private readonly original: BaseFunction) { super(functionName); }

  override calculate(...args: Argument[]) {
    const anchor = args[1];
    if (args.length < 2 || args.length % 2 !== 0 || !(anchor instanceof BaseReferenceObject)) return this.fallback(args);
    const report = this.resolve(anchor.getUnitId(), anchor.getSheetId(), anchor.getRangePosition());
    if (!report) return this.fallback(args);
    const values = args.filter((_, index) => index !== 1).map(argumentValue);
    const arrays = values.filter(value => value instanceof ArrayValueObject);
    if (!arrays.length) return this.lookupCell(anchor, report, values);
    if (arrays.some(array => !array.getRowCount() || !array.getColumnCount())) return ErrorValueObject.create(ErrorType.REF);
    const rowCount = Math.max(...arrays.map(array => array.getRowCount()));
    const columnCount = Math.max(...arrays.map(array => array.getColumnCount()));
    const missing = ErrorValueObject.create(ErrorType.NA);
    const calculateValueList = Array.from({ length: rowCount }, (_, row) => Array.from({ length: columnCount }, (_, column) => {
      const criteria = values.map(value => value instanceof ArrayValueObject
        ? value.get(value.getRowCount() === 1 ? 0 : row, value.getColumnCount() === 1 ? 0 : column) ?? missing : value);
      return this.lookupCell(anchor, report, criteria);
    }));
    return ArrayValueObject.create({ calculateValueList, rowCount, columnCount, unitId: '', sheetId: '', row: -1, column: -1 }, this.getDateSystem());
  }

  private lookupCell(anchor: BaseReferenceObject, report: Report, values: BaseValueObject[]) {
    const error = values.find(value => value.isError());
    if (error) return error;
    const [dataField, ...criteria] = values;
    const pairs: [string, Scalar][] = [];
    for (let index = 0; index < criteria.length; index += 2) {
      const item = criteria[index + 1];
      pairs.push([String(criteria[index].getValue()), item.isNull() ? null : item.getValue()]);
    }
    const position = pivotLookupPosition(report.lookup, report.range, String(dataField.getValue()), pairs);
    if (!position) return ErrorValueObject.create(ErrorType.REF);
    const result = anchor.getCellByPosition(position.startRow, position.startColumn);
    return result.isNull() ? NumberValueObject.create(0) : result;
  }

  private fallback(args: Argument[]) {
    const calculate = this.original.calculate as (...variants: Argument[]) => ReturnType<BaseFunction['calculate']>;
    return calculate.call(this.original, ...args);
  }
}

export class ClearcellGetPivotDataPlugin extends Plugin {
  static pluginName = 'clearcell.getpivotdata';
  static type = UniverInstanceType.UNIVER_SHEET;

  constructor(private readonly resolve: ResolveReport, protected readonly _injector: Injector) { super(); }

  override onReady() {
    const service = this._injector.get(IFunctionService);
    const original = service.getExecutor(functionName);
    if (original && !(original instanceof GetPivotDataFunction)) service.registerExecutors(new GetPivotDataFunction(this.resolve, original));
  }
}

Inject(Injector)(ClearcellGetPivotDataPlugin, undefined, 1);
