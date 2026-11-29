import { Inject, Injector, Plugin, UniverInstanceType, type IRange } from '@univerjs/core';
import { BaseFunction, BaseReferenceObject, type BaseValueObject, ErrorType, ErrorValueObject, FUNCTION_NAMES_LOOKUP, IFunctionService } from '@univerjs/engine-formula';
import type { Scalar } from '../analytics';
import { pivotLookupPosition, type PivotLookup } from '../pivot-lookup';

type Argument = BaseValueObject | BaseReferenceObject;
type ResolveReport = (unitId: string, sheetId: string, anchor: IRange) => { range: IRange; lookup: PivotLookup } | undefined;
const functionName = FUNCTION_NAMES_LOOKUP.GETPIVOTDATA;
const argumentValue = (value: Argument) => value instanceof BaseReferenceObject ? value.getCellByPosition() : value;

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
    const error = values.find(value => value.isError());
    if (error) return error;
    if (values.some(value => value.isArray())) return this.fallback(args);
    const [dataField, ...criteria] = values;
    const pairs: [string, Scalar][] = [];
    for (let index = 0; index < criteria.length; index += 2) {
      const item = criteria[index + 1];
      pairs.push([String(criteria[index].getValue()), item.isNull() ? null : item.getValue()]);
    }
    const position = pivotLookupPosition(report.lookup, report.range, String(dataField.getValue()), pairs);
    return position ? anchor.getCellByPosition(position.startRow, position.startColumn) : ErrorValueObject.create(ErrorType.REF);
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
