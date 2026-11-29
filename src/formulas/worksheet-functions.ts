import { Inject, Injector, Plugin, UniverInstanceType } from '@univerjs/core';
import { BaseFunction, BaseReferenceObject, type BaseValueObject, BooleanValueObject, FunctionType, IFunctionService } from '@univerjs/engine-formula';
import { TrimRangeFunction } from './trim-range';

class IsOmittedFunction extends BaseFunction {
  override minParams = 1;
  override maxParams = 1;
  override needsReferenceObject = true;

  override calculate(value: BaseValueObject | BaseReferenceObject) {
    return BooleanValueObject.create(!(value instanceof BaseReferenceObject) && value.isNull());
  }
}

export class ClearcellWorksheetFunctionsPlugin extends Plugin {
  static pluginName = 'clearcell.worksheet-functions';
  static type = UniverInstanceType.UNIVER_SHEET;

  constructor(_config: unknown, protected readonly _injector: Injector) { super(); }

  override onReady() {
    const functions = this._injector.get(IFunctionService);
    functions.registerExecutors(
      new IsOmittedFunction('ISOMITTED'),
      new TrimRangeFunction('TRIMRANGE'),
      new TrimRangeFunction('_TRO_LEADING', 1),
      new TrimRangeFunction('_TRO_TRAILING', 2),
      new TrimRangeFunction('_TRO_ALL', 3),
    );
    this.disposeWithMe(functions.registerDescriptions({
      functionName: 'TRIMRANGE',
      functionType: FunctionType.Lookup,
      abstract: 'Trim blank rows and columns from the outer edges of a range.',
      description: 'Trim blank rows and columns from the outer edges of a range or array.',
      functionParameter: [
        { name: 'range', detail: 'The range or array to trim.', example: 'A2:D100', require: 1, repeat: 0 },
        { name: 'trim_rows', detail: '0 keeps all rows. 1 trims leading blanks, 2 trailing blanks, and 3 both.', example: '3', require: 0, repeat: 0 },
        { name: 'trim_columns', detail: '0 keeps all columns. 1 trims leading blanks, 2 trailing blanks, and 3 both.', example: '3', require: 0, repeat: 0 },
      ],
    }, {
      functionName: 'ISOMITTED',
      functionType: FunctionType.Information,
      abstract: 'Check whether a LAMBDA argument was skipped.',
      description: 'Return TRUE when the specified LAMBDA argument was skipped.',
      functionParameter: [
        { name: 'argument', detail: 'The LAMBDA parameter to check.', example: 'value', require: 1, repeat: 0 },
      ],
    }));
  }
}

Inject(Injector)(ClearcellWorksheetFunctionsPlugin, undefined, 1);
