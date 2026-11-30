import { Inject, Injector, Plugin, UniverInstanceType } from '@univerjs/core';
import { ArrayValueObject, BaseFunction, BaseReferenceObject, type BaseValueObject, BooleanValueObject, FunctionType, IFunctionService, StringValueObject } from '@univerjs/engine-formula';
import { PivotByFunction } from './pivot-by';
import { TrimRangeFunction } from './trim-range';

class IsOmittedFunction extends BaseFunction {
  override minParams = 1;
  override maxParams = 1;
  override needsReferenceObject = true;

  override calculate(value: BaseValueObject | BaseReferenceObject) {
    return BooleanValueObject.create(!(value instanceof BaseReferenceObject) && value.isNull());
  }
}

class FullWidthFunction extends BaseFunction {
  override minParams = 1;
  override maxParams = 1;

  override calculate(value: BaseValueObject) {
    const convert = (cell: BaseValueObject) => {
      if (cell.isError()) return cell;
      const input = cell.isNull() ? '' : cell.isBoolean() ? String(cell.getValue()).toUpperCase() : String(cell.getValue());
      // Restrict normalization to half-width kana so unrelated compatibility characters stay intact.
      const fullWidth = input.replace(/[ -~]|[\uff61-\uff9f]+/g, part => {
        const code = part.charCodeAt(0);
        if (code < 127) return code === 32 ? '\u3000' : String.fromCharCode(code + 0xfee0);
        return part.normalize('NFKC').replace(/\u3099/g, '\u309b').replace(/\u309a/g, '\u309c');
      });
      return StringValueObject.create(fullWidth);
    };
    if (!(value instanceof ArrayValueObject)) return convert(value);
    if (value.getRowCount() === 1 && value.getColumnCount() === 1) return convert(value.getFirstCell());
    return value.mapValue(convert);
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
      new PivotByFunction(functions),
      new FullWidthFunction('JIS'),
      new FullWidthFunction('DBCS'),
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
    }, {
      functionName: 'JIS',
      functionType: FunctionType.Text,
      abstract: 'Convert half-width Latin characters and katakana to full width.',
      description: 'Convert half-width text to full width, including Japanese katakana. Excel uses DBCS as the English function name.',
      functionParameter: [
        { name: 'text', detail: 'The text or cell to convert.', example: 'A1', require: 1, repeat: 0 },
      ],
    }, {
      functionName: 'PIVOTBY',
      functionType: FunctionType.Lookup,
      abstract: 'Summarize a range by row and column categories.',
      description: 'Group values by row and column, then spill a summary into the worksheet.',
      functionParameter: [
        { name: 'row_fields', detail: 'The fields to group down the rows.', example: 'A2:A20', require: 1, repeat: 0 },
        { name: 'column_fields', detail: 'The fields to group across the columns.', example: 'B2:B20', require: 1, repeat: 0 },
        { name: 'values', detail: 'The values to aggregate.', example: 'C2:C20', require: 1, repeat: 0 },
        { name: 'function', detail: 'An aggregation such as SUM, AVERAGE, COUNTA, PERCENTOF, or a LAMBDA.', example: 'SUM', require: 1, repeat: 0 },
        { name: 'field_headers', detail: 'Choose how to read and display field headers.', example: '3', require: 0, repeat: 0 },
        { name: 'row_total_depth', detail: 'Control row totals and subtotals.', example: '1', require: 0, repeat: 0 },
        { name: 'row_sort_order', detail: 'Sort by a row field or aggregated value.', example: '-2', require: 0, repeat: 0 },
        { name: 'column_total_depth', detail: 'Control column totals and subtotals.', example: '1', require: 0, repeat: 0 },
        { name: 'column_sort_order', detail: 'Sort by a column field or aggregated value.', example: '1', require: 0, repeat: 0 },
        { name: 'filter_array', detail: 'Include rows whose filter value is TRUE.', example: 'D2:D20="Active"', require: 0, repeat: 0 },
        { name: 'relative_to', detail: 'Choose the total for a two-argument aggregation such as PERCENTOF.', example: '0', require: 0, repeat: 0 },
      ],
    }));
  }
}

Inject(Injector)(ClearcellWorksheetFunctionsPlugin, undefined, 1);
