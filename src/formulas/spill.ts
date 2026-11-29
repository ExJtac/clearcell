import { ICommandService, Inject, Injector, Plugin, UniverInstanceType, type ICellData } from '@univerjs/core';
import { BaseFunction, BaseReferenceObject, type BaseValueObject, ErrorType, ErrorValueObject, IFunctionService } from '@univerjs/engine-formula';
import { SetRangeValuesMutation, type ISetRangeValuesMutationParams } from '@univerjs/sheets';
import { decodeExcelFormula } from './excel-syntax';

class SpillRangeFunction extends BaseFunction {
  override minParams = 1;
  override maxParams = 1;
  override needsReferenceObject = true;

  override calculate(argument: BaseValueObject | BaseReferenceObject) {
    if (!(argument instanceof BaseReferenceObject)) return ErrorValueObject.create(ErrorType.REF);
    const { startRow, startColumn, endRow, endColumn } = argument.getRangePosition();
    if (startRow !== endRow || startColumn !== endColumn || argument.getFirstCell().getValue() === ErrorType.SPILL) {
      return ErrorValueObject.create(ErrorType.REF);
    }
    const range = argument.getCurrentRuntimeActiveArrayFormulaRange()?.[startRow]?.[startColumn]
      ?? argument.getCurrentActiveArrayFormulaRange()?.[startRow]?.[startColumn];
    return range ? this.createReferenceObject(argument, range) : ErrorValueObject.create(ErrorType.REF);
  }
}

export class ClearcellSpillPlugin extends Plugin {
  static pluginName = 'clearcell.spill';
  static type = UniverInstanceType.UNIVER_SHEET;

  constructor(_config: unknown, protected readonly _injector: Injector) { super(); }

  override onReady() {
    this._injector.get(IFunctionService).registerExecutors(new SpillRangeFunction('ANCHORARRAY'));
    this.disposeWithMe(this._injector.get(ICommandService).beforeCommandExecuted(command => {
      if (command.id !== SetRangeValuesMutation.id) return;
      const values = (command.params as ISetRangeValuesMutationParams | undefined)?.cellValue as
        Record<number, Record<number, ICellData | null> | undefined> | undefined;
      for (const row of Object.values(values ?? {})) {
        for (const cell of Object.values(row ?? {})) {
          if (cell?.f && /#|_xlfn\.|\.:|:\./i.test(cell.f)) cell.f = decodeExcelFormula(cell.f);
        }
      }
    }));
  }
}

Inject(Injector)(ClearcellSpillPlugin, undefined, 1);
