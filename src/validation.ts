import { DataValidationErrorStyle, DataValidationOperator, DataValidationStatus, DataValidationType, Inject, Injector, isFormulaString, numfmt, Plugin, UniverInstanceType, type IDataValidationRule } from '@univerjs/core';
import { BaseDataValidator, DataValidationCustomFormulaService, DataValidatorRegistryService, SheetDataValidationModel, SheetsDataValidationValidatorService, TWO_FORMULA_OPERATOR_COUNT, type IValidatorCellInfo } from '@univerjs/preset-sheets-data-validation';
import { SheetInterceptorService, VALIDATE_CELL } from '@univerjs/sheets';

function timeValue(value: unknown) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : undefined;
  if (typeof value !== 'string') return undefined;
  const text = value.trim();
  if (!text) return undefined;
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(text)) {
    const number = Number(text);
    return Number.isFinite(number) ? number : undefined;
  }
  return numfmt.parseTime(text)?.v;
}

export class TimeValidator extends BaseDataValidator {
  id = DataValidationType.TIME;
  title = 'clearcellValidation.time';
  order = 45;
  operators = Object.values(DataValidationOperator);
  scopes = ['sheet'];
  private formulas = this.injector.get(DataValidationCustomFormulaService);

  async parseFormula(rule: IDataValidationRule, unitId: string, sheetId: string, row: number, column: number) {
    const [first, second] = await Promise.all([
      isFormulaString(rule.formula1) ? this.formulas.getCellFormulaValue(unitId, sheetId, rule.uid, row, column).then(result => result?.v) : rule.formula1,
      isFormulaString(rule.formula2) ? this.formulas.getCellFormula2Value(unitId, sheetId, rule.uid, row, column).then(result => result?.v) : rule.formula2,
    ]);
    const formula1 = timeValue(first);
    const formula2 = timeValue(second);
    const needsTwo = rule.operator !== undefined && TWO_FORMULA_OPERATOR_COUNT.includes(rule.operator);
    return { formula1, formula2, isFormulaValid: !rule.operator || (formula1 !== undefined && (!needsTwo || formula2 !== undefined)) };
  }

  validatorFormula(rule: IDataValidationRule) {
    if (!rule.operator) return { success: true };
    const isValid = (value: string | undefined) => isFormulaString(value) || timeValue(value) !== undefined;
    const first = isValid(rule.formula1);
    const second = !TWO_FORMULA_OPERATOR_COUNT.includes(rule.operator) || isValid(rule.formula2);
    const error = this.localeService.t('clearcellValidation.timeCriterion');
    return { success: first && second, formula1: first ? undefined : error, formula2: second ? undefined : error };
  }

  normalizeFormula(rule: IDataValidationRule) {
    const normalize = (source: string | undefined) => {
      if (isFormulaString(source)) return source;
      const parsed = timeValue(source);
      return parsed === undefined ? undefined : String(parsed);
    };
    return { formula1: normalize(rule.formula1), formula2: normalize(rule.formula2) };
  }

  async isValidType({ value }: IValidatorCellInfo) {
    const serial = timeValue(value);
    return serial !== undefined && serial >= 0 && serial < 1;
  }

  transform(cell: IValidatorCellInfo) {
    return { ...cell, value: timeValue(cell.value) ?? NaN };
  }
}

function askAboutInvalidInput(rule: IDataValidationRule, message: string) {
  const style = rule.errorStyle ?? DataValidationErrorStyle.WARNING;
  const stop = style === DataValidationErrorStyle.STOP;
  return new Promise<boolean>(resolve => {
    const dialog = document.createElement('dialog');
    dialog.className = 'validation-alert';
    dialog.setAttribute('aria-labelledby', 'validation-alert-title');
    const form = document.createElement('form');
    const heading = document.createElement('h2');
    heading.id = 'validation-alert-title';
    heading.textContent = rule.errorTitle || (stop ? 'Invalid entry' : style === DataValidationErrorStyle.WARNING ? 'Validation warning' : 'Validation information');
    const description = document.createElement('p');
    description.textContent = message;
    const actions = document.createElement('div');
    actions.className = 'validation-alert-actions';
    if (!stop) {
      const accept = document.createElement('button');
      accept.value = 'accept';
      accept.textContent = 'Keep entry';
      actions.append(accept);
    }
    const reject = document.createElement('button');
    reject.value = 'reject';
    reject.textContent = stop ? 'OK' : 'Discard entry';
    reject.autofocus = true;
    actions.append(reject);
    form.append(heading, description, actions);
    dialog.append(form);
    form.addEventListener('submit', event => {
      event.preventDefault();
      const button = event.submitter;
      dialog.close(button instanceof HTMLButtonElement ? button.value : 'reject');
    });
    dialog.addEventListener('close', () => {
      const accepted = dialog.returnValue === 'accept';
      dialog.remove();
      resolve(accepted);
    }, { once: true });
    document.body.append(dialog);
    dialog.showModal();
  });
}

export class ClearcellValidationPlugin extends Plugin {
  static pluginName = 'clearcell.validation';
  static type = UniverInstanceType.UNIVER_SHEET;

  constructor(_config: unknown, protected _injector: Injector) { super(); }

  onStarting() {
    const registry = this._injector.get(DataValidatorRegistryService);
    this.disposeWithMe(registry.register(this._injector.createInstance(TimeValidator)));
    const model = this._injector.get(SheetDataValidationModel);
    const validator = this._injector.get(SheetsDataValidationValidatorService);
    const stop = this._injector.get(SheetInterceptorService).writeCellInterceptor.intercept(VALIDATE_CELL, {
      priority: 1,
      handler: async (previous, location, next) => {
        const allowed = await previous;
        if (allowed === false) return (await next(Promise.resolve(false))) ?? false;
        const { unitId, subUnitId, row, col } = location;
        const rule = model.getRuleByLocation(unitId, subUnitId, row, col);
        // Use Univer's standard rejection UI for rules without a custom Stop title.
        if (!rule?.showErrorMessage || rule.errorStyle === DataValidationErrorStyle.STOP && !rule.errorTitle) {
          return (await next(Promise.resolve(true))) ?? true;
        }
        const checker = registry.getValidatorItem(rule.type);
        if (!checker || await validator.validatorCell(unitId, subUnitId, row, col) === DataValidationStatus.VALID) {
          return (await next(Promise.resolve(true))) ?? true;
        }
        const accepted = await askAboutInvalidInput(rule, checker.getRuleFinalError(rule, location));
        return (await next(Promise.resolve(accepted))) ?? accepted;
      },
    });
    this.disposeWithMe({ dispose: stop });
  }

  onRendered() {
    const registry = this._injector.get(DataValidatorRegistryService);
    const time = registry.getValidatorItem(DataValidationType.TIME);
    if (time) time.formulaInput = registry.getValidatorItem(DataValidationType.DECIMAL)?.formulaInput;
  }
}

Inject(Injector)(ClearcellValidationPlugin, undefined, 1);
