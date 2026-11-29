import type { IRange } from '@univerjs/core';
import { ArrayValueObject, type BaseAstNode, BaseFunction, BaseReferenceObject, type BaseValueObject, ErrorType, ErrorValueObject, NumberValueObject } from '@univerjs/engine-formula';

type Argument = BaseReferenceObject | BaseValueObject;
type Bounds = Pick<IRange, 'startRow' | 'endRow' | 'startColumn' | 'endColumn'>;
const emptyBounds = (): Bounds => ({ startRow: Infinity, endRow: -1, startColumn: Infinity, endColumn: -1 });

function include(bounds: Bounds, row: number, column: number) {
  bounds.startRow = Math.min(bounds.startRow, row);
  bounds.endRow = Math.max(bounds.endRow, row);
  bounds.startColumn = Math.min(bounds.startColumn, column);
  bounds.endColumn = Math.max(bounds.endColumn, column);
}

function referenceBounds(reference: BaseReferenceObject, range: Bounds) {
  const bounds = emptyBounds();
  const unitId = reference.getUnitId();
  const sheetId = reference.getSheetId();
  // Whole-column references can span a million empty rows. Visit stored cells and spill results only.
  const cellMatrices = [
    reference.getCurrentRuntimeSheetData(),
    reference.getCurrentRuntimeActiveArrayFormulaCellData(),
    reference.getCurrentActiveArrayFormulaCellData(),
    reference.getCurrentActiveSheetData()?.cellData,
    ...Object.values(reference.getRuntimeFeatureCellData()).map(feature => feature[unitId]?.[sheetId]),
  ];
  for (const matrix of cellMatrices) {
    matrix?.forValue((row, column) => {
      if (row >= range.startRow && row <= range.endRow && column >= range.startColumn && column <= range.endColumn
        && !reference.isCellBlank(row, column)) include(bounds, row, column);
    });
  }
  return bounds;
}

function arrayBounds(array: ArrayValueObject) {
  const bounds = emptyBounds();
  for (let row = 0; row < array.getRowCount(); row++) {
    for (let column = 0; column < array.getColumnCount(); column++) {
      const cell = array.get(row, column);
      if (cell && !cell.isNull()) include(bounds, row, column);
    }
  }
  return bounds;
}

function trimMode(argument: Argument | undefined) {
  const value = argument instanceof BaseReferenceObject ? argument.getFirstCell() : argument;
  if (!value || value.isNull()) return 3;
  if (value.isError()) return value;
  if (value.isArray() || value.isLambda()) return ErrorValueObject.create(ErrorType.VALUE);
  const mode = Number(value.getValue());
  return Number.isInteger(mode) && mode >= 0 && mode <= 3 ? mode : ErrorValueObject.create(ErrorType.VALUE);
}

function trimmed(range: Bounds, filled: Bounds, rows: number, columns: number): Bounds | undefined {
  if (filled.endRow < 0) return undefined;
  return {
    startRow: rows & 1 ? filled.startRow : range.startRow,
    endRow: rows & 2 ? filled.endRow : range.endRow,
    startColumn: columns & 1 ? filled.startColumn : range.startColumn,
    endColumn: columns & 2 ? filled.endColumn : range.endColumn,
  };
}

export class TrimRangeFunction extends BaseFunction {
  override minParams = 1;
  override maxParams: number;
  override needsReferenceObject = true;
  override needsAstChildren = true;

  constructor(name: string, private readonly shorthand?: number) {
    super(name);
    this.maxParams = shorthand === undefined ? 3 : 1;
  }

  override calculateAst(children: BaseAstNode[], getVariant: Parameters<BaseFunction['calculateAst']>[1]) {
    const [source, trimRows, trimColumns] = children.map(child => getVariant(child) ?? undefined);
    if (!source) return ErrorValueObject.create(ErrorType.VALUE);
    if (source.isError()) return source;
    const rows = this.shorthand ?? trimMode(trimRows);
    const columns = this.shorthand ?? trimMode(trimColumns);
    if (typeof rows !== 'number') return rows;
    if (typeof columns !== 'number') return columns;
    if (source instanceof BaseReferenceObject) {
      if (source.isMultiArea() || source.isExceedRange()) return ErrorValueObject.create(ErrorType.REF);
      const range = source.getRangePosition();
      const target = rows || columns ? trimmed(range, referenceBounds(source, range), rows, columns) : range;
      if (!target) return ErrorValueObject.create(ErrorType.REF);
      const parent = children[0].getParent()?.getParent();
      if (!parent?.getParent()) return this.spillReference(source, target);
      return rows || columns ? this.createReferenceObject(source, target) : source;
    }
    if (source instanceof ArrayValueObject) {
      if (!rows && !columns) return source;
      const range = { startRow: 0, endRow: source.getRowCount() - 1, startColumn: 0, endColumn: source.getColumnCount() - 1 };
      const target = trimmed(range, arrayBounds(source), rows, columns);
      if (target) return source.slice([target.startRow, target.endRow + 1], [target.startColumn, target.endColumn + 1])
        ?? ErrorValueObject.create(ErrorType.REF);
    } else if (!source.isNull() || !rows && !columns) return source;
    return ErrorValueObject.create(ErrorType.REF);
  }

  private spillReference(source: BaseReferenceObject, range: Bounds) {
    // Excel displays interior blanks as zero when the formula itself spills into the grid.
    const rowCount = range.endRow - range.startRow + 1;
    const columnCount = range.endColumn - range.startColumn + 1;
    const calculateValueList = Array.from({ length: rowCount }, (_, row) => Array.from({ length: columnCount }, (_, column) => {
      const value = source.getCellByPosition(range.startRow + row, range.startColumn + column);
      return value.isNull() ? NumberValueObject.create(0) : value;
    }));
    return ArrayValueObject.create({ calculateValueList, rowCount, columnCount, unitId: '', sheetId: '', row: -1, column: -1 }, this.getDateSystem());
  }
}
