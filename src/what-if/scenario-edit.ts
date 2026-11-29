import type { FUniver } from '@univerjs/core/facade';
import { SetRangeValuesMutation, type ISetRangeValuesMutationParams } from '@univerjs/sheets';
import type { FWorksheet } from '@univerjs/sheets/facade';
import { cellReference } from '../xlsx-package';
import { applyWorksheetWrites } from '../worksheet-writes';
import { hasDataTableMarker } from './tables';
import {
  assignScenarioInputs, resolveScenario, scenarioCatalogKey, scenarioPositions,
  type Scenario, type ScenarioCatalog, type ScenarioInput,
} from './scenarios';

export function verifyScenarioTarget(sheet: FWorksheet, row: number, column: number) {
  const address = cellReference(row, column);
  if (row >= sheet.getMaxRows() || column >= sheet.getMaxColumns()) throw new Error(`Cell ${address} is outside the worksheet.`);
  const range = sheet.getRange(row, column);
  if (range.getFormula() || range.isMerged() || hasDataTableMarker(range.getCellData())) {
    throw new Error(`Cell ${address} is a formula, merged cell, or data table result. Choose an editable input cell.`);
  }
  return range;
}

export function setupChangingCells(api: FUniver, sheet: FWorksheet, entries: Omit<ScenarioInput, 'cellId'>[]): ScenarioInput[] {
  const permissions = sheet.getWorksheetPermission();
  for (const { row, column } of entries) {
    verifyScenarioTarget(sheet, row, column);
    if (!permissions.canEditCell(row, column)) throw new Error(`Cell ${cellReference(row, column)} is protected.`);
  }
  const { inputs, markers } = assignScenarioInputs(sheet.getSheet().getSnapshot(), entries);
  if (Object.keys(markers).length && !api.syncExecuteCommand<ISetRangeValuesMutationParams>(
    SetRangeValuesMutation.id,
    { unitId: sheet.getWorkbook().getUnitId(), subUnitId: sheet.getSheetId(), cellValue: markers },
    { onlyLocal: true },
  )) throw new Error('The worksheet rejected the changing cells.');
  return entries.map((input, i) => ({ ...input, cellId: inputs[i].cellId }));
}

export function applyScenario(api: FUniver, sheet: FWorksheet, scenario: Scenario) {
  const inputs = resolveScenario(scenario, scenarioPositions(sheet.getSheet().getSnapshot()));
  const permissions = sheet.getWorksheetPermission();
  for (const { row, column } of inputs) {
    verifyScenarioTarget(sheet, row, column);
    if (!permissions.canEditCell(row, column)) throw new Error(`Cell ${cellReference(row, column)} is protected.`);
  }
  if (!applyWorksheetWrites(api, sheet, inputs.map(({ row, column, value }) => ({ kind: 'value', row, column, value })))) {
    throw new Error('The worksheet rejected the scenario.');
  }
}

export function saveScenarioCatalog(sheet: FWorksheet, catalog: ScenarioCatalog) {
  sheet.setCustomMetadata({ ...sheet.getCustomMetadata(), [scenarioCatalogKey]: catalog });
}
