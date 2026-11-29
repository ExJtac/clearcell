import type { ICommandInfo, ICellData, IWorkbookData } from '@univerjs/core';
import {
  CopySheetCommand, InsertSheetCommand, InsertSheetMutation, RemoveSheetCommand, RemoveSheetMutation, SetWorksheetHideCommand,
  SetWorksheetHideMutation, SetWorksheetNameCommand, SetWorksheetNameMutation, SetWorksheetOrderCommand, SetWorksheetOrderMutation, SetWorksheetShowCommand,
  InsertRowMutation, InsertColMutation, RemoveRowMutation, RemoveColMutation, SetRangeValuesMutation,
  SetRowHeightCommand, SetColWidthCommand, MoveRangeCommand, MoveRowsMutation, MoveColsMutation, AddWorksheetMergeMutation, RemoveWorksheetMergeMutation,
  type ISetRangeValuesMutationParams,
} from '@univerjs/sheets';
import type { FWorkbook } from '@univerjs/sheets/facade';
import { cellReference } from './xlsx-package';
import {
  cellProtection, cellProtectionKey, newProtectionPassword, protectionHasPassword, sheetOptionLocked, sheetProtected,
  sheetProtectionKey, structureLocked, structureProtectionKey, verifyProtectionPassword, workbookProtection, worksheetProtection,
} from './xlsx-protection';

const structureCommands = new Set([
  CopySheetCommand.id, InsertSheetCommand.id, InsertSheetMutation.id, RemoveSheetCommand.id, RemoveSheetMutation.id,
  SetWorksheetOrderCommand.id, SetWorksheetOrderMutation.id, SetWorksheetNameCommand.id, SetWorksheetNameMutation.id,
  SetWorksheetHideCommand.id, SetWorksheetHideMutation.id, SetWorksheetShowCommand.id,
]);

const protectedCommands = new Map([
  [InsertRowMutation.id, 'insertRows'], [InsertColMutation.id, 'insertColumns'],
  [RemoveRowMutation.id, 'deleteRows'], [RemoveColMutation.id, 'deleteColumns'],
  [SetRowHeightCommand.id, 'formatRows'], [SetColWidthCommand.id, 'formatColumns'],
  [AddWorksheetMergeMutation.id, 'formatCells'], [RemoveWorksheetMergeMutation.id, 'formatCells'],
  [MoveRangeCommand.id, 'moveCells'], [MoveRowsMutation.id, 'moveCells'], [MoveColsMutation.id, 'moveCells'],
]);

export function protectionReason(book: FWorkbook, command: Pick<ICommandInfo, 'id' | 'params'>, refreshDataTable: boolean) {
  const raw = book.getWorkbook();
  const params = command.params as Partial<ISetRangeValuesMutationParams> | undefined;
  if (params?.unitId && params.unitId !== raw.getUnitId()) return;
  if (structureCommands.has(command.id)) {
    if (structureLocked({ custom: raw.getCustomMetadata() })) return 'The workbook structure is protected.';
    return;
  }
  const option = protectedCommands.get(command.id);
  if (!option && command.id !== SetRangeValuesMutation.id || refreshDataTable) return;
  const sheet = params?.subUnitId ? raw.getSheetBySheetId(params.subUnitId) : raw.getActiveSheet(true);
  if (!sheet) return;
  const metadata = { custom: sheet.getCustomMetadata() };
  if (!sheetProtected(metadata)) return;
  const protection = worksheetProtection(metadata);
  if (option && sheetOptionLocked(protection, option)) return 'This operation is restricted on the protected worksheet.';
  if (command.id !== SetRangeValuesMutation.id || params?.sourceFormulaData) return;
  const blocked = !params?.cellValue || Object.entries(params.cellValue).some(([row, cells]) => Object.entries(cells).some(([column, value]) => {
    const r = Number(row);
    const c = Number(column);
    const before = sheet.getCellRaw(r, c);
    const formattingOnly = Boolean(value && Object.keys(value).every(key => key === 's'));
    if (formattingOnly) return sheetOptionLocked(protection, 'formatCells');
    const cell = cellProtection(before ?? undefined)
      ?? cellProtection(sheet.getRowManager().getRow(r) ?? undefined)
      ?? cellProtection(sheet.getColumnManager().getColumn(c) ?? undefined);
    return cell?.locked !== false;
  }));
  if (blocked) return 'The worksheet is protected. Unlock the cell or remove worksheet protection to edit it.';
}

function passwordField(label: string, locked: boolean, requiresPassword: boolean) {
  return !locked || requiresPassword ? `<label>${label}<input name="password" type="password" autocomplete="${locked ? 'current-password' : 'new-password'}"></label>` : '';
}

export function showProtection(book: FWorkbook, dialog: HTMLDialogElement, modal: (title: string, html: string) => void, changed: () => void) {
  const sheet = book.getActiveSheet();
  const workbookData = { custom: book.getCustomMetadata() };
  const sheetData = { custom: sheet.getCustomMetadata() };
  const structure = workbookProtection(workbookData);
  const settings = worksheetProtection(sheetData);
  const locked = structureLocked(workbookData);
  const protectedSheet = sheetProtected(sheetData);
  const cell = sheet.getActiveCell();
  const previous = cell?.getCellData();
  const cellSettings = cellProtection(previous);
  const address = cell && cellReference(cell.getRow(), cell.getColumn());
  modal('Protection', `<div class="protection-settings">
    <form id="structure-protection"><h2>Workbook structure</h2>
      <p>${locked ? 'Sheet names, order, visibility, and membership are protected.' : 'Protect sheet names, order, visibility, and membership.'}</p>
      ${passwordField(locked ? 'Workbook password' : 'Workbook password (optional)', locked, protectionHasPassword(structure, true))}
      <button type="submit">${locked ? 'Unprotect workbook' : 'Protect workbook'}</button>
    </form>
    <form id="sheet-protection"><h2>Current worksheet</h2>
      <p>${protectedSheet ? 'Locked cells are protected.' : 'Protect locked cells on the current worksheet.'}</p>
      ${passwordField(protectedSheet ? 'Worksheet password' : 'Worksheet password (optional)', protectedSheet, protectionHasPassword(settings, false))}
      <button type="submit">${protectedSheet ? 'Unprotect worksheet' : 'Protect worksheet'}</button>
    </form>
    ${cell ? `<form id="cell-protection"><h2>Cell ${address}</h2>
      <label class="checkbox-label"><input type="checkbox" name="locked"${cellSettings?.locked !== false ? ' checked' : ''}${protectedSheet ? ' disabled' : ''}>Locked when the sheet is protected</label>
      <button type="submit"${protectedSheet ? ' disabled' : ''}>Save cell setting</button>
    </form>` : ''}
    <p id="protection-error" role="alert" class="compatibility-note" hidden></p>
  </div>`);
  const error = dialog.querySelector<HTMLElement>('#protection-error')!;
  const submit = (selector: string, action: (data: FormData) => void | Promise<void>) => {
    const form = dialog.querySelector<HTMLFormElement>(selector);
    form?.addEventListener('submit', event => {
      event.preventDefault();
      const buttons = [...dialog.querySelectorAll<HTMLButtonElement>('.protection-settings button:not(:disabled)')];
      buttons.forEach(button => { button.disabled = true; });
      const data = new FormData(form);
      error.hidden = true;
      void Promise.resolve().then(() => action(data)).then(() => {
        changed();
        dialog.close();
      }).catch(reason => {
        error.textContent = reason instanceof Error ? reason.message : String(reason);
        error.hidden = false;
      }).finally(() => buttons.forEach(button => { button.disabled = false; }));
    });
  };
  submit('#structure-protection', async data => {
    const password = String(data.get('password') ?? '');
    if (locked && !await verifyProtectionPassword(structure, true, password)) throw new Error('The workbook password did not match.');
    const current: NonNullable<IWorkbookData['custom']> = { ...book.getCustomMetadata() };
    if (locked) {
      const remaining = Object.fromEntries(Object.entries(structure).filter(([name]) => name === 'lockWindows' || name === 'lockRevision' || name.startsWith('revisions')));
      if (Object.keys(remaining).length) current[structureProtectionKey] = remaining;
      else delete current[structureProtectionKey];
    } else {
      current[structureProtectionKey] = { ...structure, lockStructure: '1', ...await newProtectionPassword(password, true) };
    }
    book.setCustomMetadata(current);
  });
  submit('#sheet-protection', async data => {
    const password = String(data.get('password') ?? '');
    if (protectedSheet && !await verifyProtectionPassword(settings, false, password)) throw new Error('The worksheet password did not match.');
    const current: NonNullable<IWorkbookData['custom']> = { ...sheet.getCustomMetadata() };
    if (protectedSheet) delete current[sheetProtectionKey];
    else current[sheetProtectionKey] = { sheet: '1', objects: '1', scenarios: '1', ...await newProtectionPassword(password, false) };
    sheet.setCustomMetadata(current);
  });
  submit('#cell-protection', data => {
    if (!cell || protectedSheet) return;
    const base: ICellData = previous ?? {};
    const custom = { ...base.custom, [cellProtectionKey]: { locked: data.has('locked'), hidden: cellSettings?.hidden === true } };
    cell.setValue({ ...base, custom });
  });
}
