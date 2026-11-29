import { CommandType, ICommandService, Inject, Injector, InterceptorEffectEnum, IResourceManagerService, Plugin, UniverInstanceType, type IMutation, type IRange, type IWorkbookData } from '@univerjs/core';
import type { IAutoFilter } from '@univerjs/preset-sheets-filter';
import { INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/sheets';
import { ISuperTableService, RemoveSuperTableMutation, SetSuperTableMutation, type ISuperTableData } from '@univerjs/engine-formula';

export const tableResource = 'SHEET_CLEARCELL_TABLES_PLUGIN';
export type TableColumn = {
  name: string;
  calculatedFormula?: string;
  totalsLabel?: string;
  totalsFunction?: string;
  totalsFormula?: string;
};
export type WorkbookTable = {
  id: string;
  name: string;
  matchName?: string;
  sheetId: string;
  range: IRange;
  columns: TableColumn[];
  showHeader: boolean;
  showTotals: boolean;
  totalsRowShown?: boolean;
  style?: { name?: string; firstColumn?: boolean; lastColumn?: boolean; rowStripes?: boolean; columnStripes?: boolean };
  filter?: IAutoFilter;
};

export function workbookTables(book: IWorkbookData): WorkbookTable[] {
  const resource = book.resources?.find(item => item.name === tableResource);
  return resource?.data ? JSON.parse(resource.data) as WorkbookTable[] : [];
}

export function tableReference(table: WorkbookTable): ISuperTableData {
  return {
    sheetId: table.sheetId,
    range: table.range,
    titleMap: Object.fromEntries(table.columns.map((column, index) => [column.name, index])),
    showHeader: table.showHeader,
    showFooter: table.showTotals,
  };
}

export class WorkbookTableService {
  private opened = new Map<string, WorkbookTable[]>();

  constructor(private commands: ICommandService, private formulaTables: ISuperTableService) {}

  tables(unitId: string) { return this.opened.get(unitId) ?? []; }

  setTables(unitId: string, tables: WorkbookTable[]) {
    const previous = this.tables(unitId);
    const names = new Set(tables.map(table => table.name));
    this.opened.set(unitId, tables);
    for (const table of previous) {
      if (names.has(table.name)) continue;
      if (this.commands.hasCommand(RemoveSuperTableMutation.id)) {
        this.commands.syncExecuteCommand(RemoveSuperTableMutation.id, { unitId, tableName: table.name, reference: tableReference(table) });
      } else this.formulaTables.remove(unitId, table.name);
    }
    for (const table of tables) {
      const prior = previous.find(item => item.id === table.id);
      if (prior === table) continue;
      const reference = tableReference(table);
      // Snapshot loading can precede the formula controller's command registration.
      if (this.commands.hasCommand(SetSuperTableMutation.id)) {
        this.commands.syncExecuteCommand(SetSuperTableMutation.id, { unitId, tableName: table.name, reference });
      } else this.formulaTables.registerTable(unitId, table.name, reference);
    }
    if (!tables.length) this.opened.delete(unitId);
  }
}

export const ChangeWorkbookTables: IMutation<{ unitId: string; tables: WorkbookTable[] }> = {
  id: 'clearcell.mutation.set-workbook-tables', type: CommandType.MUTATION,
  handler: (accessor, args) => {
    if (!args) return false;
    accessor.get(WorkbookTableService).setTables(args.unitId, args.tables);
    return true;
  },
};

export class ClearcellTablesPlugin extends Plugin {
  static pluginName = 'clearcell.tables';
  static type = UniverInstanceType.UNIVER_SHEET;

  constructor(_config: unknown, protected _injector: Injector) { super(); }

  onStarting() {
    const commands = this._injector.get(ICommandService);
    const service = new WorkbookTableService(commands, this._injector.get(ISuperTableService));
    this._injector.add([WorkbookTableService, { useValue: service }]);
    this.disposeWithMe(commands.registerCommand(ChangeWorkbookTables));
    this.disposeWithMe(this._injector.get(SheetInterceptorService).intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
      effect: InterceptorEffectEnum.Style,
      displayOnly: true,
      priority: 1,
      handler: (cell, position, next) => {
        const { unitId, subUnitId, row, col, workbook } = position;
        const table = service.tables(unitId).find(({ sheetId, range }) =>
          sheetId === subUnitId && row >= range.startRow && row <= range.endRow && col >= range.startColumn && col <= range.endColumn);
        if (!table?.style?.name) return next(cell);
        const header = table.showHeader && row === table.range.startRow;
        const total = table.showTotals && row === table.range.endRow;
        const emphasized = table.style.firstColumn && col === table.range.startColumn || table.style.lastColumn && col === table.range.endColumn;
        const band = table.style.rowStripes && (row - table.range.startRow - Number(table.showHeader)) % 2 === 0
          || table.style.columnStripes && (col - table.range.startColumn) % 2 === 0;
        if (!header && !total && !emphasized && !band) return next(cell);
        const existing = typeof cell?.s === 'string' ? workbook.getStyles().get(cell.s) : cell?.s;
        const light = table.style.name.startsWith('TableStyleLight');
        const rgb = header ? light ? '#DFEFE7' : '#247555' : total ? '#D7EAE1' : '#F0F7F3';
        return next({
          ...cell, s: { bg: { rgb }, ...(header || total || emphasized ? { bl: 1 as const } : {}),
            ...(header && !light && !existing?.bg ? { cl: { rgb: '#FFFFFF' } } : {}), ...existing },
        });
      },
    }));
    this.disposeWithMe(this._injector.get(IResourceManagerService).registerPluginResource({
      pluginName: tableResource, businesses: [UniverInstanceType.UNIVER_SHEET],
      parseJson: (json: string) => JSON.parse(json) as WorkbookTable[],
      toJson: unitId => {
        const tables = service.tables(unitId);
        return tables.length ? JSON.stringify(tables) : '';
      },
      onLoad: (unitId, tables) => service.setTables(unitId, tables),
      onUnLoad: unitId => service.setTables(unitId, []),
    }));
  }
}

Inject(Injector)(ClearcellTablesPlugin, undefined, 1);
