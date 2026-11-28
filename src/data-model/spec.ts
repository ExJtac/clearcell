import type { IRange } from '@univerjs/core';

export type ModelTable = { id: string; title: string; sheetId: string; range: IRange };
export type ModelField = { tableId: string; column: string };
export type ModelRelationship = { id: string; one: ModelField; many: ModelField };
export type ModelMeasure = { id: string; title: string; expression: string };
export type ModelReport = { id: string; title: string; rows: ModelField | null; columns: ModelField | null; measures: string[] };
export type DataModel = {
  tables: ModelTable[];
  relationships: ModelRelationship[];
  measures: ModelMeasure[];
  reports: ModelReport[];
};
export const emptyModel = (): DataModel => ({ tables: [], relationships: [], measures: [], reports: [] });
export const key = (name: string) => name.toLowerCase();

const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value);
const name = (value: unknown): value is string => typeof value === 'string' && value.trim() === value && value.length > 0;
const id = (value: unknown): value is string => typeof value === 'string' && value.length > 0;
const unique = (values: unknown[]) => new Set(values).size === values.length;

function specs(values: unknown): values is Record<string, unknown>[] {
  return Array.isArray(values) && values.every(item => record(item) && id(item.id)) && unique(values.map(item => item.id));
}

export function isDataModel(value: unknown): value is DataModel {
  if (!record(value)) return false;
  const { tables, relationships, measures, reports } = value;
  if (!specs(tables) || !specs(relationships) || !specs(measures) || !specs(reports)) return false;
  const tableIds = new Set(tables.map(table => table.id));
  const measureIds = new Set(measures.map(measure => measure.id));
  const field = (item: unknown) => record(item) && tableIds.has(item.tableId) && name(item.column);
  if (!tables.every(table => {
    const range = table.range;
    return name(table.title) && id(table.sheetId) && record(range)
      && ['startRow', 'endRow', 'startColumn', 'endColumn'].every(part => Number.isSafeInteger(range[part]) && Number(range[part]) >= 0)
      && Number(range.endRow) >= Number(range.startRow) && Number(range.endColumn) >= Number(range.startColumn);
  })) return false;
  if (!measures.every(measure => name(measure.title) && name(measure.expression) && measure.expression.length <= 8_192)) return false;
  return unique(tables.map(table => key(String(table.title))))
    && unique(measures.map(measure => key(String(measure.title))))
    && relationships.every(relationship => field(relationship.one) && field(relationship.many))
    && reports.every(report => name(report.title) && (report.rows === null || field(report.rows))
      && (report.columns === null || field(report.columns))
      && Array.isArray(report.measures) && report.measures.length > 0 && unique(report.measures)
      && report.measures.every(measure => measureIds.has(measure)));
}
