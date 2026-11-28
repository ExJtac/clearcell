import type { Scalar } from '../analytics';
import { key, type DataModel, type ModelField, type ModelTable } from './spec';

export type Table = {
  name: string;
  headers: string[];
  columns: Map<string, number>;
  rows: Scalar[][];
  sourceRowCount: number;
  parents: Relationship[];
  children: Relationship[];
};
export type Column = { table: Table; index: number };
type Relationship = { parent: Column; child: Column; links: number[]; lookup: Map<Scalar, number> };

export const valueKey = (value: Scalar): Scalar => typeof value === 'string' ? key(value) : value;

export function tableHeaders(matrix: Scalar[][]): string[] {
  const headers = matrix[0]?.map(value => typeof value === 'string' ? value.trim() : '') ?? [];
  if (!headers.length || headers.some(header => !header) || new Set(headers.map(key)).size !== headers.length) {
    throw new Error('Model tables need unique text headers in the first row.');
  }
  return headers;
}

export function loadTables(spec: DataModel, read: (source: ModelTable) => Scalar[][]) {
  const ids = new Map<string, Table>();
  const names = new Map<string, Table>();
  for (const source of spec.tables) {
    const matrix = read(source);
    const headers = tableHeaders(matrix);
    const columns = new Map(headers.map((header, index) => [key(header), index]));
    const rows = matrix.slice(1);
    const name = key(source.title);
    if (names.has(name)) throw new Error(`Model table "${source.title}" already exists.`);
    const table: Table = { name: source.title, headers, columns, rows, sourceRowCount: rows.length, parents: [], children: [] };
    ids.set(source.id, table);
    names.set(name, table);
  }

  const getTable = (name: string) => {
    const table = names.get(key(name));
    if (!table) throw new Error(`Model table "${name}" was not found.`);
    return table;
  };
  const getColumn = (table: Table, name: string): Column => {
    const index = table.columns.get(key(name));
    if (index === undefined) throw new Error(`Column "${name}" was not found in "${table.name}".`);
    return { table, index };
  };
  const field = (spec: ModelField) => {
    const table = ids.get(spec.tableId);
    if (!table) throw new Error('A relationship or report refers to a missing table.');
    return getColumn(table, spec.column);
  };
  for (const relationship of spec.relationships) {
    const parent = field(relationship.one);
    const child = field(relationship.many);
    const link: Relationship = { parent, child, links: [], lookup: new Map() };
    parent.table.children.push(link);
    child.table.parents.push(link);
  }

  // Inspect the graph in filter order. Reject cycles and multiple active paths from the same ancestor.
  const ancestors = new Map<Table, Set<Table>>();
  const visiting = new Set<Table>();
  const ordered: Table[] = [];
  function visit(table: Table): Set<Table> {
    const previous = ancestors.get(table);
    if (previous) return previous;
    if (visiting.has(table)) throw new Error('Model relationships cannot form a cycle.');
    visiting.add(table);
    const result = new Set([table]);
    for (const relation of table.parents) {
      for (const ancestor of visit(relation.parent.table)) {
        if (result.has(ancestor)) throw new Error(`Multiple relationship paths link "${ancestor.name}" to "${table.name}".`);
        result.add(ancestor);
      }
    }
    visiting.delete(table);
    ancestors.set(table, result);
    ordered.push(table);
    return result;
  }
  ids.forEach(visit);

  for (const table of [...ordered].reverse()) {
    let needsBlankRow = false;
    for (const { parent, child, lookup, links } of table.children) {
      table.rows.forEach((row, index) => {
        const value = valueKey(row[parent.index] ?? null);
        if (lookup.has(value)) throw new Error(`"${table.name}[${table.headers[parent.index]}]" needs a unique key on the one side.`);
        lookup.set(value, index);
      });
      child.table.rows.forEach(row => {
        const value = valueKey(row[child.index] ?? null);
        const found = lookup.get(value);
        if (found === undefined) needsBlankRow = true;
        links.push(found ?? table.rows.length);
      });
    }
    if (needsBlankRow) table.rows.push(table.headers.map(() => null));
  }

  function related(from: Table, row: number, to: Table): number | undefined {
    if (from === to) return row;
    for (const link of from.parents) {
      if (ancestors.get(link.parent.table)?.has(to)) return related(link.parent.table, link.links[row], to);
    }
    return undefined;
  }
  return { getTable, getColumn, field, related };
}
