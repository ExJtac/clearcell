import { expect, it } from 'vitest';
import type { Scalar } from '../src/analytics';
import { createDataModel } from '../src/data-model/engine';
import { type DataModel, type ModelReport } from '../src/data-model/spec';
import { blankWorkbook, documentFor, parseDocument } from '../src/model';

const data: Record<string, Scalar[][]> = {
  products: [['Product ID', 'Category', 'Price'], ['AL', 'Hardware', 8], ['B', 'Hardware', 15], ['C', 'Services', 20], ['D', 'No sales', 100]],
  sales: [['Product ID', 'Units', 'Region'], ['al', 2, 'East'], ['B', 1, 'West'], ['C', 5, 'East'], ['Missing', 4, 'West']],
};

function model(): DataModel {
  return {
    tables: Object.keys(data).map(id => ({
      id, title: id === 'products' ? "Product catalog's list" : 'Sales', sheetId: id,
      range: { startRow: 0, endRow: data[id].length - 1, startColumn: 0, endColumn: 2 },
    })),
    relationships: [{
      id: 'products-to-sales', one: { tableId: 'products', column: 'Product ID' }, many: { tableId: 'sales', column: 'Product ID' },
    }],
    measures: [
      { id: 'units', title: 'Units sold', expression: '=SUM(Sales[Units])' },
      { id: 'value', title: 'Sales value', expression: "SUMX(Sales, Sales[Units] * RELATED('Product catalog''s list'[Price]))" },
      { id: 'actual', title: 'Hardware units', expression: "CALCULATE([Units sold], 'Product catalog''s list'[Category] = \"Hardware\")" },
      { id: 'only-hardware', title: 'Keep Hardware', expression: "CALCULATE([Units sold], KEEPFILTERS('Product catalog''s list'[Category] = \"Hardware\"))" },
      { id: 'ratio', title: 'Share of units', expression: "DIVIDE([Units sold], CALCULATE([Units sold], REMOVEFILTERS('Product catalog''s list')))" },
      { id: 'filters', title: 'Large East sales', expression: 'COUNTROWS(FILTER(Sales, Sales[Region] = "East" && Sales[Units] >= 4))' },
      { id: 'lookup-count', title: 'Catalog records', expression: "COUNTROWS('Product catalog''s list')" },
    ],
    reports: [],
  };
}

const matrices = (table: { id: string }) => data[table.id];
const report: ModelReport = {
  id: 'categories', title: 'Sales by category',
  rows: { tableId: 'products', column: 'Category' },
  columns: { tableId: 'sales', column: 'Region' },
  measures: ['units', 'value'],
};

it('aggregates related rows and includes unmatched keys in a blank group', () => {
  const engine = createDataModel(model(), matrices);
  expect(engine.report(report)).toEqual([
    ['Category', 'East · Units sold', 'East · Sales value', 'West · Units sold', 'West · Sales value', 'Total · Units sold', 'Total · Sales value'],
    ['Hardware', 2, 16, 1, 15, 3, 31],
    ['Services', 5, 100, null, null, 5, 100],
    ['(blank)', null, null, 4, null, 4, null],
    ['Grand total', 7, 116, 5, 15, 12, 131],
  ]);
  expect(engine.evaluateMeasure('filters')).toBe(1);
  expect(engine.evaluateMeasure('lookup-count')).toBe(4);
});

it('replaces, intersects, and removes lookup-column filters through CALCULATE', () => {
  const engine = createDataModel(model(), matrices);
  expect(engine.report({ ...report, columns: null, measures: ['actual', 'only-hardware', 'ratio'] })).toEqual([
    ['Category', 'Hardware units', 'Keep Hardware', 'Share of units'],
    ['Hardware', 3, 3, 3 / 12],
    ['Services', 3, null, 5 / 12],
    ['No sales', 3, null, null],
    ['(blank)', 3, null, 4 / 12],
    ['Grand total', 3, 3, 1],
  ]);
});

it('rejects ambiguous filter paths, duplicate keys, and circular measures', () => {
  const invalidKeys = model();
  expect(() => createDataModel(invalidKeys, table => table.id === 'products'
    ? [...data.products, ['al', 'Services', 33]] : matrices(table))).toThrow('unique key');

  const ambiguous = model();
  ambiguous.relationships.push({ ...ambiguous.relationships[0], id: 'parallel' });
  expect(() => createDataModel(ambiguous, matrices)).toThrow('Multiple relationship paths');

  const circular = model();
  circular.relationships.push({ id: 'reverse', one: circular.relationships[0].many, many: circular.relationships[0].one });
  expect(() => createDataModel(circular, matrices)).toThrow('cannot form a cycle');

  const circularMeasure = model();
  circularMeasure.measures[0].expression = '[Sales value]';
  circularMeasure.measures[1].expression = '[Units sold]';
  expect(() => createDataModel(circularMeasure, matrices).evaluateMeasure('units')).toThrow('Circular');
});

it('round-trips persisted models and rejects invalid field references before workbook load', () => {
  const doc = documentFor(blankWorkbook());
  doc.dataModel = { ...model(), reports: [report] };
  expect(parseDocument(JSON.stringify(doc))).toEqual({ ok: true, value: doc });
  doc.dataModel.reports[0] = { ...report, measures: ['missing'] };
  expect(parseDocument(JSON.stringify(doc))).toEqual({ ok: false, error: 'Workbook data model is invalid.' });
});
