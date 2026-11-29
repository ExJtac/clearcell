import { expect, it } from 'vitest';
import { evaluatePowerQuery } from '../src/power-query';

it('runs Power Query M against a worksheet selection using quoted steps, types, filters, and a calculated column', async () => {
  const m = `let
    #"Changed Type" = Table.TransformColumnTypes(Source, {{"Amount", Int64.Type}}),
    #"Filter Rows" = Table.SelectRows(#"Changed Type", each [Amount] <> null and [Amount] >= 20),
    Trimmed = Table.TransformColumns(#"Filter Rows", {{"Product", Text.Trim, type text}}),
    Added = Table.AddColumn(Trimmed, "Tax", each [Amount] * 0.2)
  in Table.SelectColumns(Added, {"Product", "Tax"})`;
  await expect(evaluatePowerQuery(m, [['Product', 'Amount'], [' small ', '10'], [' large ', '30'], ['Missing', null]], true))
    .resolves.toEqual([['Product', 'Tax'], ['large', 6]]);
});

it('reads named workbook data on demand through the Excel.CurrentWorkbook lookup syntax', async () => {
  const sources = new Map([
    ['Sales', { hasHeader: false, load: () => [['Amount'], [5], [15]] }],
    ['Other', { hasHeader: false, load: () => { throw new Error('Unrelated worksheets must not be read.'); } }],
  ]);
  const m = 'Table.SelectRows(Table.PromoteHeaders(Excel.CurrentWorkbook(){[Name="Sales"]}[Content]), each [Amount] > 10)';
  await expect(evaluatePowerQuery(m, [], true, sources)).resolves.toEqual([['Amount'], [15]]);
});

it('uses lazy M bindings and records without evaluating unused connectors', async () => {
  const m = `let Amount = 10, Unused = File.Contents("unused"), Result =
    let Amount = Amount + 2 in #table({"Amount","Note"}, {{Amount,"line#(lf)break"}})
  in Result`;
  await expect(evaluatePowerQuery(m, [], true)).resolves.toEqual([['Amount', 'Note'], [12, 'line\nbreak']]);
  await expect(evaluatePowerQuery('File.Contents("unsupported")', [], true)).rejects.toThrow('File.Contents');
  await expect(evaluatePowerQuery('let x =', [], true)).rejects.toThrow();
});

it('rejects nested output rather than silently dropping its values', async () => {
  await expect(evaluatePowerQuery('#table({"Names"}, {{{"A", "B"}}})', [], true)).rejects.toThrow('scalar columns');
});


it('combines, groups, joins, expands, and sorts local Excel query tables', async () => {
  const source = `let
    Base = #table({"Item", "Sales"}, {{"Pear", 10}, {"Apple", 15}, {"Pear", 35}, {"Cherry", null}}),
    Added = #table({"Sales", "Item"}, {{6, "Apple"}}),
    All = Table.Combine({Base, Added}),
    Grouped = Table.Group(All, "Item", {{"Total", each List.Sum([Sales]), type number},
      {"Entries", each List.Count([Sales])}, {"Values", each List.NonNullCount([Sales])}}),
    Labels = #table({"Key", "Category"}, {{"Apple", "Orchard"}, {"Pear", "Orchard"}, {"Pear", "Seasonal"}}),
    Merged = Table.NestedJoin(Grouped, "Item", Labels, "Key", "Labels", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "Labels", {"Category"}, {"Group"}),
    Sorted = Table.Sort(Expanded, {{"Total", Order.Descending}, {"Group", Order.Ascending}})
  in
    Sorted`;
  await expect(evaluatePowerQuery(source, [[null]], false)).resolves.toEqual([
    ['Item', 'Total', 'Entries', 'Values', 'Group'],
    ['Pear', 45, 2, 2, 'Orchard'],
    ['Pear', 45, 2, 2, 'Seasonal'],
    ['Apple', 21, 2, 2, 'Orchard'],
    ['Cherry', null, 1, 0, null],
  ]);
});

it('supports adjacent grouping, scalar key types, and row deduplication without coercion', async () => {
  const source = `let
    Input = #table({"ID", "Value"}, {{1, 3}, {1, 3}, {"1", 8}, {1, 5}}),
    Unique = Table.Distinct(Input),
    Grouped = Table.Group(Unique, "ID", {"Average", each List.Average([Value])}, GroupKind.Local)
  in
    Grouped`;
  await expect(evaluatePowerQuery(source, [[null]], false)).resolves.toEqual([
    ['ID', 'Average'], [1, 3], ['1', 8], [1, 5],
  ]);
});
