import { expect, it } from 'vitest';
import { evaluatePowerQuery } from '../src/power-query';

it('reads an attached file by its exact M path with typed CSV conversion', async () => {
  const path = String.raw`C:\Exports\orders.csv`;
  const file = Uint8Array.from([...new TextEncoder().encode('Item;Amount\r\n"Caf'), 0xe9,
    ...new TextEncoder().encode('; dark";10\r\nTea;20\r\n')]);
  const source = String.raw`let
    Raw = File.Contents("C:\Exports\orders.csv"),
    Csv = Csv.Document(Binary.Buffer(Raw), [Delimiter=";", Encoding=TextEncoding.Windows]),
    Headers = Table.PromoteHeaders(Csv),
    Result = Table.TransformColumnTypes(Headers, {{"Amount", Int64.Type}})
  in Result`;
  await expect(evaluatePowerQuery(source, [[null]], false, new Map(), undefined, new Map([[path, file]])))
    .resolves.toEqual([['Item', 'Amount'], ['Café; dark', 10], ['Tea', 20]]);
  await expect(evaluatePowerQuery(source, [[null]], false, new Map(), undefined, new Map([['orders.csv', file]])))
    .rejects.toThrow('Attach a file for');
});

it('supports quoted CSV line breaks, column declarations and additional-field settings', async () => {
  await expect(evaluatePowerQuery(`Csv.Document("1#|#""North#(lf)Bay""#(lf)2#|#East", {"Id", "Area", "Note"}, "#|#")`, [], false))
    .resolves.toEqual([['Id', 'Area', 'Note'], ['1', 'North\nBay', null], ['2', 'East', null]]);
  await expect(evaluatePowerQuery(`Csv.Document("1|""River#(lf)2|Park", [
    Delimiter="|", Columns=type table [Id=number, Place=text], QuoteStyle=QuoteStyle.None
  ])`, [], false)).resolves.toEqual([['Id', 'Place'], [1, 'River'], [2, 'Park']]);
  await expect(evaluatePowerQuery('Csv.Document("1  2#(lf)3     4", 2, "")', [], false))
    .resolves.toEqual([['Column1', 'Column2'], ['1', '2'], ['3', '4']]);
  await expect(evaluatePowerQuery('Csv.Document("1,2,3", 2, ",", ExtraValues.Error)', [], false)).rejects.toThrow('more than 2 columns');
  await expect(evaluatePowerQuery('Csv.Document("1,2,3", 2)', [], false))
    .resolves.toEqual([['Column1', 'Column2'], ['1', '2']]);
});

it('decodes attached UTF-16 binary data while keeping file lookups explicit', async () => {
  const file = Uint8Array.of(0xff, 0xfe, 0x41, 0, 0x2c, 0, 0x42, 0, 0x0a, 0, 0x35, 0, 0x2c, 0, 0x37, 0);
  await expect(evaluatePowerQuery('Table.PromoteHeaders(Csv.Document(Text.FromBinary(File.Contents("utf16.csv"))))',
    [], false, new Map(), undefined, new Map([['utf16.csv', file]])))
    .resolves.toEqual([['A', 'B'], ['5', '7']]);
});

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
