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
    ['Sales', () => [['Amount'], [5], [15]]],
    ['Other', () => { throw new Error('Unrelated worksheets must not be read.'); }],
  ]);
  const m = 'Table.SelectRows(Excel.CurrentWorkbook(){[Name="Sales"]}[Content], each [Amount] > 10)';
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
