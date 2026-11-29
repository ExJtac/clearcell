import { createServer } from 'node:http';
import { expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { evaluatePowerQuery as evaluateOutput } from '../src/power-query';

const evaluatePowerQuery = async (...args: Parameters<typeof evaluateOutput>) => (await evaluateOutput(...args)).rows;

it('fills worksheet data in either direction, preserving zero, false, and empty text', async () => {
  const source = `let
    Raw = #table({"Group","Code","Active"}, {{null,null,true}, {"North",0,false},
      {null,null,null}, {"",false,null}, {null,null,true}}),
    Down = Table.FillDown(Raw, {"Group","Active"}),
    Up = Table.FillUp(Down, {"Code"})
  in Up`;
  await expect(evaluatePowerQuery(source, [], false)).resolves.toEqual([
    ['Group', 'Code', 'Active'], [null, 0, true], ['North', 0, false], ['North', false, false],
    ['', false, false], ['', null, true],
  ]);
  await expect(evaluatePowerQuery('Table.FillDown(#table({"Existing"}, {{null}}), {"Absent"})', [], false)).rejects.toThrow('Column "Absent"');
});

it('replaces whole cells, literal text, and row-dependent values with custom functions', async () => {
  const source = `let
    Raw = #table({"Name","Country","Status"}, {{"Anika","US","no code"},{"Ben","CA","no codes"},{null,"CA",null}}),
    Clean = Table.ReplaceValue(Raw,"no code","none",Replacer.ReplaceValue,{"Status"}),
    Decorated = Table.ReplaceValue(Clean,"code","$&",Replacer.ReplaceText,{"Status"}),
    Result = Table.ReplaceValue(Decorated, each [Country] = "US", "?",
      (value as nullable text, mask as logical, replacement as text) as nullable text =>
        if mask and value is text then Text.Repeat(replacement, Text.Length(value)) else value,
      {"Name","Country"})
  in Result`;
  await expect(evaluatePowerQuery(source, [], false)).resolves.toEqual([
    ['Name','Country','Status'], ['?????','??','none'], ['Ben','CA','no $&s'], [null,'CA',null],
  ]);
  const byRow = `Table.ReplaceValue(#table({"Amount","Alternate"}, {{null,4},{3,6}}),
    each if [Amount] = null then null else false, each [Alternate], Replacer.ReplaceValue, {"Amount"})`;
  await expect(evaluatePowerQuery(byRow, [], false)).resolves.toEqual([['Amount','Alternate'], [4,4], [3,6]]);
  await expect(evaluatePowerQuery('Table.FromList(List.ReplaceValue({1,2,null,2}, 2, 7, Replacer.ReplaceValue), Splitter.SplitByNothing())', [], false))
    .resolves.toEqual([['Column1'], [1], [7], [null], [7]]);
});

it('checks function argument and result types and captures lexical variables', async () => {
  const source = `let
    Wrap = (prefix as text) => (value as text, optional suffix as nullable text) as text => prefix & value & (suffix ?? "!"),
    Format = Wrap("New "),
    Bad = (input as number) as text => input
  in #table({"Output","Optional","Bad parameter","Bad return","Cast"}, {{
    Format("sheet"), Format("row","."), try Format(7) otherwise "caught",
    try Bad(7) otherwise "caught", null as nullable text
  }})`;
  await expect(evaluatePowerQuery(source, [], false)).resolves.toEqual([
    ['Output','Optional','Bad parameter','Bad return','Cast'], ['New sheet!', 'New row.', 'caught', 'caught', null],
  ]);
});

const joinFixture = `let
  Locations = #table({"Id", "Location"}, {{1,"North"}, {2,"East"}, {3,"West"}, {null,"Open"}}),
  Costs = #table({"Id", "Cost"}, {{2,20}, {2,25}, {3,30}, {4,40}, {null,50}})
in`;

it.each([
  { kind: 'Inner', rows: [['Id','Location','Cost'], [2,'East',20], [2,'East',25], [3,'West',30], [null,'Open',50]] },
  { kind: 'LeftOuter', rows: [['Id','Location','Cost'], [1,'North',null], [2,'East',20], [2,'East',25], [3,'West',30], [null,'Open',50]] },
  { kind: 'RightOuter', rows: [['Id','Location','Cost'], [2,'East',20], [2,'East',25], [3,'West',30], [4,null,40], [null,'Open',50]] },
  { kind: 'FullOuter', rows: [['Id','Location','Cost'], [1,'North',null], [2,'East',20], [2,'East',25], [3,'West',30], [null,'Open',50], [4,null,40]] },
  { kind: 'LeftAnti', rows: [['Id','Location'], [1,'North']] },
  { kind: 'RightAnti', rows: [['Id','Cost'], [4,40]] },
  { kind: 'LeftSemi', rows: [['Id','Location'], [2,'East'], [3,'West'], [null,'Open']] },
  { kind: 'RightSemi', rows: [['Id','Cost'], [2,20], [2,25], [3,30], [null,50]] },
])('uses the $kind join shape and key values', async ({ kind, rows }) => {
  await expect(evaluatePowerQuery(`${joinFixture} Table.Join(Locations, "Id", Costs, "Id", JoinKind.${kind})`, [], false))
    .resolves.toEqual(rows);
});

it('joins on composite date keys and supports prefixes for competing column names', async () => {
  const source = `let
    Inventory = #table({"Id","Date","Count"}, {{1,#date(2024,2,29),17}, {1,#date(2024,3,1),19}}),
    Orders = #table({"Id","Date","Count"}, {{1,#date(2024,3,1),3}}),
    Output = Table.Join(Inventory, {"Id","Date"}, Table.PrefixColumns(Orders,"Order"), {"Order.Id","Order.Date"})
  in Output`;
  const output = await evaluateOutput(source, [], false);
  expect(output.rows).toEqual([['Id','Date','Count','Order.Id','Order.Date','Order.Count'], [1,45352,19,1,45352,3]]);
  expect(output.numberFormat?.(1, 1)).toBe('yyyy-mm-dd');
  expect(output.numberFormat?.(1, 4)).toBe('yyyy-mm-dd');
  await expect(evaluatePowerQuery(`${source.replace('in Output', 'in Table.Join(Inventory, "Id", Orders, "Id")')}`, [], false))
    .rejects.toThrow('Rename or prefix duplicate join columns');
});

it('un-pivots a wide worksheet and pivots dynamic attribute columns with an aggregation', async () => {
  const source = `let
    Wide = #table({"Region", "January", "February"}, {{"West", 10, null}, {"East", 12, 4}, {"West", 8, 3}}),
    Long = Table.UnpivotOtherColumns(Wide, {"Region"}, "Month", "Volume"),
    Months = List.Distinct(Long[Month]),
    Result = Table.Pivot(Long, Months & {"March"}, "Month", "Volume", List.Sum)
  in Result`;
  await expect(evaluatePowerQuery(source, [], false)).resolves.toEqual([
    ['Region', 'January', 'February', 'March'], ['West', 18, 3, null], ['East', 12, 4, null],
  ]);
  const long = `Table.Unpivot(#table({"key","a","b","c"}, {{"x",1,null,3}, {"y",2,4,null}}), {"a","b","c"}, "Attribute", "Value")`;
  await expect(evaluatePowerQuery(long, [], false)).resolves.toEqual([
    ['key', 'Attribute', 'Value'], ['x', 'a', 1], ['x', 'c', 3], ['y', 'a', 2], ['y', 'b', 4],
  ]);
});

it('aggregates repeated pivot values and reports ambiguous values without an aggregator', async () => {
  const values = 'Table.FromRecords({[Key="x", Attribute="a", Value=1], [Key="x", Attribute="c", Value=3], [Key="x", Attribute="c", Value=5], [Key="y", Attribute="a", Value=2], [Key="y", Attribute="b", Value=4]})';
  const pivot = `Table.Pivot(${values}, {"a","b","c"}, "Attribute", "Value"`;
  await expect(evaluatePowerQuery(`${pivot}, List.Max)`, [], false)).resolves.toEqual([
    ['Key', 'a', 'b', 'c'], ['x', 1, null, 5], ['y', 2, 4, null],
  ]);
  await expect(evaluatePowerQuery(`${pivot})`, [], false)).rejects.toThrow('Choose an aggregation function');
  await expect(evaluatePowerQuery('Table.FromList({List.Min({null, 3, 2}, 0, null, false), List.Max({}, 7)}, Splitter.SplitByNothing())', [], false))
    .resolves.toEqual([['Column1'], [2], [7]]);
});

it('converts regional dates, groups identical dates and writes both Excel date systems', async () => {
  const source = `let
    Raw = #table({"Due", "Amount"}, {{"29/02/2024", 8}, {"30/01/2024", 6}, {"2024-02-29", 12}}),
    Typed = Table.TransformColumnTypes(Raw, {{"Due", type date}}, "en-GB"),
    Grouped = Table.Group(Typed, {"Due"}, {{"Total", each List.Sum([Amount]), type number}}),
    Sorted = Table.Sort(Grouped, {{"Due", Order.Ascending}})
  in Table.AddColumn(Sorted, "Next", each Date.AddMonths([Due], 1))`;
  const output = await evaluateOutput(source, [], false);
  expect(output.rows).toEqual([['Due', 'Total', 'Next'], [45321, 6, 45351], [45351, 20, 45380]]);
  expect(output.numberFormat?.(1, 0)).toBe('yyyy-mm-dd');
  expect(output.numberFormat?.(1, 1)).toBeUndefined();
  expect(output.numberFormat?.(1, 2)).toBe('yyyy-mm-dd');
  const legacy = await evaluateOutput(source, [], false, new Map(), undefined, new Map(), { date1904: true });
  expect(legacy.rows[2]).toEqual([43889, 20, 43918]);
  await expect(evaluatePowerQuery('#table({"Jan","Feb","Mar"}, {{#date(1900,1,1),#date(1900,2,28),#date(1900,3,1)}})',
    [], false)).resolves.toEqual([['Jan', 'Feb', 'Mar'], [1, 59, 61]]);
});

it('keeps datetime, time, and duration arithmetic numeric and validates calendar bounds', async () => {
  const source = `let
    Start = #date(2024,2,29) & #time(12,0,0),
    Stop = Start + #duration(0,6,0,0),
    Elapsed = Stop - Start,
    Earlier = DateTime.From(-1.25),
    Wrapped = #time(23,0,0) + #duration(0,2,0,0)
  in #table({"Start", "Stop", "Elapsed", "Hours", "Earlier", "First", "Wrapped", "Invalid", "Equal", "Midnight", "Null"}, {{
    Start, Stop, Elapsed, Duration.TotalHours(Elapsed), Date.Day(Earlier), Number.From(Earlier),
    Time.Hour(Wrapped), try Date.From("2023-02-29") otherwise "invalid", Start < Stop and Start = #datetime(2024,2,29,12,0,0),
    Time.Hour(#time(24,0,0)), Date.Month(null)
  }})`;
  const output = await evaluateOutput(source, [], false);
  expect(output.rows[1]).toEqual([45351.5, 45351.75, 0.25, 6, 29, -1.25, 1, 'invalid', true, 24, null]);
  expect(output.numberFormat?.(1, 0)).toBe('yyyy-mm-dd hh:mm:ss');
  expect(output.numberFormat?.(1, 2)).toBe('[h]:mm:ss');
  await expect(evaluatePowerQuery('Time.From(1)', [], false)).rejects.toThrow('less than one');
});

it('handles M try, otherwise, catch, and lazy binding errors', async () => {
  const source = `let
    Fault = error Error.Record("Inventory.Error", "Bad quantity", "Café"),
    Unused = error "This binding is lazy",
    Success = try 21,
    Result = try Fault,
    Again = try Fault catch (problem) => problem[Detail],
    Missing = try Number.From("n/a") otherwise 0,
    Fallback = try Fault catch () => 3,
    Lazy = try [Count=error "Deferred"],
    Late = try Record.Field(Lazy[Value], "Count")
  in #table({"Failed", "Reason", "Message", "Detail", "Success", "Value", "Fallback", "Catch", "Deferred"}, {{
    Result[HasError], Result[Error][Reason], Result[Error][Message], Again,
    Success[HasError], Success[Value], Missing, Fallback, Late[Error][Message]
  }})`;
  await expect(evaluatePowerQuery(source, [], false)).resolves.toEqual([
    ['Failed', 'Reason', 'Message', 'Detail', 'Success', 'Value', 'Fallback', 'Catch', 'Deferred'],
    [true, 'Inventory.Error', 'Bad quantity', 'Café', false, 21, 0, 3, 'Deferred'],
  ]);
  await expect(evaluatePowerQuery('try error "first" otherwise error "replacement"', [], false)).rejects.toThrow('replacement');
  await expect(evaluatePowerQuery('Table.AddColumn(#table({"Raw"}, {{"37"}, {"n/a"}}), "Result", each try Number.From([Raw]) otherwise null)', [], false))
    .resolves.toEqual([['Raw', 'Result'], ['37', 37], ['n/a', null]]);
});

it('reads web data and response metadata with per-run request reuse', async () => {
  const requests: string[][] = [];
  const server = createServer((request, response) => {
    const url = new URL(request.url!, 'http://127.0.0.1');
    requests.push([request.method!, url.pathname, url.searchParams.get('q') ?? '', String(request.headers['x-units'] ?? '')]);
    if (url.pathname === '/slow') return;
    const missing = url.pathname === '/missing';
    response.writeHead(missing ? 404 : 200, { 'Content-Type': 'application/json', 'X-Units': 'cases' });
    response.end(JSON.stringify({ count: missing ? 0 : 24 }));
  });
  await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve));
  const address = server.address();
  if (!address || typeof address === 'string') throw new Error('HTTP test fixture has no port.');
  const base = `http://127.0.0.1:${address.port}`;
  const get = `Web.Contents("${base}/api", [RelativePath="orders", Query=[q="A&B"], Headers=[#"X-Units"="cases"]])`;
  const query = `#table({"Count", "Status", "Units"}, {{
    Json.Document(${get})[count],
    Value.Metadata(${get})[#"Response.Status"],
    Record.Field(Web.Headers("${base}/api/orders"), "X-Units")
  }})`;
  try {
    await expect(evaluatePowerQuery(query, [], false)).resolves.toEqual([['Count', 'Status', 'Units'], [24, 200, 'cases']]);
    expect(requests).toEqual([['GET', '/api/orders', 'A&B', 'cases'], ['HEAD', '/api/orders', '', '']]);
    await expect(evaluatePowerQuery(query, [], false)).resolves.toEqual([['Count', 'Status', 'Units'], [24, 200, 'cases']]);
    expect(requests).toHaveLength(4);

    const response = `Web.Contents("${base}/missing", [ManualStatusHandling={404}])`;
    await expect(evaluatePowerQuery(`#table({"Count", "Status"}, {{Json.Document(${response})[count], Value.Metadata(${response})[#"Response.Status"]}})`, [], false))
      .resolves.toEqual([['Count', 'Status'], [0, 404]]);
    await expect(evaluatePowerQuery(`Web.Contents("${base}/missing")`, [], false)).rejects.toThrow('HTTP 404');
    const failing = `Web.Contents("${base}/missing")`;
    const priorRequests = requests.length;
    await expect(evaluatePowerQuery(`#table({"Kind", "Value"}, {{
      try ${failing} catch (problem) => problem[Reason],
      try Json.Document(${failing})[count] otherwise Json.Document(${get})[count]
    }})`, [], false)).resolves.toEqual([['Kind', 'Value'], ['DataSource.Error', 24]]);
    expect(requests.slice(priorRequests)).toEqual([['GET', '/missing', '', ''], ['GET', '/api/orders', 'A&B', 'cases']]);

    const controller = new AbortController();
    const canceled = evaluatePowerQuery(`try Web.Contents("${base}/slow") otherwise #table({"Result"}, {{42}})`,
      [], false, new Map(), undefined, new Map(), { signal: controller.signal });
    controller.abort(new Error('Query view closed'));
    await expect(canceled).rejects.toThrow('Query view closed');
    await expect(evaluatePowerQuery('Web.Contents("file:///inventory")', [], false)).rejects.toThrow('HTTP or HTTPS');
    await expect(evaluatePowerQuery(`Web.Contents("${base}/slow", [Timeout=#duration(0,0,0,0.025)])`, [], false)).rejects.toThrow('timed out');
  } finally {
    server.closeAllConnections();
    await new Promise<void>(resolve => server.close(() => resolve()));
  }
});

it('uses the attached workbook query fallback for an empty file', async () => {
  const files = new Map([['empty.xls', new Uint8Array()]]);
  const source = 'try Excel.Workbook(File.Contents("empty.xls")) catch (e) => #table({"Reason", "Message"}, {{e[Reason], e[Message]}})';
  await expect(evaluatePowerQuery(source, [], false, new Map(), undefined, files)).resolves.toEqual([
    ['Reason', 'Message'], ['DataSource.Error', 'Excel.Workbook cannot open an empty file.'],
  ]);
});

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

it('navigates attached Excel sheets, structured tables and names and honors dimension settings', async () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Warehouse');
  sheet.addTable({
    name: 'Parts', ref: 'B2', headerRow: true, totalsRow: false,
    columns: [{ name: 'Code' }, { name: 'Units' }, { name: 'Active' }],
    rows: [['Bolt', 12, true], ['Nut', 8, false]],
  });
  workbook.definedNames.add('Warehouse!$B$3:$C$4', 'Booked');
  workbook.addWorksheet('Obsolete', { state: 'veryHidden' }).getCell('D3').value = 'Brake';
  const bytes = await workbook.xlsx.writeBuffer() as unknown as ArrayBuffer;
  const zip = await JSZip.loadAsync(bytes);
  const part = 'xl/worksheets/sheet1.xml';
  const xml = await zip.file(part)!.async('string');
  expect(xml).toContain('<dimension ref="B2:D4"/>');
  zip.file(part, xml.replace('<dimension ref="B2:D4"/>', '<dimension ref="B2:D3"/>'));
  const data = await zip.generateAsync({ type: 'uint8array' });
  const binary = 'File.Contents("parts-file")';
  const files = new Map([['parts-file', data]]);
  const evaluate = (expression: string) => evaluatePowerQuery(expression, [], false, new Map(), undefined, files);
  await expect(evaluate(`Table.SelectColumns(Excel.Workbook(${binary}), {"Name", "Kind", "Hidden"})`)).resolves.toEqual([
    ['Name', 'Kind', 'Hidden'], ['Warehouse', 'Sheet', false], ['Obsolete', 'Sheet', true],
    ['Parts', 'Table', false], ['Booked', 'DefinedName', false],
  ]);
  await expect(evaluate(`Excel.Workbook(${binary}, true, true){[Item="Warehouse",Kind="Sheet"]}[Data]`))
    .resolves.toEqual([['Code', 'Units', 'Active'], ['Bolt', 12, true]]);
  await expect(evaluate(`Excel.Workbook(${binary}, [UseHeaders=true, InferSheetDimensions=true]){[Item="Warehouse",Kind="Sheet"]}[Data]`))
    .resolves.toEqual([['Code', 'Units', 'Active'], ['Bolt', 12, true], ['Nut', 8, false]]);
  await expect(evaluate(`Excel.Workbook(${binary}){[Item="Parts",Kind="Table"]}[Data]`))
    .resolves.toEqual([['Code', 'Units', 'Active'], ['Bolt', 12, true], ['Nut', 8, false]]);
  await expect(evaluate(`Excel.Workbook(${binary}){[Item="Booked",Kind="DefinedName"]}[Data]`))
    .resolves.toEqual([['Column1', 'Column2'], ['Bolt', 12], ['Nut', 8]]);
}, 20_000);

it('loads a workbook attachment once needed by another M section member', async () => {
  const workbook = new ExcelJS.Workbook();
  workbook.addWorksheet('Data').addRows([['Name', 'Amount'], ['Oak', 18]]);
  const source = 'Table.PromoteHeaders(Imported)';
  const members = new Map([
    ['Result', source],
    ['Imported', 'Excel.Workbook(File.Contents("monthly.xlsx")){[Item="Data",Kind="Sheet"]}[Data]'],
    ['Unused', 'Excel.Workbook(File.Contents("other.xlsx"))'],
  ]);
  const bytes = new Uint8Array(await workbook.xlsx.writeBuffer() as unknown as ArrayBuffer);
  await expect(evaluatePowerQuery(source, [], false, new Map(), { active: 'Result', members }, new Map([['monthly.xlsx', bytes]])))
    .resolves.toEqual([['Name', 'Amount'], ['Oak', 18]]);
});

it.each(['xls', 'xlsb'] as const)('uses attached %s worksheets as Power Query sources', async bookType => {
  const engine = await import('xlsx');
  const workbook = engine.utils.book_new();
  engine.utils.book_append_sheet(workbook, engine.utils.aoa_to_sheet([['Region', 'Units'], ['North', 21]]), 'Orders');
  const data = Uint8Array.from(new Uint8Array(engine.write(workbook, { type: 'array', bookType }) as ArrayBuffer));
  await expect(evaluatePowerQuery('Excel.Workbook(File.Contents("orders"), true){[Item="Orders",Kind="Sheet"]}[Data]',
    [], false, new Map(), undefined, new Map([['orders', data]]))).resolves.toEqual([['Region', 'Units'], ['North', 21]]);
}, 20_000);

it('flattens a locally attached JSON document using the Power Query list and record expansion workflow', async () => {
  const json = {
    runs: [
      { job: 'R1', details: { city: 'Québec', units: 7 }, tags: ['cold', 'overnight'] },
      { job: 'R2', details: { city: 'Victoria' }, tags: ['local'] },
      { job: 'R3', details: null, tags: null },
      { job: 'R4', details: { city: 'Ottawa', units: 2 }, tags: [] },
    ],
  };
  const files = new Map([['reports/jobs.json', new TextEncoder().encode(JSON.stringify(json))]]);
  const query = `let
    Source = Json.Document(File.Contents("reports/jobs.json")),
    ListTable = Table.FromList(Source[runs], Splitter.SplitByNothing(), null, null, ExtraValues.Error),
    Jobs = Table.ExpandRecordColumn(ListTable, "Column1", {"job", "details", "tags"}),
    Details = Table.ExpandRecordColumn(Jobs, "details", {"city", "units"}, {"City", "Units"})
  in Table.ExpandListColumn(Details, "tags")`;
  await expect(evaluatePowerQuery(query, [], false, new Map(), undefined, files)).resolves.toEqual([
    ['job', 'City', 'Units', 'tags'],
    ['R1', 'Québec', 7, 'cold'], ['R1', 'Québec', 7, 'overnight'],
    ['R2', 'Victoria', null, 'local'], ['R3', null, null, null],
  ]);
});

it('supports typed record tables, explicit missing fields and scalar record operations', async () => {
  const query = `let
    Records = Json.Document("[{""title"":""Early"",""amount"":4},{""title"":""Late""}]"),
    Data = Table.FromRecords(Records, type table [title=text, amount=nullable number], MissingField.UseNull),
    Labels = Table.AddColumn(Data, "Label", each Text.Combine({[title], Text.From([amount])}, "-"))
  in Labels`;
  await expect(evaluatePowerQuery(query, [], false)).resolves.toEqual([
    ['title', 'amount', 'Label'], ['Early', 4, 'Early-4'], ['Late', null, 'Late'],
  ]);
  await expect(evaluatePowerQuery('Table.FromRecords({[Name="A"], [Other="B"]}, {"Name"})', [], false)).rejects.toThrow('source record');
  await expect(evaluatePowerQuery('Record.ToTable([Present=Record.FieldOrDefault([X=null],"X",3), Missing=Record.FieldOrDefault([],"X",3)])',
    [], false)).resolves.toEqual([['Name', 'Value'], ['Present', null], ['Missing', 3]]);
  await expect(evaluatePowerQuery('Table.FromList({"A,1","B"}, null, {"Code","Units"}, "n/a")', [], false))
    .resolves.toEqual([['Code', 'Units'], ['A', '1'], ['B', 'n/a']]);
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
