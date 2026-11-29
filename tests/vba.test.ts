import { expect, it } from 'vitest';
import { runVba, type SheetInput } from '../src/vba/runtime';
import { blankWorkbook, documentFor, parseDocument } from '../src/model';

const sheet: SheetInput = {
  rows: 500,
  columns: 52,
  read: (row, column) => ({ value: column === 0 ? [3, 8, 9][row] ?? null : null }),
};

it('executes VBA typed variables, helper procedures, descending loops, and formulas', () => {
  const source = `Attribute VB_Name = "TotalsModule"
Option Explicit
Rem This is a standard module export.
Sub Totals()
    Dim row As Long, total As Double
    Headings
    For row = 3 To 1 Step -1
        If Cells(row, 1).Value >= 8 Then
            total = total + Cells(row, 1).Value
        ElseIf Cells(row, 1).Value = 3 Then
            Range("D1").Value = "John's ""total""" ' Keep the apostrophe in the value
        Else
            Range("D1").ClearContents
        End If
    Next row
    Range("B2").Value = total
    Range("C1").Formula = "=SUM(A1:A3)"
    Range("C2").Value2 = Range("C1").Formula
End Sub
Private Sub Headings()
    Range("B1").Value = "Result"
End Sub`;
  expect(runVba(source, 'Totals', sheet).writes).toEqual([
    { row: 0, column: 1, kind: 'value', value: 'Result' },
    { row: 0, column: 3, kind: 'value', value: 'John\'s "total"' },
    { row: 1, column: 1, kind: 'value', value: 17 },
    { row: 0, column: 2, kind: 'formula', formula: '=SUM(A1:A3)' },
    { row: 1, column: 2, kind: 'value', value: '=SUM(A1:A3)' },
  ]);
});

it('runs post-test loops, nested exit, line continuations, and single-line If', () => {
  const source = `Sub Steps()
Dim n As Long
Do
    n = n + 1
    If n = 3 Then Exit Do
    Range("B" & CStr(n)).Value = _
        Abs(-n) * 2
Loop Until n > 5
If n = 3 Then Range("C1:C2").Value2 = True Else Range("C1").Value = False
End Sub`;
  expect(runVba(source, 'Steps', sheet).writes).toEqual([
    { row: 0, column: 1, kind: 'value', value: 2 },
    { row: 1, column: 1, kind: 'value', value: 4 },
    { row: 0, column: 2, kind: 'value', value: true },
    { row: 1, column: 2, kind: 'value', value: true },
  ]);
});

const moduleWith = (name: string, source: string) => ({ name, readSource: () => source });

it('runs qualified and local calls with separate module options and shared staged writes', () => {
  const modules = [
    moduleWith('Start', `Option Explicit
Sub Adjust()
Dim subtotal As Long
Call rates.Fill()
subtotal = Range("B1").Value
LocalCopy
Range("B3").Value = subtotal + Range("B2").Value
End Sub
Private Sub LocalCopy
Range("B2").Value = Range("B1").Value + 1
End Sub`),
    moduleWith('Rates', `Option Private Module
Public Sub Fill()
factor = 5
Range("B1").Value = 3 * factor
End Sub`),
    { name: 'Unused', readSource: () => { throw new Error('This module should stay unread.'); } },
  ];
  expect(runVba({ entry: 'START', modules }, 'Adjust', sheet).writes).toEqual([
    { row: 0, column: 1, kind: 'value', value: 15 },
    { row: 1, column: 1, kind: 'value', value: 16 },
    { row: 2, column: 1, kind: 'value', value: 31 },
  ]);
  expect(() => runVba({ entry: 'Start', modules: [moduleWith('Start',
    'Option Explicit\nSub Adjust()\nRates.Fill\nundeclared = 1\nEnd Sub'), modules[1]] }, 'Adjust', sheet))
    .toThrow(/Line 4: Variable "undeclared" is undeclared/);
});

it('resolves unqualified public calls while ignoring unrelated unsupported code', () => {
  const modules = [
    moduleWith('Start', 'Sub Adjust()\nUpdate\nEnd Sub'),
    moduleWith('Old', 'Private Sub Update()\nRange("B1").Value = 8\nEnd Sub\nPublic Function Unsupported(ByRef arg, ParamArray extra())'),
    moduleWith('Rates', 'Sub Update()\nRange("B1").Value = 17\nEnd Sub'),
  ];
  expect(runVba({ entry: 'Start', modules }, 'Adjust', sheet).writes).toEqual([
    { row: 0, column: 1, kind: 'value', value: 17 },
  ]);
  expect(() => runVba({
    entry: 'Start', modules: [...modules, moduleWith('New', 'Public Sub Update()\nEnd Sub')],
  }, 'Adjust', sheet)).toThrow('Sub "update" is ambiguous');
});

it.each([
  ['Call Helpers.Hidden()', 'Private Sub Hidden()\nEnd Sub', 'is private'],
  ['Helpers.Work', 'Public Sub Work()\nStart.Adjust\nEnd Sub', 'Recursive'],
  ['Helpers.Work', 'Public Sub Work()\nRange("B1").Value = 1 / 0\nEnd Sub', 'Line 2: Division by zero. [VBA module Helpers]'],
])('rejects embedded macro call %s when it should fail', (call, helper, error) => {
  const modules = [moduleWith('Start', `Sub Adjust()\n${call}\nEnd Sub`), moduleWith('Helpers', helper)];
  expect(() => runVba({ entry: 'Start', modules }, 'Adjust', sheet)).toThrow(error);
});

it.each([
  ['Range("A1").Value = 1 / 0', 'Division by zero'],
  ['Range("A501").Value = 1', 'outside the active worksheet'],
  ['Call Unknown()', 'was not found'],
  ['Do\nLoop', 'operation limit'],
  ['Range("A1").Value = CreateObject("Unsupported.Host")', 'Unsupported VBA function'],
  ['For x = 1 To 5 Step 0\nNext x', 'For Step must be nonzero'],
])('rejects %s with a source line', (statement, reason) => {
  expect(() => runVba(`Sub Invalid()\nRange("B1").Value = 10\n${statement}\nEnd Sub`, 'Invalid', sheet))
    .toThrow(new RegExp(`^Line 3: .*${reason}`));
});

it('preserves saved source and procedure names in a portable workbook', () => {
  const doc = documentFor(blankWorkbook());
  doc.macros = [{ id: 'one', title: 'Totals', procedure: 'Total', source: 'Sub Total()\nEnd Sub' }];
  expect(parseDocument(JSON.stringify(doc))).toEqual({ ok: true, value: doc });
  doc.macros.push(doc.macros[0]);
  expect(parseDocument(JSON.stringify(doc))).toMatchObject({ ok: false, error: 'A saved macro is invalid.' });
});

it('stages the active range and executes recorded Excel FormulaR1C1 assignments', () => {
  const source = `Sub Recorded()
Attribute Recorded.VB_ProcData.VB_Invoke_Func = " \\n14"
    Range("B2:C3").Select
    ActiveCell.FormulaR1C1 = "123"
    ActiveCell.Offset
End Sub`;
  expect(() => runVba(source, 'Recorded', sheet)).toThrow('Unsupported range method');
  const executable = source.replace('ActiveCell.Offset', 'Range("C3:C4").FormulaR1C1 = "=R[-1]C[-1]+R2C1&""RC"""');
  expect(runVba(executable, 'Recorded', sheet)).toEqual({
    writes: [
      { row: 1, column: 1, kind: 'value', value: 123 },
      { row: 2, column: 2, kind: 'formula', formula: '=B2+$A$2&"RC"' },
      { row: 3, column: 2, kind: 'formula', formula: '=B3+$A$2&"RC"' },
    ],
    selection: [{ row: 1, column: 1 }, { row: 2, column: 2 }],
  });
});
