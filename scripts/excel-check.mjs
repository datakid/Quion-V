import {mkdir, writeFile} from 'node:fs/promises'
import {extract} from '../engines/vba/extract.js'
import {simulate} from '../engines/vba/runtime.js'

const setup = [
  'Range("A1").Value = "Name"',
  'Range("B1").Value = "Qty"',
  'Range("A2").Value = "Bob"',
  'Range("A3").Value = "Ann"',
  'Range("A4").Value = ChrW(1576)',
  'Range("A5").Value = ChrW(1575)',
  'Range("B2").Value = 10',
  'Range("B3").Value = 4',
  'Range("B4").Value = 7',
  'Range("B5").Value = "007"',
  'Range("C2:C5").Formula = "=B2*2"',
  'Range("D1").Value = ""'
]
const checks = `
CLng(2.5)
CLng(3.5)
CLng(-2.5)
Round(2.345, 2)
Round(2.5)
WorksheetFunction.Round(2.345, 2)
7.5 \\ 2
-7 Mod 3
-2 ^ 2
Int(-2.5)
Fix(-2.5)
True + 2
True & "|" & (0.1 + 0.2)
"a" + "b"
Len(" x ")
Mid("hello", 2, 3)
InStr(4, "banana", "na")
InStrRev("a.b.c", ".")
Replace("a-b-c", "-", "+")
StrConv("ann SMITH", vbProperCase)
"AB12" Like "A?##"
"x.y" Like "[!a-w].*"
StrComp("b", "a")
"a" < "B"
Val(" 12.5abc")
IsNumeric("12")
IsNumeric("ab")
TypeName(CLng(5))
TypeName(5)
Weekday(DateSerial(2026, 12, 30))
DateDiff("d", DateSerial(2026, 1, 1), DateSerial(2027, 1, 1))
Format(DateSerial(2026, 3, 5), "yyyy-mm-dd")
Format(1234.5, "#,##0.00")
Format(0.256, "0.0%")
Choose(2, "a", "b")
Switch(False, "x", True, "y")
Range("B5").Value + 1
IsEmpty(Range("D1"))
Range("C3").Value
Range("C3").Formula
Cells(Rows.Count, 1).End(xlUp).Row
Range("A1").CurrentRegion.Columns.Count
WorksheetFunction.Sum(Range("B2:B5"))
WorksheetFunction.CountIf(Range("B2:B5"), ">5")
WorksheetFunction.SumIf(Range("A2:A5"), "ann", Range("B2:B5"))
WorksheetFunction.Match("ann", Range("A2:A5"), 0)
WorksheetFunction.VLookup("Bob", Range("A2:B5"), 2, False)
WorksheetFunction.Large(Range("B2:B5"), 2)
WorksheetFunction.Median(Range("B2:B5"))
Range("B2:B5").SpecialCells(xlCellTypeConstants).Count
`
  .trim()
  .split('\n')
const declarations =
  'Dim n As Long, i As Integer, a() As Long, col As New Collection, d As Object, s As String, parts As Variant'
const scenario = (statements, expression) => ({statements: statements.split(' : '), expression})
const failing = statement => scenario('Err.Clear : ' + statement, 'Err.Number')
const scenarios = [
  failing('n = 1 / 0'),
  failing('ReDim a(2) : n = a(5)'),
  failing('i = 200 : n = i * i'),
  failing('n = "abc" + 1'),
  failing('n = WorksheetFunction.Match("zzz", Range("A2:A5"), 0)'),
  failing('Set d = CreateObject("Scripting.Dictionary") : d.Add "k", 1 : d.Add "k", 2'),
  failing('col.Add 1 : n = col(3)'),
  failing('Err.Raise 513, , "bad"'),
  scenario('n = 0 : For i = 10 To 1 Step -3 : n = n + i : Next', 'n & "," & i'),
  scenario('ReDim a(3) : a(3) = 9 : ReDim Preserve a(5)', 'a(3) & "," & UBound(a)'),
  scenario('parts = Split("a,b,c", ",") : s = Join(parts, "|")', 's'),
  scenario('n = Range("Z9").Value', 'n'),
  scenario('s = 2.5', 's'),
  scenario('n = 3.5', 'n'),
  scenario('Range("F1").Value = "1.5"', 'TypeName(Range("F1").Value)'),
  scenario('Range("F2").Value = "TRUE"', 'TypeName(Range("F2").Value)'),
  scenario('Range("F3").Value = " 5 "', 'TypeName(Range("F3").Value)'),
  scenario('Range("F4").Value = "007"', 'Range("F4").Value'),
  scenario('Range("H1:H3").Formula = "=$B$2+B3"', 'Range("H3").Formula'),
  scenario('', 'Range("A1").End(xlDown).Row'),
  scenario('', 'Range("A1:D5").SpecialCells(xlCellTypeBlanks).Count'),
  scenario('', 'IsEmpty(Range("Z9")) & (Range("Z9").Value = "") & (Range("Z9").Value = 0)'),
  scenario('', 'IsNumeric(Range("Z9").Value)'),
  scenario('', 'UCase(Trim("  Ann  ")) & Len(CStr(Range("Z9").Value))')
]
const sorted = ['Range("A2").Value', 'Range("A3").Value', 'Range("A4").Value', 'Range("A5").Value', 'Range("C2").Value']
const sort = 'Range("A1:B5").Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlYes'

const body = [
  declarations,
  ...setup,
  ...checks.map(x => 'Debug.Print ' + x),
  'On Error Resume Next',
  ...scenarios.flatMap(x => [...x.statements.filter(Boolean), 'Debug.Print ' + x.expression]),
  sort,
  ...sorted.map(x => 'Debug.Print ' + x)
]
const source = `Attribute VB_Name = "Expect"\nSub Main()\n${body.join('\n')}\nEnd Sub\n`
const {modules} = await extract([new File([source], 'expect.bas')])
const blank = {active: 'Sheet1', sheets: new Map([['Sheet1', new Map()]])}
const {output} = simulate({modules, id: 0, snapshot: blank})

const literal = ({value}) =>
  typeof value === 'string'
    ? '"' + value.replaceAll('"', '""').replace(/[^\x20-\x7e]/g, c => `" & ChrW(${c.charCodeAt(0)}) & "`) + '"'
    : typeof value === 'boolean'
      ? value
        ? 'True'
        : 'False'
      : String(value)
let at = 0
const verify = (expression, statements = []) => {
  const quoted = [...statements, expression].join(' : ').replaceAll('"', '""')
  return [`v = "<error>"`, ...statements, `v = ${expression}`, `Verify "${quoted}", v, ${literal(output[at++])}`]
}
const lines = [
  'Attribute VB_Name = "QuoinCheck"',
  'Option Explicit',
  'Private report As Worksheet',
  'Private total As Long, differences As Long',
  '',
  'Sub QuoinCheck()',
  'Dim v As Variant',
  declarations,
  'Set report = ThisWorkbook.Worksheets.Add',
  'report.Range("A1:C1").Value = Array("Check", "Quoin", "Excel")',
  'total = 0',
  'differences = 0',
  'ThisWorkbook.Worksheets.Add',
  ...setup,
  'On Error Resume Next',
  ...checks.flatMap(x => verify(x)),
  ...scenarios.flatMap(x => verify(x.expression, x.statements.filter(Boolean))),
  sort,
  ...sorted.flatMap(x => verify(x)),
  'report.Range("E1").Value = "Excel " & Application.Version',
  'report.Range("E2").Value = "Decimal " & Application.International(xlDecimalSeparator)',
  'report.Range("E3").Value = total & " checks, " & differences & " differences"',
  'report.Columns("A:E").AutoFit',
  'report.Activate',
  'MsgBox total & " checks, " & differences & " differences"',
  'End Sub',
  '',
  'Private Sub Verify(ByVal label As String, ByVal actual As Variant, ByVal expected As Variant)',
  'Dim same As Boolean',
  'total = total + 1',
  'If VarType(expected) = vbString Then',
  'same = (CStr(actual) = expected)',
  'ElseIf VarType(actual) = vbString Then',
  'same = False',
  'Else',
  'same = (Abs(CDbl(actual) - CDbl(expected)) < 0.000000001)',
  'End If',
  'If Not same Then',
  'differences = differences + 1',
  'report.Cells(differences + 1, 1).Value = "\'" & label',
  'report.Cells(differences + 1, 2).Value = "\'" & CStr(expected)',
  'report.Cells(differences + 1, 3).Value = "\'" & CStr(actual)',
  'End If',
  'End Sub',
  ''
]
await mkdir('excel', {recursive: true})
await writeFile('excel/QuoinCheck.bas', lines.join('\r\n'))
console.log(at, 'checks written')
