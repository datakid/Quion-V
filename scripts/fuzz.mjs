import {extract} from '../engines/vba/extract.js'
import {preflight} from '../engines/vba/preflight.js'
import {simulate} from '../engines/vba/runtime.js'
const lines = [
  'Range("A1:B2").Offset(1, 0).Resize(2, 2).Value = Cells(1, "A").End(xlUp).Row',
  'If a > 1 And Not b Then c = IIf(a, 2, 3) Else d = -a ^ 2',
  'For Each c In Range("A1:A3")',
  'Select Case a',
  'With Worksheets("S").Range("A1")',
  'x = WorksheetFunction.VLookup("a", Range("A1:B2"), 2, False)',
  'Set d = CreateObject("Scripting.Dictionary")',
  'ReDim Preserve arr(1 To n)',
  'On Error GoTo Fail',
  'Debug.Print Format(x, "0.00"); Split(s, ",")',
  'Range("A1").Copy Destination:=Range("B1")',
  'ws.Rows(i).Delete',
  'Call Helper(a, b)',
  'Const K As Long = 5',
  'd.Add "k", 1',
  'Set tbl = ActiveSheet.ListObjects("t")',
  'tbl.ListColumns(2).DataBodyRange.FormulaR1C1 = "=RC[-1]*2"',
  'tbl.ListColumns("n").DataBodyRange.ClearContents',
  'x = tbl.ListRows.Count',
  'Range("A1:B3").SpecialCells(xlCellTypeConstants).ClearContents',
  'ActiveSheet.Copy After:=Sheets(Sheets.Count)',
  'Range("D1").PasteSpecial xlPasteValues',
  'x = Range("A1:B3").Value',
  'x = Array(1, 2)',
  'x = Range("A1").CurrentRegion.Rows.Count',
  'For Each c In Range("A1:B3").Rows',
  'With Cells(n, 1)',
  'x = Application.Match("n", Range("A1:A3"), 0)',
  'c.Offset(1, 0).Value = c.Address(False, False)',
  'Cells(n, 1).EntireRow.Delete',
  'x = ActiveSheet.UsedRange.Rows.Count',
  'Range("A1:A3").Sort Key1:=Range("A1"), Header:=xlYes',
  'Set c = Range("A1:A3").Find("n", LookAt:=xlWhole)'
]
const head =
  'Dim a As Long, b, c As Range, d As Object, arr() As Long, ws As Worksheet, s As String, n As Long, x, i As Long, tbl As ListObject'
const closers = {'For Each': '\nNext', 'Select ': '\nEnd Select', 'With ': '\nEnd With'}
const pieces = lines.flatMap(line => {
  const closer = Object.entries(closers).find(([start]) => line.startsWith(start))?.[1] ?? ''
  const tokens = line.match(/\s*("[^"]*"|\w+|:=|\S)/g)
  return tokens
    .flatMap((_, i) => [
      tokens.slice(0, i + 1).join(''),
      tokens.filter((__, j) => j !== i).join(''),
      [...tokens.slice(0, i), ')', ...tokens.slice(i)].join('')
    ])
    .map(variant => variant + closer)
})
const cell = (type, value) => ({type, value})
const book = () => ({
  active: 'S',
  sheets: new Map([
    [
      'S',
      new Map([
        ['A1', cell('String', 'n')],
        ['B1', cell('String', 'm')],
        ['A2', cell('Double', 1)],
        ['B2', cell('Double', 2)]
      ])
    ]
  ]),
  codeNames: new Map(),
  tables: [{name: 't', sheet: 'S', from: 'A1', to: 'B3', header: 1, totals: 0}]
})
const crashes = []
let accepted = 0
for (const body of pieces) {
  const source = `Attribute VB_Name = "Demo"\nSub Main()\n${head}\n${body}\nExit Sub\nFail:\nEnd Sub\nSub Helper(a, b)\nEnd Sub`
  const {modules} = await extract([new File([source], 'demo.bas')])
  let message
  try {
    message = preflight({modules, id: 0}).refusal
  } catch (error) {
    message = 'THROWN ' + error.message
  }
  if (!message) {
    accepted++
    try {
      simulate({modules, id: 0, snapshot: book()})
    } catch (error) {
      if (/Cannot |is not |undefined|null|not defined|Maximum call/.test(error.message))
        message = 'RUN ' + error.message
    }
  }
  if (message && /THROWN|RUN |Cannot |is not |undefined|null|Maximum call/.test(message))
    crashes.push(body + '  →  ' + message)
}
console.log(`${pieces.length} variants, ${accepted} accepted, ${crashes.length} internal errors`)
if (crashes.length || accepted < 10) {
  console.log(crashes.slice(0, 15).join('\n'))
  process.exit(1)
}
