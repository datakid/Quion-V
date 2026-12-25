import {source} from '../../engines/vba/extract.js'
import {blank} from '../../engines/vba/workbook.js'
export function sample() {
  const modules = []
  function add(kind, name, text) {
    const raw = `Attribute VB_Name = "${name}"\n${text}`.replaceAll('\n', '\r\n')
    modules.push(source('VBA/' + name, new TextEncoder().encode(raw), 'utf-8', kind, name))
  }
  add(
    'Standard',
    'SalesReport',
    `Option Explicit

' Summarize monthly sales for the dashboard
Public Sub BuildReport()
    Dim total As Double
    Dim row As Long
    Dim lastRow As Long

    lastRow = 12
    total = 0

    ' Sum the sales column
    For row = 2 To lastRow
        total = total + Cells(row, 3).Value
    Next row

    ' Write the summary
    Range("E2").Value = "Total sales"
    Range("F2").Value = total
    Debug.Print total
End Sub

Private Sub ClearReport()
    Range("E2").Value = Empty
    Range("F2").Value = Empty
End Sub

Public Sub RefreshReport()
    ClearReport
    BuildReport
End Sub`
  )
  add(
    'Standard',
    'ExportData',
    `Option Explicit

Public Sub ExportSummary()
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
End Sub`
  )
  add(
    'Standard',
    'Utilities',
    `Option Explicit

Public Function LabelFor(ByVal month As String) As String
    LabelFor = "Sales: " & month
End Function`
  )
  add(
    'Class',
    'SalesRecord',
    `Option Explicit

Public Amount As Double
Public Region As String`
  )
  add(
    'Document',
    'ThisWorkbook',
    `Option Explicit

Private Sub Workbook_Open()
    RefreshReport
End Sub`
  )
  add('Document', 'Sheet1', `Option Explicit\n\n' Sales data worksheet`)
  const book = blank('Sales'),
    cells = book.sheets.get('Sales')
  cells.set('C1', {type: 'String', value: 'Sales'})
  ;[420, 590, 810, 630, 210, 340, 680, 950, 120, 750, 600].forEach((value, i) =>
    cells.set('C' + (i + 2), {type: 'Double', value})
  )
  cells.set('F4', {type: 'Double', value: 6100, formula: 'SUM(C2:C12)'})
  return {
    modules,
    book,
    refs: [
      'Visual Basic for Applications',
      'Microsoft Excel Object Library',
      'OLE Automation',
      'Microsoft Office Object Library'
    ],
    sample: true
  }
}
