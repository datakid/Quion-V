Attribute VB_Name = "QuoinCheck"
Option Explicit
Private report As Worksheet
Private total As Long, differences As Long

Sub QuoinCheck()
Dim v As Variant
Set report = ThisWorkbook.Worksheets.Add
report.Range("A1:C1").Value = Array("Check", "Quoin", "Excel")
total = 0
differences = 0
ThisWorkbook.Worksheets.Add
Range("A1").Value = "Name"
Range("B1").Value = "Qty"
Range("A2").Value = "Bob"
Range("A3").Value = "Ann"
Range("A4").Value = ChrW(1576)
Range("A5").Value = ChrW(1575)
Range("B2").Value = 10
Range("B3").Value = 4
Range("B4").Value = 7
Range("B5").Value = "007"
Range("C2:C5").Formula = "=B2*2"
Range("D1").Value = ""
On Error Resume Next
v = "<error>"
v = CLng(2.5)
Verify "CLng(2.5)", v, 2
v = "<error>"
v = CLng(3.5)
Verify "CLng(3.5)", v, 4
v = "<error>"
v = CLng(-2.5)
Verify "CLng(-2.5)", v, -2
v = "<error>"
v = Round(2.345, 2)
Verify "Round(2.345, 2)", v, 2.34
v = "<error>"
v = Round(2.5)
Verify "Round(2.5)", v, 2
v = "<error>"
v = WorksheetFunction.Round(2.345, 2)
Verify "WorksheetFunction.Round(2.345, 2)", v, 2.35
v = "<error>"
v = 7.5 \ 2
Verify "7.5 \ 2", v, 4
v = "<error>"
v = -7 Mod 3
Verify "-7 Mod 3", v, -1
v = "<error>"
v = -2 ^ 2
Verify "-2 ^ 2", v, -4
v = "<error>"
v = Int(-2.5)
Verify "Int(-2.5)", v, -3
v = "<error>"
v = Fix(-2.5)
Verify "Fix(-2.5)", v, -2
v = "<error>"
v = True + 2
Verify "True + 2", v, 1
v = "<error>"
v = True & "|" & (0.1 + 0.2)
Verify "True & ""|"" & (0.1 + 0.2)", v, "True|0.3"
v = "<error>"
v = "a" + "b"
Verify """a"" + ""b""", v, "ab"
v = "<error>"
v = Len(" x ")
Verify "Len("" x "")", v, 3
v = "<error>"
v = Mid("hello", 2, 3)
Verify "Mid(""hello"", 2, 3)", v, "ell"
v = "<error>"
v = InStr(4, "banana", "na")
Verify "InStr(4, ""banana"", ""na"")", v, 5
v = "<error>"
v = InStrRev("a.b.c", ".")
Verify "InStrRev(""a.b.c"", ""."")", v, 4
v = "<error>"
v = Replace("a-b-c", "-", "+")
Verify "Replace(""a-b-c"", ""-"", ""+"")", v, "a+b+c"
v = "<error>"
v = StrConv("ann SMITH", vbProperCase)
Verify "StrConv(""ann SMITH"", vbProperCase)", v, "Ann Smith"
v = "<error>"
v = "AB12" Like "A?##"
Verify """AB12"" Like ""A?##""", v, True
v = "<error>"
v = "x.y" Like "[!a-w].*"
Verify """x.y"" Like ""[!a-w].*""", v, True
v = "<error>"
v = StrComp("b", "a")
Verify "StrComp(""b"", ""a"")", v, 1
v = "<error>"
v = "a" < "B"
Verify """a"" < ""B""", v, False
v = "<error>"
v = Val(" 12.5abc")
Verify "Val("" 12.5abc"")", v, 12.5
v = "<error>"
v = IsNumeric("12")
Verify "IsNumeric(""12"")", v, True
v = "<error>"
v = IsNumeric("ab")
Verify "IsNumeric(""ab"")", v, False
v = "<error>"
v = TypeName(CLng(5))
Verify "TypeName(CLng(5))", v, "Long"
v = "<error>"
v = TypeName(5)
Verify "TypeName(5)", v, "Integer"
v = "<error>"
v = Weekday(DateSerial(2026, 12, 30))
Verify "Weekday(DateSerial(2026, 12, 30))", v, 4
v = "<error>"
v = DateDiff("d", DateSerial(2026, 1, 1), DateSerial(2027, 1, 1))
Verify "DateDiff(""d"", DateSerial(2026, 1, 1), DateSerial(2027, 1, 1))", v, 365
v = "<error>"
v = Format(DateSerial(2026, 3, 5), "yyyy-mm-dd")
Verify "Format(DateSerial(2026, 3, 5), ""yyyy-mm-dd"")", v, "2026-03-05"
v = "<error>"
v = Format(1234.5, "#,##0.00")
Verify "Format(1234.5, ""#,##0.00"")", v, "1,234.50"
v = "<error>"
v = Format(0.256, "0.0%")
Verify "Format(0.256, ""0.0%"")", v, "25.6%"
v = "<error>"
v = Choose(2, "a", "b")
Verify "Choose(2, ""a"", ""b"")", v, "b"
v = "<error>"
v = Switch(False, "x", True, "y")
Verify "Switch(False, ""x"", True, ""y"")", v, "y"
v = "<error>"
v = Range("B5").Value + 1
Verify "Range(""B5"").Value + 1", v, 8
v = "<error>"
v = IsEmpty(Range("D1"))
Verify "IsEmpty(Range(""D1""))", v, True
v = "<error>"
v = Range("C3").Value
Verify "Range(""C3"").Value", v, 8
v = "<error>"
v = Range("C3").Formula
Verify "Range(""C3"").Formula", v, "=B3*2"
v = "<error>"
v = Cells(Rows.Count, 1).End(xlUp).Row
Verify "Cells(Rows.Count, 1).End(xlUp).Row", v, 5
v = "<error>"
v = Range("A1").CurrentRegion.Columns.Count
Verify "Range(""A1"").CurrentRegion.Columns.Count", v, 3
v = "<error>"
v = WorksheetFunction.Sum(Range("B2:B5"))
Verify "WorksheetFunction.Sum(Range(""B2:B5""))", v, 28
v = "<error>"
v = WorksheetFunction.CountIf(Range("B2:B5"), ">5")
Verify "WorksheetFunction.CountIf(Range(""B2:B5""), "">5"")", v, 3
v = "<error>"
v = WorksheetFunction.SumIf(Range("A2:A5"), "ann", Range("B2:B5"))
Verify "WorksheetFunction.SumIf(Range(""A2:A5""), ""ann"", Range(""B2:B5""))", v, 4
v = "<error>"
v = WorksheetFunction.Match("ann", Range("A2:A5"), 0)
Verify "WorksheetFunction.Match(""ann"", Range(""A2:A5""), 0)", v, 2
v = "<error>"
v = WorksheetFunction.VLookup("Bob", Range("A2:B5"), 2, False)
Verify "WorksheetFunction.VLookup(""Bob"", Range(""A2:B5""), 2, False)", v, 10
v = "<error>"
v = WorksheetFunction.Large(Range("B2:B5"), 2)
Verify "WorksheetFunction.Large(Range(""B2:B5""), 2)", v, 7
v = "<error>"
v = WorksheetFunction.Median(Range("B2:B5"))
Verify "WorksheetFunction.Median(Range(""B2:B5""))", v, 7
v = "<error>"
v = Range("B2:B5").SpecialCells(xlCellTypeConstants).Count
Verify "Range(""B2:B5"").SpecialCells(xlCellTypeConstants).Count", v, 4
Range("A1:B5").Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlYes
v = "<error>"
v = Range("A2").Value
Verify "Range(""A2"").Value", v, "Ann"
v = "<error>"
v = Range("A3").Value
Verify "Range(""A3"").Value", v, "Bob"
v = "<error>"
v = Range("A4").Value
Verify "Range(""A4"").Value", v, "" & ChrW(1575) & ""
v = "<error>"
v = Range("A5").Value
Verify "Range(""A5"").Value", v, "" & ChrW(1576) & ""
v = "<error>"
v = Range("C2").Value
Verify "Range(""C2"").Value", v, 8
report.Columns("A:C").AutoFit
report.Activate
MsgBox total & " checks, " & differences & " differences"
End Sub

Private Sub Verify(ByVal label As String, ByVal actual As Variant, ByVal expected As Variant)
Dim same As Boolean
total = total + 1
If VarType(expected) = vbString Then
same = (CStr(actual) = expected)
ElseIf VarType(actual) = vbString Then
same = False
Else
same = (Abs(CDbl(actual) - CDbl(expected)) < 0.000000001)
End If
If Not same Then
differences = differences + 1
report.Cells(differences + 1, 1).Value = "'" & label
report.Cells(differences + 1, 2).Value = "'" & CStr(expected)
report.Cells(differences + 1, 3).Value = "'" & CStr(actual)
End If
End Sub
