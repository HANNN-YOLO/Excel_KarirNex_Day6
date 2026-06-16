Attribute VB_Name = "Module6"
Sub last_deh()
'
' last_deh Macro
' akalin simpan nya"&chr(13)&" last
'

'
    Range("L3").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy
    Range("A3").Select
    ActiveSheet.Paste
    Range("A3").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "Months "
    Range("A4").Select
    Columns("A:A").EntireColumn.AutoFit
    Columns("B:B").EntireColumn.AutoFit
    Columns("C:C").EntireColumn.AutoFit
    Columns("D:D").EntireColumn.AutoFit
    Columns("E:E").EntireColumn.AutoFit
    Columns("F:F").EntireColumn.AutoFit
    Range("A16").Select
    ActiveCell.FormulaR1C1 = "Total"
    Range("B16").Select
    Windows("Book1").Activate
    Windows("EXCEL KARIRNEX DAY 6 - VBA.xlsx").Activate
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=SUM(R[-12]C:R[-1]C)"
    Range("B16:F16").Select
    Selection.FillDown
End Sub

