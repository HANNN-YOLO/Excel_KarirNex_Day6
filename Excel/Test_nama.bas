Attribute VB_Name = "Module2"
Sub Test_nama()
Attribute Test_nama.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Test_nama Macro
'

'
    Range("D8").Select
    ActiveCell.FormulaR1C1 = "REYHAN RAFAIDHL"
    Range("D8").Select
    ActiveCell.FormulaR1C1 = "REYHAN RAFAIDHL"
    Range("D8").Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent1
        .TintAndShade = 0.399975585192419
        .PatternTintAndShade = 0
    End With
    With Selection.Font
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = 0
    End With
    Columns("D:D").EntireColumn.AutoFit
End Sub
