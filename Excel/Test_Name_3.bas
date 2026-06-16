Attribute VB_Name = "Module4"
Sub Test_Name_3()
'
' Test_Name_3 Macro
' lastkah?
'

'
    Range("A8").Select
    ActiveCell.FormulaR1C1 = "REYHAN RAFAIDHIL"
    Range("A8").Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent1
        .TintAndShade = 0.399975585192419
        .PatternTintAndShade = 0
    End With
    Selection.Font.Bold = True
    With Selection.Font
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = 0
    End With
    Columns("A:A").EntireColumn.AutoFit
End Sub
