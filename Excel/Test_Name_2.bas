Attribute VB_Name = "Module3"
Sub Test_Name_2()
Attribute Test_Name_2.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Test_Name_2 Macro
'

'
    Range("G21").Select
    ActiveCell.FormulaR1C1 = "REYHAN RAFAIIDHIL"
    Range("G21").Select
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
    Columns("G:G").EntireColumn.AutoFit
    Range("G21").Select
    Selection.Font.Bold = True
End Sub
