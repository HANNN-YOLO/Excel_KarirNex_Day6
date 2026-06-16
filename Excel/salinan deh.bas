Attribute VB_Name = "Module5"
Sub test_deh()
'
' test_deh Macro
' semoga berhasil
'

'
    Range("L3").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy
    Range("C3").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Columns("C:C").EntireColumn.AutoFit
    Columns("D:D").EntireColumn.AutoFit
    Columns("E:E").EntireColumn.AutoFit
    Columns("F:F").EntireColumn.AutoFit
    Columns("G:G").EntireColumn.AutoFit
    Columns("H:H").EntireColumn.AutoFit
    Range("D4").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.Style = "Comma"
    Range("C3").Select
    ActiveCell.FormulaR1C1 = "Months "
    Range("C4").Select
    Columns("C:C").EntireColumn.AutoFit
    Range("C3").Select
    Range(Selection, Selection.End(xlToRight)).Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent1
        .TintAndShade = 0.599993896298105
        .PatternTintAndShade = 0
    End With
    With Selection.Font
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = 0
    End With
    Selection.Font.Bold = True
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent1
        .TintAndShade = 0.399975585192419
        .PatternTintAndShade = 0
    End With
    Range("C16").Select
    ActiveCell.FormulaR1C1 = "Totak"
    Range("D16").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=SUM(R[-12]C:R[-1]C)"
    Range("D16").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Range(Selection, Selection.End(xlToRight)).Select
    Range("XEH16").Select
    ActiveWindow.ScrollColumn = 16217
    ActiveWindow.ScrollColumn = 16143
    ActiveWindow.ScrollColumn = 15847
    ActiveWindow.ScrollColumn = 15748
    ActiveWindow.ScrollColumn = 15649
    ActiveWindow.ScrollColumn = 15501
    ActiveWindow.ScrollColumn = 15402
    ActiveWindow.ScrollColumn = 15328
    ActiveWindow.ScrollColumn = 15304
    ActiveWindow.ScrollColumn = 15230
    ActiveWindow.ScrollColumn = 15180
    ActiveWindow.ScrollColumn = 15155
    ActiveWindow.ScrollColumn = 15106
    ActiveWindow.ScrollColumn = 15081
    ActiveWindow.ScrollColumn = 15057
    ActiveWindow.ScrollColumn = 15007
    ActiveWindow.ScrollColumn = 14958
    ActiveWindow.ScrollColumn = 14933
    ActiveWindow.ScrollColumn = 14884
    ActiveWindow.ScrollColumn = 14859
    ActiveWindow.ScrollColumn = 14835
    ActiveWindow.ScrollColumn = 14785
    ActiveWindow.ScrollColumn = 14761
    ActiveWindow.ScrollColumn = 14736
    ActiveWindow.ScrollColumn = 14711
    ActiveWindow.ScrollColumn = 14687
    ActiveWindow.ScrollColumn = 14662
    ActiveWindow.ScrollColumn = 14637
    ActiveWindow.ScrollColumn = 14612
    ActiveWindow.ScrollColumn = 14588
    ActiveWindow.ScrollColumn = 14563
    ActiveWindow.ScrollColumn = 14538
    ActiveWindow.ScrollColumn = 14514
    ActiveWindow.ScrollColumn = 14489
    ActiveWindow.ScrollColumn = 14464
    ActiveWindow.ScrollColumn = 14440
    ActiveWindow.ScrollColumn = 14415
    ActiveWindow.ScrollColumn = 14390
    ActiveWindow.ScrollColumn = 14341
    ActiveWindow.ScrollColumn = 14267
    ActiveWindow.ScrollColumn = 14242
    ActiveWindow.ScrollColumn = 14168
    ActiveWindow.ScrollColumn = 14119
    ActiveWindow.ScrollColumn = 14069
    ActiveWindow.ScrollColumn = 14020
    ActiveWindow.ScrollColumn = 13946
    ActiveWindow.ScrollColumn = 13921
    ActiveWindow.ScrollColumn = 13847
    ActiveWindow.ScrollColumn = 13798
    ActiveWindow.ScrollColumn = 13675
    ActiveWindow.ScrollColumn = 13650
    ActiveWindow.ScrollColumn = 13600
    ActiveWindow.ScrollColumn = 13551
    ActiveWindow.ScrollColumn = 13526
    ActiveWindow.ScrollColumn = 13477
    ActiveWindow.ScrollColumn = 13403
    ActiveWindow.ScrollColumn = 13378
    ActiveWindow.ScrollColumn = 13329
    ActiveWindow.ScrollColumn = 13304
    ActiveWindow.ScrollColumn = 13255
    ActiveWindow.ScrollColumn = 13206
    ActiveWindow.ScrollColumn = 13181
    ActiveWindow.ScrollColumn = 13082
    ActiveWindow.ScrollColumn = 13033
    ActiveWindow.ScrollColumn = 12983
    ActiveWindow.ScrollColumn = 12934
    ActiveWindow.ScrollColumn = 12885
    ActiveWindow.ScrollColumn = 12860
    ActiveWindow.ScrollColumn = 12811
    ActiveWindow.ScrollColumn = 12737
    ActiveWindow.ScrollColumn = 12712
    ActiveWindow.ScrollColumn = 12638
    ActiveWindow.ScrollColumn = 12564
    ActiveWindow.ScrollColumn = 12514
    ActiveWindow.ScrollColumn = 12465
    ActiveWindow.ScrollColumn = 12416
    ActiveWindow.ScrollColumn = 12342
    ActiveWindow.ScrollColumn = 12317
    ActiveWindow.ScrollColumn = 12268
    ActiveWindow.ScrollColumn = 12194
    ActiveWindow.ScrollColumn = 12144
    ActiveWindow.ScrollColumn = 12095
    ActiveWindow.ScrollColumn = 12021
    ActiveWindow.ScrollColumn = 11947
    ActiveWindow.ScrollColumn = 11897
    ActiveWindow.ScrollColumn = 11873
    ActiveWindow.ScrollColumn = 11823
    ActiveWindow.ScrollColumn = 11799
    ActiveWindow.ScrollColumn = 11774
    ActiveWindow.ScrollColumn = 11725
    ActiveWindow.ScrollColumn = 11700
    ActiveWindow.ScrollColumn = 11675
    ActiveWindow.ScrollColumn = 11601
    ActiveWindow.ScrollColumn = 11577
    ActiveWindow.ScrollColumn = 11552
    ActiveWindow.ScrollColumn = 11502
    ActiveWindow.ScrollColumn = 11478
    ActiveWindow.ScrollColumn = 11354
    ActiveWindow.ScrollColumn = 11330
    ActiveWindow.ScrollColumn = 11305
    ActiveWindow.ScrollColumn = 11280
    ActiveWindow.ScrollColumn = 11256
    ActiveWindow.ScrollColumn = 11206
    ActiveWindow.ScrollColumn = 11182
    ActiveWindow.ScrollColumn = 11157
    ActiveWindow.ScrollColumn = 11132
    ActiveWindow.ScrollColumn = 11108
    ActiveWindow.ScrollColumn = 11083
    ActiveWindow.ScrollColumn = 11058
    ActiveWindow.ScrollColumn = 11034
    ActiveWindow.ScrollColumn = 11009
    ActiveWindow.ScrollColumn = 10984
    ActiveWindow.ScrollColumn = 10959
    ActiveWindow.ScrollColumn = 10935
    ActiveWindow.ScrollColumn = 10910
    ActiveWindow.ScrollColumn = 10885
    ActiveWindow.ScrollColumn = 10861
    ActiveWindow.ScrollColumn = 10836
    ActiveWindow.ScrollColumn = 10811
    ActiveWindow.ScrollColumn = 10787
    ActiveWindow.ScrollColumn = 10737
    ActiveWindow.ScrollColumn = 10688
    ActiveWindow.ScrollColumn = 10614
    ActiveWindow.ScrollColumn = 10565
    ActiveWindow.ScrollColumn = 10515
    ActiveWindow.ScrollColumn = 10392
    ActiveWindow.ScrollColumn = 10367
    ActiveWindow.ScrollColumn = 10244
    ActiveWindow.ScrollColumn = 10194
    ActiveWindow.ScrollColumn = 10046
    ActiveWindow.ScrollColumn = 9923
    ActiveWindow.ScrollColumn = 9849
    ActiveWindow.ScrollColumn = 9725
    ActiveWindow.ScrollColumn = 9651
    ActiveWindow.ScrollColumn = 9528
    ActiveWindow.ScrollColumn = 9404
    ActiveWindow.ScrollColumn = 9108
    ActiveWindow.ScrollColumn = 9034
    ActiveWindow.ScrollColumn = 8936
    ActiveWindow.ScrollColumn = 8911
    ActiveWindow.ScrollColumn = 8837
    ActiveWindow.ScrollColumn = 8787
    ActiveWindow.ScrollColumn = 8763
    ActiveWindow.ScrollColumn = 8713
    ActiveWindow.ScrollColumn = 8689
    ActiveWindow.ScrollColumn = 8615
    ActiveWindow.ScrollColumn = 8590
    ActiveWindow.ScrollColumn = 8541
    ActiveWindow.ScrollColumn = 8516
    ActiveWindow.ScrollColumn = 8491
    ActiveWindow.ScrollColumn = 8417
    ActiveWindow.ScrollColumn = 8393
    ActiveWindow.ScrollColumn = 8368
    ActiveWindow.ScrollColumn = 8343
    ActiveWindow.ScrollColumn = 8294
    ActiveWindow.ScrollColumn = 8269
    ActiveWindow.ScrollColumn = 8244
    ActiveWindow.ScrollColumn = 8220
    ActiveWindow.ScrollColumn = 8195
    ActiveWindow.ScrollColumn = 8146
    ActiveWindow.ScrollColumn = 8096
    ActiveWindow.ScrollColumn = 8047
    ActiveWindow.ScrollColumn = 7800
    ActiveWindow.ScrollColumn = 7751
    ActiveWindow.ScrollColumn = 7726
    ActiveWindow.ScrollColumn = 7677
    ActiveWindow.ScrollColumn = 7627
    ActiveWindow.ScrollColumn = 7603
    ActiveWindow.ScrollColumn = 7578
    ActiveWindow.ScrollColumn = 7529
    ActiveWindow.ScrollColumn = 7504
    ActiveWindow.ScrollColumn = 7479
    ActiveWindow.ScrollColumn = 7455
    ActiveWindow.ScrollColumn = 7430
    ActiveWindow.ScrollColumn = 7405
    ActiveWindow.ScrollColumn = 7356
    ActiveWindow.ScrollColumn = 7331
    ActiveWindow.ScrollColumn = 7282
    ActiveWindow.ScrollColumn = 7232
    ActiveWindow.ScrollColumn = 7183
    ActiveWindow.ScrollColumn = 7158
    ActiveWindow.ScrollColumn = 7134
    ActiveWindow.ScrollColumn = 7035
    ActiveWindow.ScrollColumn = 6961
    ActiveWindow.ScrollColumn = 6912
    ActiveWindow.ScrollColumn = 6862
    ActiveWindow.ScrollColumn = 6418
    ActiveWindow.ScrollColumn = 6319
    ActiveWindow.ScrollColumn = 6171
    ActiveWindow.ScrollColumn = 6048
    ActiveWindow.ScrollColumn = 5850
    ActiveWindow.ScrollColumn = 5776
    ActiveWindow.ScrollColumn = 5677
    ActiveWindow.ScrollColumn = 5505
    ActiveWindow.ScrollColumn = 5431
    ActiveWindow.ScrollColumn = 5233
    ActiveWindow.ScrollColumn = 5134
    ActiveWindow.ScrollColumn = 5060
    ActiveWindow.ScrollColumn = 4962
    ActiveWindow.ScrollColumn = 4838
    ActiveWindow.ScrollColumn = 4740
    ActiveWindow.ScrollColumn = 4468
    ActiveWindow.ScrollColumn = 4345
    ActiveWindow.ScrollColumn = 4172
    ActiveWindow.ScrollColumn = 3802
    ActiveWindow.ScrollColumn = 3629
    ActiveWindow.ScrollColumn = 3407
    ActiveWindow.ScrollColumn = 3160
    ActiveWindow.ScrollColumn = 2938
    ActiveWindow.ScrollColumn = 2518
    ActiveWindow.ScrollColumn = 2271
    ActiveWindow.ScrollColumn = 2099
    ActiveWindow.ScrollColumn = 988
    ActiveWindow.ScrollColumn = 864
    ActiveWindow.ScrollColumn = 692
    ActiveWindow.ScrollColumn = 445
    ActiveWindow.ScrollColumn = 346
    ActiveWindow.ScrollColumn = 247
    ActiveWindow.ScrollColumn = 75
    ActiveWindow.ScrollColumn = 25
    ActiveWindow.ScrollColumn = 1
    Range("D16:H16").Select
    Range("D16:H16").Select
    Range("E16").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=SUM(R[-12]C:R[-1]C)"
    Range("F16").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=SUM(R[-12]C:R[-1]C)"
    Range("G16").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=SUM(R[-12]C:R[-1]C)"
    Range("H16").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=SUM(R[-12]C:R[-1]C)"
    Range("H17").Select
End Sub


