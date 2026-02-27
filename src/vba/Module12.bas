Attribute VB_Name = "Module12"
Sub Labor2_Appr()
Attribute Labor2_Appr.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor2_Appr Macro
'

'
    Sheets("LABOR").Select
    Range("AE3").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[1]C[-19]"
    Range("AE4").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[1]C[-19]"
    Range("AE6").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[8]C[-19]"
    Range("AE6").Select
    Selection.AutoFill Destination:=Range("AE6:AE16"), Type:=xlFillDefault
    Range("AE6:AE16").Select
    Range("AE17").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[9]C[-19]"
    Range("AE19").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[12]C[-19]"
    Range("AE21").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[9]C[-19]"
    Range("AE21,AE19,AE17,AE6:AE16,AE4").Select
    Range("AE4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent6
        .TintAndShade = 0.799981688894314
        .PatternTintAndShade = 0
    End With
    Sheets("JOB SUMMARY").Select
End Sub
Sub Labor3_Appr()
Attribute Labor3_Appr.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor3_Appr Macro
'

'
    Range("AG6").Select
    Sheets("LABOR").Select
    Range("AF3").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[1]C[-20]"
    Range("AF4").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[1]C[-20]"
    Range("AF6").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[8]C[-20]"
    Range("AF6").Select
    Selection.AutoFill Destination:=Range("AF6:AF16"), Type:=xlFillDefault
    Range("AF6:AF16").Select
    Range("AF17").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[14]C[-20]"
    Range("AF19").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[11]C[-20]"
    Range("AF17").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[9]C[-20]"
    Range("AF19").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[12]C[-20]"
    Range("AF21").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[9]C[-20]"
    Range("AF21,AF19,AF6:AF17,AF4").Select
    Range("AF4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent6
        .TintAndShade = 0.799981688894314
        .PatternTintAndShade = 0
    End With
    Range("AF21").Select
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
