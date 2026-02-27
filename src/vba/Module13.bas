Attribute VB_Name = "Module13"
Sub Labor4_Appr()
Attribute Labor4_Appr.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor4_Appr Macro
'

'
    Sheets("LABOR").Select
    Range("AG3").Select
    ActiveCell.FormulaR1C1 = "=+'COP4'!R[1]C[-21]"
    Range("AG4").Select
    ActiveCell.FormulaR1C1 = "=+'COP4'!R[1]C[-21]"
    Range("AG6").Select
    ActiveCell.FormulaR1C1 = "=+'COP4'!R[8]C[-21]"
    Range("AG6").Select
    Selection.AutoFill Destination:=Range("AG6:AG16"), Type:=xlFillDefault
    Range("AG6:AG16").Select
    Range("AG17").Select
    ActiveCell.FormulaR1C1 = "=+'COP4'!R[9]C[-21]"
    Range("AG19").Select
    ActiveCell.FormulaR1C1 = "=+'COP4'!R[12]C[-21]"
    Range("AG21").Select
    ActiveCell.FormulaR1C1 = "=+'COP4'!R[9]C[-21]"
    Range("AG21,AG19,AG6:AG17,AG4").Select
    Range("AG4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent6
        .TintAndShade = 0.799981688894314
        .PatternTintAndShade = 0
    End With
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
Sub Labor5_Appr()
Attribute Labor5_Appr.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor5_Appr Macro
'

'
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
    Sheets("LABOR").Select
    Range("AH3").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=+'COP5'!R[1]C[-22]"
    Range("AH4").Select
    ActiveCell.FormulaR1C1 = "=+'COP5'!R[1]C[-22]"
    Range("AH6").Select
    ActiveCell.FormulaR1C1 = "=+'COP5'!R[8]C[-22]"
    Range("AH6").Select
    Selection.AutoFill Destination:=Range("AH6:AH16"), Type:=xlFillDefault
    Range("AH6:AH16").Select
    Range("AH17").Select
    ActiveCell.FormulaR1C1 = "=+'COP5'!R[9]C[-22]"
    Range("AH19").Select
    ActiveCell.FormulaR1C1 = "=+'COP5'!R[12]C[-22]"
    Range("AH21").Select
    ActiveCell.FormulaR1C1 = "=+'COP5'!R[9]C[-22]"
    Range("AH21,AH19,AH6:AH17,AH4").Select
    Range("AH4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent6
        .TintAndShade = 0.799981688894314
        .PatternTintAndShade = 0
    End With
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
