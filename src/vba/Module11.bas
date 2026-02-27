Attribute VB_Name = "Module11"
Sub Labor1_Appr()
Attribute Labor1_Appr.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor1_Appr Macro
'

'
    Range("AG6").Select
    Sheets("LABOR").Select
    Range("AD3").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[1]C[-18]"
    Range("AD4").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[1]C[-18]"
    Range("AD6").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[8]C[-18]"
    Range("AD6").Select
    Selection.AutoFill Destination:=Range("AD6:AD16"), Type:=xlFillDefault
    Range("AD6:AD16").Select
    Range("AD17").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[9]C[-18]"
    Range("AD19").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[12]C[-18]"
    Range("AD21").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[9]C[-18]"
    Range("AD21,AD19,AD17,AD6:AD16,AD4").Select
    Range("AD4").Activate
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
