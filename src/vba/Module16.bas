Attribute VB_Name = "Module16"
Sub Labor3_Pending()
Attribute Labor3_Pending.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor3_Pending Macro
'

'
    Range("AG42").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[4]C[-26]"
    Range("AG43").Select
    Sheets("LABOR").Select
    Range("AF3").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[1]C[-20]"
    Range("AF4").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[1]C[-20]"
    Range("AF6:AF17").Select
    Selection.ClearContents
    Range("AF19").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[12]C[-20]"
    Range("AF21").Select
    Selection.ClearContents
    Range("AF22").Select
    ActiveCell.FormulaR1C1 = "=+'COP3'!R[8]C[-20]"
    Range("AF21,AF17,AF19,AF6:AF16,AF4").Select
    Range("AF4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
