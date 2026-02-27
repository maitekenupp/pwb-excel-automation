Attribute VB_Name = "Module17"
Sub Labor1_Pending()
Attribute Labor1_Pending.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor1_Pending Macro
'

'
    Range("AE42").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[4]C[-24]"
    Range("AE43").Select
    Sheets("LABOR").Select
    Range("AD3").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[1]C[-18]"
    Range("AD4").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[1]C[-18]"
    Range("AD6:AD17").Select
    Selection.ClearContents
    Range("AD19").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[12]C[-18]"
    Range("AD21").Select
    Selection.ClearContents
    Range("AD22").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[8]C[-18]"
    Range("AD21,AD19,AD6:AD17,AD4").Select
    Range("AD4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("AE20").Select
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
Sub Labor2_Pending()
Attribute Labor2_Pending.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor2_Pending Macro
'

'
    Range("AF42").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[4]C[-25]"
    Range("AF43").Select
    Sheets("LABOR").Select
    Range("AE3").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[1]C[-19]"
    Range("AE4").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[1]C[-19]"
    Range("AE6:AE17").Select
    Selection.ClearContents
    Range("AE21").Select
    Selection.ClearContents
    Range("AE22").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[8]C[-19]"
    Range("AE21,AE19,AE6:AE17,AE4").Select
    Range("AE4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("AE20").Select
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
Sub Labor4_Pending()
Attribute Labor4_Pending.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor4_Pending Macro
'

'
    Range("AH42").Select
    ActiveCell.FormulaR1C1 = "=+'COP4'!R[4]C[-27]"
    Range("AH43").Select
    ActiveWindow.SmallScroll Down:=0
    Sheets("LABOR").Select
    Range("AG3").Select
    ActiveCell.FormulaR1C1 = "=+'COP4'!R[1]C[-21]"
    Range("AG4").Select
    ActiveCell.FormulaR1C1 = "=+'COP4'!R[1]C[-21]"
    Range("AG6:AG17").Select
    Selection.ClearContents
    Range("AG21").Select
    Selection.ClearContents
    Range("AG22").Select
    ActiveCell.FormulaR1C1 = "=+'COP4'!R[8]C[-21]"
    Range("AG21,AG19,AG6:AG17,AG4").Select
    Range("AG4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("AG20").Select
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
Sub LAbor5_Pending()
Attribute LAbor5_Pending.VB_ProcData.VB_Invoke_Func = " \n14"
'
' LAbor5_Pending Macro
'

'
    Range("AI42").Select
    ActiveCell.FormulaR1C1 = "=+'COP5'!R[4]C[-28]"
    Range("AI43").Select
    Sheets("LABOR").Select
    Range("AH6:AH17").Select
    Selection.ClearContents
    Range("AH21").Select
    Selection.ClearContents
    Range("AH22").Select
    ActiveCell.FormulaR1C1 = "=+'COP5'!R[8]C[-22]"
    Range("AH21,AH19,AH6:AH17,AH4").Select
    Range("AH4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("AH20").Select
    Sheets("JOB SUMMARY").Select
    ActiveWindow.SmallScroll Down:=0
    Range("AG6").Select
End Sub
Sub Labor6_Pending()
Attribute Labor6_Pending.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor6_Pending Macro
'

'
    Range("AJ42").Select
    ActiveCell.FormulaR1C1 = "=+'COP6'!R[4]C[-29]"
    Range("AJ43").Select
    Sheets("LABOR").Select
    Range("AI6:AI17").Select
    Selection.ClearContents
    Range("AI21").Select
    Selection.ClearContents
    Range("AI21,AI19,AI17,AI6:AI16,AI4").Select
    Range("AI4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("AI22").Select
    ActiveCell.FormulaR1C1 = "=+'COP6'!R[8]C[-23]"
    Range("AI23").Select
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
Sub Labor7_Pending()
Attribute Labor7_Pending.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor7_Pending Macro
'

'
    Range("AK42").Select
    ActiveCell.FormulaR1C1 = "=+'COP7'!R[4]C[-30]"
    Range("AK43").Select
    Sheets("LABOR").Select
    Range("AJ6:AJ17").Select
    Selection.ClearContents
    Range("AJ21").Select
    Selection.ClearContents
    Range("AJ21,AJ19,AJ6:AJ17,AJ4").Select
    Range("AJ4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("AJ22").Select
    ActiveCell.FormulaR1C1 = "=+'COP7'!R[8]C[-24]"
    Range("AJ23").Select
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
Sub Labor8_Pending()
Attribute Labor8_Pending.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor8_Pending Macro
'

'
    Range("AL42").Select
    ActiveCell.FormulaR1C1 = "=+'COP8'!R[4]C[-31]"
    Range("AL43").Select
    Sheets("LABOR").Select
    Range("AK6:AK16,AK17").Select
    Range("AK17").Activate
    Selection.ClearContents
    Range("AK21").Select
    Selection.ClearContents
    Range("AK21,AK19,AK6:AK17,AK4").Select
    Range("AK4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("AK22").Select
    ActiveCell.FormulaR1C1 = "=+'COP8'!R[8]C[-25]"
    Range("AK23").Select
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
Sub Labor9_Pending()
Attribute Labor9_Pending.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor9_Pending Macro
'

'
    Range("AM42").Select
    ActiveCell.FormulaR1C1 = "=+'COP9'!R[4]C[-32]"
    Range("AM43").Select
    Sheets("LABOR").Select
    Range("AL6:AL17").Select
    Selection.ClearContents
    Range("AL21").Select
    Selection.ClearContents
    Range("AL21,AL19,AL6:AL17,AL4").Select
    Range("AL4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("AL22").Select
    ActiveCell.FormulaR1C1 = "=+'COP9'!R[8]C[-26]"
    Range("AL23").Select
    ActiveWindow.ScrollWorkbookTabs Sheets:=-1
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
Sub Labor10_Pending()
Attribute Labor10_Pending.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor10_Pending Macro
'

'
    Range("AN42").Select
    ActiveCell.FormulaR1C1 = "=+'COP10'!R[4]C[-33]"
    Range("AN43").Select
    Sheets("LABOR").Select
    Range("AM6:AM16").Select
    Selection.ClearContents
    Range("AM17").Select
    Selection.ClearContents
    Range("AM21").Select
    Selection.ClearContents
    Range("AM22").Select
    ActiveCell.FormulaR1C1 = "=+'COP10'!R[8]C[-27]"
    Range("AM21,AM19,AM6:AM17,AM4").Select
    Range("AM4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("AM22").Select
    ActiveWindow.ScrollWorkbookTabs Sheets:=-1
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
    ActiveWorkbook.Save
End Sub
Sub Labor1_Rejected()
Attribute Labor1_Rejected.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor1_Rejected Macro
'

'
    Range("AE42").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[16]C[-24]"
    Range("AE43").Select
    Sheets("LABOR").Select
    Range("AD3").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[1]C[-18]"
    Range("AD4").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[1]C[-18]"
    Range("AD6:AD17").Select
    Selection.ClearContents
    Range("AD21").Select
    Selection.ClearContents
    Range("AD19").Select
    Selection.ClearContents
    Range("AD22").Select
    ActiveCell.FormulaR1C1 = "=+'COP1'!R[8]C[-18]"
    Range("AD21,AD19,AD6:AD17,AD4").Select
    Range("AD4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent2
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 255
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent2
        .TintAndShade = 0.399975585192419
        .PatternTintAndShade = 0
    End With
    Range("AD20").Select
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
End Sub
Sub Labor2_Rejected()
Attribute Labor2_Rejected.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Labor2_Rejected Macro
'

'
    Range("AF42").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[16]C[-25]"
    Range("AF43").Select
    Sheets("LABOR").Select
    Range("AE3").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[1]C[-19]"
    Range("AE4").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[1]C[-19]"
    Range("AE6:AE17").Select
    Selection.ClearContents
    Range("AE19:AE21").Select
    Selection.ClearContents
    Range("AE22").Select
    ActiveCell.FormulaR1C1 = "=+'COP2'!R[8]C[-19]"
    Range("AE21,AE19,AE6:AE17,AE4").Select
    Range("AE4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent2
        .TintAndShade = 0.399975585192419
        .PatternTintAndShade = 0
    End With
    Range("AE24").Select
    Sheets("JOB SUMMARY").Select
    Range("AG6").Select
    ActiveWorkbook.Save
    Application.Goto Reference:="Labor2_Rejected"
    ActiveWorkbook.Save
    Application.Goto Reference:="COP2_Rejected"
    ActiveWorkbook.Save
    ActiveWindow.SmallScroll Down:=8
    Range("AC50").Select
    ActiveWorkbook.Save
    ActiveSheet.Shapes.Range(Array("Flowchart: Alternate Process 30")).Select
    Selection.OnAction = "COP2_Rejected"
    ActiveWorkbook.Save
    Range("AC49").Select
End Sub
