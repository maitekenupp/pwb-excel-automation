Attribute VB_Name = "Rejected"
Sub myWorking3(mySheetName, myRange, myRange2)
'
    Call unprotect
    
    ThisWorkbook.Sheets("JOB SUMMARY").Activate
   
'
     Range(myRange & "8").Formula = "='" & mySheetName & "'!L5"
     
    
    Range(myRange & "10:" & myRange & "31," & myRange & "33:" & myRange & "35," & myRange & "37:" & myRange & "39," & myRange & "41").Select
    Range(myRange & "41").Activate
    Selection.ClearContents
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent2
        .TintAndShade = 0.599993896298105
        .PatternTintAndShade = 0
    End With
    Range(myRange & "42").Select
    With Selection.Font
        .Color = -16776961
        .TintAndShade = 0
    End With
    
    Range(myRange & "42").Formula = "='" & mySheetName & "'!G58"

    Range(myRange & "8").Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent2
        .TintAndShade = 0.599993896298105
        .PatternTintAndShade = 0
    End With

    Sheets("LABOR").Select
    Range(myRange2 & "3").Formula = "='" & mySheetName & "'!L4"
     Range(myRange2 & "4").Formula = "='" & mySheetName & "'!L5"

    Range(myRange2 & "6:" & myRange2 & "17").Select
    Selection.ClearContents
    Range(myRange2 & "21").Select
    Selection.ClearContents
    Range(myRange2 & "19").Select
    Selection.ClearContents
    Range(myRange2 & "22").Formula = "='" & mySheetName & "'!L30"
    Range(myRange2 & "21," & myRange2 & "19," & myRange2 & "6:" & myRange2 & "17," & myRange2 & "4").Select
    Range(myRange2 & "4").Activate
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
    Range(myRange & "6").Select
    
    Call protect
End Sub
