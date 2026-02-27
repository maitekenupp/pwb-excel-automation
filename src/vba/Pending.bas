Attribute VB_Name = "Pending"
Sub myWorking2(mySheetName, myRange, myRange2)
'
    Call unprotect
    
    ThisWorkbook.Sheets("JOB SUMMARY").Activate
  
    Range(myRange & "8").Formula = "='" & mySheetName & "'!L5"
    
    Range(myRange & "10:" & myRange & "31").Select
    Selection.ClearContents
    Range(myRange & "33").Select
    Selection.ClearContents
    Range(myRange & "35").Select
    Selection.ClearContents
    Range(myRange & "37").Select
    Selection.ClearContents
    Range(myRange & "39").Select
    Selection.ClearContents
    Range(myRange & "41").Select
    Selection.ClearContents
    
    Range(myRange & "41," & myRange & "37:" & myRange & "39," & myRange & "33:" & myRange & "35," & myRange & "10:" & myRange & "31," & myRange & "8").Select
    Range(myRange & "8").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    
    Range(myRange & "42").Formula = "='" & mySheetName & "'!G46"
    Range(myRange & "38").Formula = "='" & mySheetName & "'!G43"
    
    
    Sheets("LABOR").Select
    Range(myRange2 & "3").Formula = "='" & mySheetName & "'!L4"
    Range(myRange2 & "4").Formula = "='" & mySheetName & "'!L5"

    Range(myRange2 & "6:" & myRange2 & "17").Select
    Selection.ClearContents
    
    Range(myRange2 & "19").Formula = "='" & mySheetName & "'!L31"
    
    Range(myRange2 & "21").Select
    Selection.ClearContents
    
    Range(myRange2 & "22").Formula = "='" & mySheetName & "'!L30"
    
    Range(myRange2 & "21," & myRange2 & "19," & myRange2 & "6:" & myRange2 & "17," & myRange2 & "4").Select
    Range(myRange2 & "4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("AE20").Select
    Sheets("JOB SUMMARY").Select
    Range(myRange & "6").Select
    
    Call protect
End Sub
