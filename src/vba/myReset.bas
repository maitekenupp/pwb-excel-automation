Attribute VB_Name = "myReset"
Sub myWorking4(mySheetName, myRange, myRange2)
    Call unprotect

    ThisWorkbook.Sheets("JOB SUMMARY").Activate

     Range(myRange & "7").Formula = "='" & mySheetName & "'!L4"
     Range(myRange & "8").Formula = "='" & mySheetName & "'!L5"
     Range(myRange & "10").Formula = "='" & mySheetName & "'!G14"

    Range(myRange & "10").Select
    Selection.AutoFill Destination:=Range(myRange & "10:" & myRange & "31"), Type:=xlFillDefault
    Range(myRange & "10:" & myRange & "31").Select
    
    Range(myRange & "33").Formula = "='" & mySheetName & "'!G38"
    Range(myRange & "34").Formula = "='" & mySheetName & "'!G39"
    Range(myRange & "35").Formula = "='" & mySheetName & "'!G40"
    
    Range(myRange & "37").Formula = "='" & mySheetName & "'!G42"
    Range(myRange & "38").Formula = "='" & mySheetName & "'!G43"
    Range(myRange & "39").Formula = "='" & mySheetName & "'!G44"
    
    Range(myRange & "37").Select
    Selection.Copy
    Range(myRange & "38:" & myRange & "39").Select
    Selection.PasteSpecial Paste:=xlPasteFormulas, Operation:=xlNone, _
        SkipBlanks:=False, Transpose:=False
    
    Range(myRange & "41").Formula = "='" & mySheetName & "'!G46"

    Range(myRange & "42").Select
    Selection.ClearContents
    Range(myRange & "41," & myRange & "39," & myRange & "38," & myRange & "37," & myRange & "35," & myRange & "34," & myRange & "33," & myRange & "10:" & myRange & "31," & myRange & "8").Select
    Range(myRange & "8").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = -0.149998474074526
        .PatternTintAndShade = 0
    End With
    ActiveWindow.SmallScroll Down:=0
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = -4.99893185216834E-02
        .PatternTintAndShade = 0
    End With
    ActiveWindow.SmallScroll Down:=12
    Range(myRange & "42").Select
    
    Sheets("LABOR").Select
    Range(myRange2 & "22").Select
    Selection.ClearContents
    Range(myRange2 & "21," & myRange2 & "19," & myRange2 & "6:" & myRange2 & "17," & myRange2 & "4").Select
    Range(myRange2 & "4").Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = -4.99893185216834E-02
        .PatternTintAndShade = 0
    End With
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = -4.99893185216834E-02
        .PatternTintAndShade = 0
    End With
    Range(myRange2 & "3").Formula = "='" & mySheetName & "'!L4"
    Range(myRange2 & "4").Formula = "='" & mySheetName & "'!L5"
    Range(myRange2 & "6").Formula = "='" & mySheetName & "'!L14"

    Range(myRange2 & "6").Select
    Selection.AutoFill Destination:=Range(myRange2 & "6:" & myRange2 & "16"), Type:=xlFillDefault
    Range(myRange2 & "6:" & myRange2 & "16").Select
    
    Range(myRange2 & "17").Formula = "='" & mySheetName & "'!L26"
    Range(myRange2 & "19").Formula = "='" & mySheetName & "'!L31"
    Range(myRange2 & "21").Formula = "='" & mySheetName & "'!L30"
    Range(myRange2 & "22").Select
    Selection.ClearContents
    Sheets("JOB SUMMARY").Select
    Range(myRange & "6").Select
    

    
    Call protect
End Sub

