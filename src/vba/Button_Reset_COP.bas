Attribute VB_Name = "Button_Reset_COP"
Public Sub myWorking4(mySheetName As String, headerNumberJS As String, headerNumberLabor As String, fillColor As Long)

    Application.ScreenUpdating = False
       
    Dim originalSheet As Worksheet
    Set originalSheet = ActiveSheet
    
    Dim wsJob As Worksheet
    Dim wsLabor As Worksheet
    Dim colJob As Long
    Dim colLabor As Long
    Dim findResult As Range
    

    Set wsJob = ThisWorkbook.Sheets("JOB SUMMARY")
    Set wsLabor = ThisWorkbook.Sheets("LABOR")
    
    ' ===== FIND COLUMN IN JOB SUMMARY (row 7) =====
    Set findResult = wsJob.Rows(7).Find(What:=Trim(CStr(headerNumberJS)), LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If findResult Is Nothing Then
        MsgBox "Header [" & headerNumberJS & "] not found in JOB SUMMARY"
        Exit Sub
    Else
        colJob = findResult.Column
    End If
    
    ' ===== FIND COLUMN IN LABOR (row 3) =====
    Set findResult = wsLabor.Rows(3).Find(What:=Trim(CStr(headerNumberLabor)), LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If findResult Is Nothing Then
        MsgBox "Header [" & headerNumberLabor & "] not found in LABOR"
        Exit Sub
    Else
        colLabor = findResult.Column
    End If
    
    ' ===== COLOR JOB SUMMARY =====
    Dim rngColor As Range
    
    Set rngColor = Union( _
        wsJob.Cells(8, colJob), _
        wsJob.Range(wsJob.Cells(11, colJob), wsJob.Cells(32, colJob)), _
        wsJob.Range(wsJob.Cells(34, colJob), wsJob.Cells(36, colJob)), _
        wsJob.Range(wsJob.Cells(38, colJob), wsJob.Cells(40, colJob)), _
        wsJob.Cells(44, colJob) _
    )
    
    With rngColor.Interior
        .Pattern = xlSolid
        .Color = fillColor
    End With
    
    ' ===== COLOR LABOR COLUMN =====
        
    Set rngColor = Union( _
        wsLabor.Cells(4, colLabor), _
        wsLabor.Range(wsLabor.Cells(7, colLabor), wsLabor.Cells(18, colLabor)), _
        wsLabor.Range(wsLabor.Cells(20, colLabor), wsLabor.Cells(22, colLabor)), _
        wsLabor.Range(wsLabor.Cells(24, colLabor), wsLabor.Cells(26, colLabor)), _
        wsLabor.Cells(28, colLabor), _
        wsLabor.Range(wsLabor.Cells(34, colLabor), wsLabor.Cells(36, colLabor)), _
        wsLabor.Cells(45, colLabor) _
    )
    
    With rngColor.Interior
        .Pattern = xlSolid
        .Color = fillColor
    End With
    
    ' ===== JOB SUMMARY FORMULAS =====
    wsJob.Cells(7, colJob).Formula = "='" & mySheetName & "'!L4"
    wsJob.Cells(8, colJob).Formula = "='" & mySheetName & "'!L5"
    
    wsJob.Cells(11, colJob).Formula = "='" & mySheetName & "'!G14"
    wsJob.Range(wsJob.Cells(11, colJob), wsJob.Cells(32, colJob)).FillDown
    
    wsJob.Cells(34, colJob).Formula = "='" & mySheetName & "'!G38"
    wsJob.Cells(35, colJob).Formula = "='" & mySheetName & "'!G39"
    wsJob.Cells(36, colJob).Formula = "='" & mySheetName & "'!G40"
    
    wsJob.Cells(38, colJob).Formula = "='" & mySheetName & "'!G42"
    wsJob.Cells(39, colJob).Formula = "='" & mySheetName & "'!G43"
    wsJob.Cells(40, colJob).Formula = "='" & mySheetName & "'!G44"
    
    wsJob.Cells(44, colJob).Formula = "='" & mySheetName & "'!G46"
    wsJob.Cells(45, colJob).ClearContents
    
    ' ===== LABOR =====
    wsLabor.Cells(3, colLabor).Formula = "='" & mySheetName & "'!L4"
    wsLabor.Cells(4, colLabor).Formula = "='" & mySheetName & "'!L5"
    
    wsLabor.Cells(7, colLabor).Formula = "='" & mySheetName & "'!L14"
    wsLabor.Range(wsLabor.Cells(7, colLabor), wsLabor.Cells(17, colLabor)).FillDown
    
    wsLabor.Cells(18, colLabor).Formula = "='" & mySheetName & "'!L25"
    wsLabor.Cells(20, colLabor).Formula = "='" & mySheetName & "'!L26"
    wsLabor.Cells(21, colLabor).Formula = "='" & mySheetName & "'!L27"
    wsLabor.Cells(22, colLabor).Formula = "='" & mySheetName & "'!L28"
    wsLabor.Cells(24, colLabor).Formula = "='" & mySheetName & "'!L31"
    wsLabor.Cells(25, colLabor).Formula = "='" & mySheetName & "'!L32"
    wsLabor.Cells(26, colLabor).Formula = "='" & mySheetName & "'!L33"
    wsLabor.Cells(28, colLabor).Formula = "='" & mySheetName & "'!L36"
    
    wsLabor.Cells(29, colLabor).ClearContents


    Application.Calculate
    originalSheet.Activate
    Application.ScreenUpdating = True

End Sub

