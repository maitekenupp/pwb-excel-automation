Attribute VB_Name = "Button_Pending_COP"
Public Sub myWorking2(mySheetName As String, headerNumber1 As String, headerNumber2 As String, fillColor As Long)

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
    Set findResult = wsJob.Rows(7).Find(What:=CLng(headerNumber1), LookAt:=xlWhole)
    If findResult Is Nothing Then
        MsgBox "Header " & headerNumber1 & " not found in JOB SUMMARY"
        Exit Sub
    End If
    colJob = findResult.Column
    
        ' ===== COLOR JOB SUMMARY COLUMN =====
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
    
    ' ===== FIND COLUMN IN LABOR (row 3) =====
    Set findResult = wsLabor.Rows(3).Find(What:=CLng(headerNumber2), LookAt:=xlWhole)
    If findResult Is Nothing Then
        MsgBox "Header " & headerNumber2 & " not found in LABOR"
        Exit Sub
    End If
    colLabor = findResult.Column
    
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
    
    ' ===== JOB SUMMARY =====
    wsJob.Cells(7, colJob).Formula = "='" & mySheetName & "'!L4"
    wsJob.Cells(8, colJob).Formula = "='" & mySheetName & "'!L5"
    
    wsJob.Range(wsJob.Cells(11, colJob), wsJob.Cells(32, colJob)).ClearContents
    wsJob.Cells(34, colJob).ClearContents
    wsJob.Cells(36, colJob).ClearContents
    wsJob.Cells(36, colJob).ClearContents
    wsJob.Cells(38, colJob).ClearContents
    wsJob.Cells(39, colJob).ClearContents
    wsJob.Cells(40, colJob).ClearContents
    wsJob.Cells(44, colJob).ClearContents
    
    ' Highlight section (yellow)
        
    wsJob.Cells(44, colJob).Formula = "='" & mySheetName & "'!G46"
    wsJob.Cells(39, colJob).Formula = "='" & mySheetName & "'!G43"
    
    ' ===== LABOR =====
    wsLabor.Cells(3, colLabor).Formula = "='" & mySheetName & "'!L4"
    wsLabor.Cells(4, colLabor).Formula = "='" & mySheetName & "'!L5"
    
    wsLabor.Range(wsLabor.Cells(7, colLabor), wsLabor.Cells(18, colLabor)).ClearContents
    
    wsLabor.Cells(20, colLabor).Formula = "='" & mySheetName & "'!L26"
    wsLabor.Cells(21, colLabor).Formula = "='" & mySheetName & "'!L27"
    wsLabor.Cells(22, colLabor).Formula = "='" & mySheetName & "'!L28"
    wsLabor.Cells(24, colLabor).Formula = "='" & mySheetName & "'!L31"
    wsLabor.Cells(25, colLabor).Formula = "='" & mySheetName & "'!L32"
    wsLabor.Cells(26, colLabor).Formula = "='" & mySheetName & "'!L33"
    wsLabor.Cells(28, colLabor).Formula = "='" & mySheetName & "'!L36"
    
      

    Application.Calculate
    originalSheet.Activate
    Application.ScreenUpdating = True

End Sub
