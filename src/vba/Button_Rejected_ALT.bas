Attribute VB_Name = "Button_Rejected_ALT"
Public Sub ALTRejected(ByVal headerText As String, ByVal fillColor As Long)

    Dim wsJob As Worksheet, wsLabor As Worksheet
    Dim colJob As Long, colLabor As Long
    Dim rJob As Range, rLabor As Range
    Dim rngColor As Range
    
    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")
    
    headerText = Trim$(CStr(headerText))
    If headerText = "" Then Exit Sub
    
    ' ===== Find in Job Summary (headers on row 8) =====
    Set rJob = wsJob.Rows(8).Find(What:=headerText, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If rJob Is Nothing Then
        MsgBox "Header [" & headerText & "] not found in Job Summary (row 8)."
        Exit Sub
    End If
    colJob = rJob.Column
    
    ' ===== Find in Labor (headers on row 4) =====
    Set rLabor = wsLabor.Rows(4).Find(What:=headerText, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If rLabor Is Nothing Then
        MsgBox "Header [" & headerText & "] not found in Labor (row 4)."
        Exit Sub
    End If
    colLabor = rLabor.Column
    
    ' ===== COLOR JOB SUMMARY (adjust ranges if you want) =====
    Set rngColor = Union( _
        wsJob.Range(wsJob.Cells(11, colJob), wsJob.Cells(32, colJob)), _
        wsJob.Range(wsJob.Cells(34, colJob), wsJob.Cells(36, colJob)), _
        wsJob.Range(wsJob.Cells(38, colJob), wsJob.Cells(40, colJob)), _
        wsJob.Cells(44, colJob), _
        wsJob.Range(wsJob.Cells(47, colJob), wsJob.Cells(48, colJob)) _
    )
    
    With rngColor.Interior
        .Pattern = xlSolid
        .Color = fillColor
    End With
    
    ' ===== COLOR LABOR (adjust ranges if you want) =====
    Set rngColor = Union( _
        wsLabor.Range(wsLabor.Cells(7, colLabor), wsLabor.Cells(18, colLabor)), _
        wsLabor.Range(wsLabor.Cells(20, colLabor), wsLabor.Cells(22, colLabor)), _
        wsLabor.Range(wsLabor.Cells(24, colLabor), wsLabor.Cells(26, colLabor)), _
        wsLabor.Cells(28, colLabor), _
        wsLabor.Range(wsLabor.Cells(31, colLabor), wsLabor.Cells(32, colLabor)), _
        wsLabor.Range(wsLabor.Cells(34, colLabor), wsLabor.Cells(36, colLabor)), _
        wsLabor.Cells(45, colLabor) _
    )
    
    With rngColor.Interior
        .Pattern = xlSolid
        .Color = fillColor
    End With
      
    wsJob.Calculate
    wsLabor.Calculate
    Application.Calculate

End Sub

