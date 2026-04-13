Attribute VB_Name = "Create_New_COP"
Sub CreateNewCOP()
    Application.ScreenUpdating = False
    

    Dim wsTemplate As Worksheet, wsNewCOP As Worksheet
    Dim ws As Worksheet
    Dim lastCOPNumber As Long
    Dim newCOPName As String
    Dim COPPrefix As String
    Dim tempNumber As Long
    Dim wsJob As Worksheet, wsLabor As Worksheet
    Dim colJob As Long, colLabor As Long
    Dim colName As String
    Dim rngHeader As Range
    
    
    COPPrefix = "COP"
    
    ' Set template sheet
    Set wsTemplate = ThisWorkbook.Sheets("COP_Template")
    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")
    
    
    ' Find the last COP number
    lastCOPNumber = 0
    For Each ws In ThisWorkbook.Sheets
        If ws.Name Like COPPrefix & "*" Then
            ' Extract number after COP
            tempNumber = Val(Mid(ws.Name, Len(COPPrefix) + 1))
            If tempNumber > lastCOPNumber Then lastCOPNumber = tempNumber
        End If
    Next ws
    
    ' New COP name
    newCOPName = COPPrefix & (lastCOPNumber + 1)
    colName = lastCOPNumber + 1
    
    ' Copy template sheet
    wsTemplate.Visible = xlSheetVisible ' temporarily unhide
    wsTemplate.Copy After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)
    Set wsNewCOP = ActiveSheet
    wsNewCOP.Name = newCOPName
    wsTemplate.Visible = xlSheetHidden
    
    ' --- Find the column number of TOTAL dynamically ---
    ' Job Summary
    Set rngHeader = wsJob.Rows(7).Find(What:="TOTAL", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeader Is Nothing Then
        MsgBox "'TOTAL' column not found in Job Summary!"
        GoTo ClearExit
    Else
        colJob = rngHeader.Column - 1
    End If
    
    ' Labor
    Set rngHeader = wsLabor.Rows(3).Find(What:="TOTAL", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeader Is Nothing Then
        MsgBox "'TOTAL' column not found in Labor!"
        GoTo ClearExit
    Else
        colLabor = rngHeader.Column - 1
    End If
    
    
    
    ' Insert columns
    wsJob.Columns(colJob).Insert Shift:=xlToRight
    If colName <> "" Then wsJob.Cells(7, colJob).Value = colName ' optional header in row 7
    ' Copy format from the column on the left of the inserted column
    wsJob.Columns(colJob - 1).Copy
    wsJob.Columns(colJob).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    
    Dim jobStartRow As Long
    Dim copStartRow As Long
    Dim totalRows As Long
    Dim r As Long
    
    ' Copy COP L5 to Job Summary row 8
    wsJob.Cells(8, colJob).Formula = "='" & newCOPName & "'!L5"
    
    
    jobStartRow = 11
    copStartRow = 14
    totalRows = 22

    For r = jobStartRow To jobStartRow + totalRows - 1
        wsJob.Cells(r, colJob).Formula = _
            "='" & newCOPName & "'!G" & (copStartRow + (r - jobStartRow))
    Next r
    
    jobStartRow = 34
    copStartRow = 38
    totalRows = 3

    For r = jobStartRow To jobStartRow + totalRows - 1
        wsJob.Cells(r, colJob).Formula = _
            "='" & newCOPName & "'!G" & (copStartRow + (r - jobStartRow))
    Next r
    
    jobStartRow = 38
    copStartRow = 42
    totalRows = 3

    For r = jobStartRow To jobStartRow + totalRows - 1
        wsJob.Cells(r, colJob).Formula = _
            "='" & newCOPName & "'!G" & (copStartRow + (r - jobStartRow))
    Next r
    
    wsLabor.Columns(colLabor).Insert Shift:=xlToRight
    If colName <> "" Then wsLabor.Cells(3, colLabor).Value = colName ' optional header in row 3
    
    ' Copy format from the column on the right of the inserted column
    wsLabor.Columns(colLabor - 1).Copy
    wsLabor.Columns(colLabor).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    
    Dim laborStartRow As Long
    
    ' Copy COP L5 to Labor row 4
    wsLabor.Cells(4, colLabor).Formula = "='" & newCOPName & "'!L5"
    wsLabor.Cells(20, colLabor).Formula = "='" & newCOPName & "'!L26"
    wsLabor.Cells(21, colLabor).Formula = "='" & newCOPName & "'!L27"
    wsLabor.Cells(22, colLabor).Formula = "='" & newCOPName & "'!L28"
    wsLabor.Cells(24, colLabor).Formula = "='" & newCOPName & "'!L31"
    wsLabor.Cells(25, colLabor).Formula = "='" & newCOPName & "'!L32"
    wsLabor.Cells(26, colLabor).Formula = "='" & newCOPName & "'!L33"
    wsLabor.Cells(28, colLabor).Formula = "='" & newCOPName & "'!L36"
    
    laborStartRow = 7
    copStartRow = 14
    totalRows = 12
    
    For r = laborStartRow To laborStartRow + totalRows - 1
        wsLabor.Cells(r, colLabor).Formula = _
            "='" & newCOPName & "'!L" & (copStartRow + (r - laborStartRow))
    Next r
    
    ' Row 34 = same column row 7
    wsLabor.Cells(34, colLabor).Formula = "=" & wsLabor.Cells(7, colLabor).Address(False, False)
    
    ' Row 35 = sum row 8 and 9
    wsLabor.Cells(35, colLabor).Formula = _
        "=SUM(" & wsLabor.Cells(8, colLabor).Address(False, False) & "," & _
        wsLabor.Cells(9, colLabor).Address(False, False) & ")"
    
    ' Row 36 = sum row 10 to 17
    wsLabor.Cells(36, colLabor).Formula = _
        "=SUM(" & wsLabor.Cells(10, colLabor).Address(False, False) & ":" & _
        wsLabor.Cells(17, colLabor).Address(False, False) & ")"
        
    'Row 45
        wsLabor.Cells(45, colLabor).Formula = "=SUM(" & wsLabor.Cells(34, colLabor).Address(False, False) & ":" & wsLabor.Cells(44, colLabor).Address(False, False) & ")"
    
    ' --- Write new COP number into L4 ---
    wsNewCOP.Range("L4").Value = lastCOPNumber + 1
    
       
    ' Reset selection on the background sheets so entire columns aren't highlighted
    wsJob.Activate
    wsJob.Cells(7, colJob).Select
    
    wsLabor.Activate
    wsLabor.Cells(3, colLabor).Select
    
    
    
    ' Bring focus back to the new COP sheet
    wsNewCOP.Activate
    wsNewCOP.Range("L5").Select
    
    MsgBox "New COP sheet created: " & newCOPName
    
    If colName <> "" Then
    Call myWorking4("COP" & colName, colName, colName, RGB(242, 242, 242))
    End If
    
ClearExit:
    Application.Calculate
    Application.ScreenUpdating = True
    
End Sub
