Attribute VB_Name = "ALT_Delete_Columns"
Sub ALTDelCol()

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim wsJob As Worksheet, wsLabor As Worksheet
    Dim rngHeaderJob As Range, rngHeaderLabor As Range
    Dim colJob As Long, colLabor As Long
    Dim colToDeleteJob As Long, colToDeleteLabor As Long
    Dim colHeaderJob As String, colHeaderLabor As String
    Dim lastRowJob As Long, lastRowLabor As Long
    Dim response As VbMsgBoxResult
    Dim leadCell As Range
    Dim blockedCol As Long

    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")

    Set rngHeaderJob = wsJob.Rows(8).Find("AWARDED CONTRACT AMOUNT", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeaderJob Is Nothing Then
        MsgBox "'AWARDED CONTRACT AMOUNT' not found in Job Summary.", vbCritical
        GoTo SafeExit
    End If

    Set rngHeaderLabor = wsLabor.Rows(4).Find("AWARDED TOTAL LABOR HOURS", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeaderLabor Is Nothing Then
        MsgBox "'AWARDED TOTAL LABOR HOURS' not found in Labor.", vbCritical
        GoTo SafeExit
    End If

    colJob = rngHeaderJob.Column - 1
    colLabor = rngHeaderLabor.Column - 1

    colToDeleteJob = colJob - 1
    colToDeleteLabor = colLabor - 1

    Set leadCell = wsJob.Rows(8).Find(What:="LEAD ADMIN", LookIn:=xlValues, LookAt:=xlWhole)

    If leadCell Is Nothing Then
        MsgBox "Header 'LEAD ADMIN' not found on Job Summary row 8.", vbCritical, "Action blocked"
        GoTo SafeExit
    End If

    blockedCol = leadCell.Column + 2

    If colToDeleteJob = blockedCol Then
        MsgBox "Blocked: cannot delete the 2nd column after 'LEAD ADMIN' (" & _
               Split(wsJob.Cells(1, blockedCol).Address(False, False), "1")(0) & ").", _
               vbCritical, "Action blocked"
        GoTo SafeExit
    End If

    colHeaderJob = wsJob.Cells(8, colToDeleteJob).Value
    If Trim(colHeaderJob) = "" Then colHeaderJob = "(empty)"

    colHeaderLabor = wsLabor.Cells(4, colToDeleteLabor).Value
    If Trim(colHeaderLabor) = "" Then colHeaderLabor = "(empty)"

    response = MsgBox( _
        "Delete the following columns?" & vbCrLf & vbCrLf & _
        "Job Summary: '" & colHeaderJob & "'" & vbCrLf & _
        "Labor: '" & colHeaderLabor & "'" & vbCrLf & vbCrLf & _
        "Job Summary rows 1 to 6 will remain untouched." & vbCrLf & _
        "Labor rows 1 to 2 will remain untouched.", _
        vbYesNo + vbExclamation, _
        "Confirm Delete")

    If response <> vbYes Then GoTo SafeExit

    lastRowJob = Application.Max(50, wsJob.Cells(wsJob.Rows.Count, colToDeleteJob).End(xlUp).Row)
    lastRowLabor = wsLabor.Cells(wsLabor.Rows.Count, colToDeleteLabor).End(xlUp).Row

    ' Job Summary: rows 1 to 6 untouched, shift left from row 7 down
    wsJob.Range( _
        wsJob.Cells(7, colToDeleteJob), _
        wsJob.Cells(lastRowJob, colToDeleteJob) _
    ).Delete Shift:=xlToLeft

    ' Labor: rows 1 to 2 untouched, shift left from row 3 down
    wsLabor.Range( _
        wsLabor.Cells(3, colToDeleteLabor), _
        wsLabor.Cells(lastRowLabor, colToDeleteLabor) _
    ).Delete Shift:=xlToLeft

    MsgBox "Columns deleted from both sheets!"

    wsLabor.Activate
    wsLabor.Cells(4, colLabor - 2).Select

    wsJob.Activate
    wsJob.Cells(8, colJob - 2).Select

    Application.Calculate

SafeExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

End Sub

