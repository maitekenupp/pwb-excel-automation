Attribute VB_Name = "BID_Delete_Column"
Sub BIDDelCol()

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim wsJob As Worksheet, wsLabor As Worksheet
    Dim rngHeaderJob As Range, rngHeaderLabor As Range
    Dim colJob As Long, colLabor As Long
    Dim colToDeleteJob As Long, colToDeleteLabor As Long
    Dim colHeaderJob As String, colHeaderLabor As String
    Dim lastRowJob As Long, lastRowLabor As Long
    Dim response As VbMsgBoxResult

    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")

    Set rngHeaderJob = wsJob.Rows(8).Find("TRAVEL", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeaderJob Is Nothing Then
        MsgBox "'TRAVEL' not found in Job Summary.", vbCritical
        GoTo SafeExit
    End If

    Set rngHeaderLabor = wsLabor.Rows(4).Find("TRAVEL", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeaderLabor Is Nothing Then
        MsgBox "'TRAVEL' not found in Labor.", vbCritical
        GoTo SafeExit
    End If

    colJob = rngHeaderJob.Column
    colLabor = rngHeaderLabor.Column

    colToDeleteJob = colJob - 1
    colToDeleteLabor = colLabor - 1

    If wsJob.Columns(colToDeleteJob).Address(False, False) = "H:H" Then
        MsgBox "Column H cannot be deleted.", vbCritical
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
        "Labor rows 1 to 3 will remain untouched.", _
        vbYesNo + vbExclamation, _
        "Confirm Delete")

    If response <> vbYes Then GoTo SafeExit

    lastRowJob = 50
    lastRowLabor = wsLabor.Cells(wsLabor.Rows.Count, colToDeleteLabor).End(xlUp).Row

    ' Job Summary: delete from row 7 down
    wsJob.Range( _
        wsJob.Cells(7, colToDeleteJob), _
        wsJob.Cells(lastRowJob, colToDeleteJob) _
    ).Delete Shift:=xlToLeft

    ' Labor: delete from row 3 down
    wsLabor.Range( _
        wsLabor.Cells(3, colToDeleteLabor), _
        wsLabor.Cells(lastRowLabor, colToDeleteLabor) _
    ).Delete Shift:=xlToLeft

    MsgBox "Columns deleted successfully!"

    wsLabor.Activate
    wsLabor.Cells(4, colLabor - 1).Select

    wsJob.Activate
    wsJob.Cells(8, colJob - 1).Select

    Application.Calculate

SafeExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

End Sub

