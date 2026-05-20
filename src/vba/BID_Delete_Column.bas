Attribute VB_Name = "BID_Delete_Column"
Sub BIDDelCol()

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim wsJob As Worksheet
    Dim wsLabor As Worksheet

    Dim rngHeaderJob As Range
    Dim rngHeaderLabor As Range

    Dim colJob As Long
    Dim colLabor As Long

    Dim colToDeleteJob As Long
    Dim colToDeleteLabor As Long

    Dim colHeaderJob As String
    Dim colHeaderLabor As String

    Dim lastRowJob As Long
    Dim lastRowLabor As Long

    Dim response As VbMsgBoxResult

    ' =========================
    ' SET SHEETS
    ' =========================
    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")

    ' =========================
    ' FIND TRAVEL COLUMNS
    ' =========================
    Set rngHeaderJob = wsJob.Rows(8).Find("TRAVEL", LookIn:=xlValues, LookAt:=xlWhole)

    If rngHeaderJob Is Nothing Then
        MsgBox "'TRAVEL' not found in Job Summary.", vbCritical
        GoTo SafeExit
    End If

    colJob = rngHeaderJob.Column

    Set rngHeaderLabor = wsLabor.Rows(4).Find("TRAVEL", LookIn:=xlValues, LookAt:=xlWhole)

    If rngHeaderLabor Is Nothing Then
        MsgBox "'TRAVEL' not found in Labor.", vbCritical
        GoTo SafeExit
    End If

    colLabor = rngHeaderLabor.Column

    ' =========================
    ' DETERMINE COLUMN TO DELETE
    ' =========================
    colToDeleteJob = colJob - 1
    colToDeleteLabor = colLabor - 1

    ' Prevent deleting protected starting column
    If wsJob.Columns(colToDeleteJob).Address(False, False) = "H:H" Then
        MsgBox "Column H cannot be deleted.", vbCritical
        GoTo SafeExit
    End If

    ' =========================
    ' READ HEADERS BEFORE DELETE
    ' =========================
    colHeaderJob = wsJob.Cells(8, colToDeleteJob).Value
    If Trim(colHeaderJob) = "" Then colHeaderJob = "(empty)"

    colHeaderLabor = wsLabor.Cells(4, colToDeleteLabor).Value
    If Trim(colHeaderLabor) = "" Then colHeaderLabor = "(empty)"

    ' =========================
    ' CONFIRMATION MESSAGE
    ' =========================
    response = MsgBox( _
        "Delete the following columns?" & vbCrLf & vbCrLf & _
        "Job Summary: '" & colHeaderJob & "'" & vbCrLf & _
        "Labor: '" & colHeaderLabor & "'" & vbCrLf & vbCrLf & _
        "Only TRAVEL and LEAD ADMIN will shift left." & vbCrLf & _
        "All formatting will be preserved.", _
        vbYesNo + vbExclamation, _
        "Confirm Delete")

    If response <> vbYes Then GoTo SafeExit

    ' =========================
    ' LAST USED ROWS
    ' =========================
    lastRowJob = wsJob.Cells(wsJob.Rows.Count, colToDeleteJob).End(xlUp).Row
    lastRowLabor = wsLabor.Cells(wsLabor.Rows.Count, colToDeleteLabor).End(xlUp).Row

    ' =========================================================
    ' JOB SUMMARY
    ' =========================================================

    ' Move TRAVEL into deleted column
    wsJob.Range( _
        wsJob.Cells(8, colToDeleteJob + 1), _
        wsJob.Cells(lastRowJob, colToDeleteJob + 1) _
    ).Copy Destination:= _
    wsJob.Cells(8, colToDeleteJob)

    ' Move LEAD ADMIN into TRAVEL
    wsJob.Range( _
        wsJob.Cells(8, colToDeleteJob + 2), _
        wsJob.Cells(lastRowJob, colToDeleteJob + 2) _
    ).Copy Destination:= _
    wsJob.Cells(8, colToDeleteJob + 1)

    ' Clear old LEAD ADMIN contents only
    wsJob.Range( _
        wsJob.Cells(8, colToDeleteJob + 2), _
        wsJob.Cells(lastRowJob, colToDeleteJob + 2) _
    ).ClearContents

    ' =========================================================
    ' LABOR
    ' =========================================================

    ' Move TRAVEL into deleted column
    wsLabor.Range( _
        wsLabor.Cells(4, colToDeleteLabor + 1), _
        wsLabor.Cells(lastRowLabor, colToDeleteLabor + 1) _
    ).Copy Destination:= _
    wsLabor.Cells(4, colToDeleteLabor)

    ' Move LEAD ADMIN into TRAVEL
    wsLabor.Range( _
        wsLabor.Cells(4, colToDeleteLabor + 2), _
        wsLabor.Cells(lastRowLabor, colToDeleteLabor + 2) _
    ).Copy Destination:= _
    wsLabor.Cells(4, colToDeleteLabor + 1)

    ' Clear old LEAD ADMIN contents only
    wsLabor.Range( _
        wsLabor.Cells(4, colToDeleteLabor + 2), _
        wsLabor.Cells(lastRowLabor, colToDeleteLabor + 2) _
    ).ClearContents

    Application.CutCopyMode = False

    MsgBox "Columns updated successfully!"

    ' =========================
    ' SELECT NEW HEADER CELLS
    ' =========================
    wsLabor.Activate
    wsLabor.Cells(4, colLabor - 1).Select

    wsJob.Activate
    wsJob.Cells(8, colJob - 1).Select

    Application.Calculate

SafeExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

End Sub

