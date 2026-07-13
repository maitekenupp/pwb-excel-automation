Attribute VB_Name = "Delete_COP"
Option Explicit

Public Sub DeleteCOP()

    On Error GoTo CleanFail
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim originalSheet As Worksheet
    Set originalSheet = ThisWorkbook.Sheets("Job Summary")

    Dim wsJob As Worksheet, wsLabor As Worksheet
    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")

    Dim awardedCell As Range, awardedLaborCell As Range
    Dim blockedColJob As Long, blockedColLabor As Long

    Set awardedCell = wsJob.Rows(8).Find(What:="AWARDED CONTRACT AMOUNT", LookIn:=xlValues, LookAt:=xlPart)
    If awardedCell Is Nothing Then
        MsgBox "Header 'AWARDED CONTRACT AMOUNT' not found on Job Summary row 8.", vbCritical
        GoTo CleanExit
    End If
    blockedColJob = awardedCell.Column + 2

    Set awardedLaborCell = wsLabor.Rows(4).Find(What:="AWARDED TOTAL LABOR HOURS", LookIn:=xlValues, LookAt:=xlPart)
    If Not awardedLaborCell Is Nothing Then
        blockedColLabor = awardedLaborCell.Column + 2
    Else
        blockedColLabor = 0
    End If

    Dim copNumber As String, copName As String
    copNumber = InputBox("Enter COP number to delete:")
    If copNumber = "" Then GoTo CleanExit

    copName = "COP" & copNumber

    If MsgBox("Delete " & copName & "?", vbYesNo + vbQuestion, "Confirm Delete") = vbNo Then GoTo CleanExit

    ' ===== DELETE COLUMN IN JOB SUMMARY =====
    Dim foundJob As Range
    Set foundJob = wsJob.Rows(7).Find(What:=copNumber, LookIn:=xlValues, LookAt:=xlWhole)

    If Not foundJob Is Nothing Then
        If foundJob.Column = blockedColJob Then
            MsgBox "Blocked: you cannot delete COP1' (column " & _
                   Split(wsJob.Cells(1, blockedColJob).Address(False, False), "1")(0) & ").", _
                   vbCritical, "Action blocked"
            GoTo CleanExit
        End If

        ' Rows 1:6 untouched
        wsJob.Range( _
            wsJob.Cells(7, foundJob.Column), _
            wsJob.Cells(50, foundJob.Column) _
        ).Delete Shift:=xlToLeft
    End If

    ' ===== DELETE COLUMN IN LABOR =====
    Dim foundLabor As Range
    Set foundLabor = wsLabor.Rows(3).Find(What:=copNumber, LookIn:=xlValues, LookAt:=xlWhole)

    If Not foundLabor Is Nothing Then
        If blockedColLabor > 0 And foundLabor.Column = blockedColLabor Then
            MsgBox "Blocked: you cannot delete the 2nd column after 'AWARDED TOTAL LABOR HOURS'.", _
                   vbCritical, "Action blocked"
            GoTo CleanExit
        End If

        ' Rows 1:2 untouched
        wsLabor.Range( _
            wsLabor.Cells(3, foundLabor.Column), _
            wsLabor.Cells(45, foundLabor.Column) _
        ).Delete Shift:=xlToLeft
    End If

    ' ===== DELETE COP SHEET =====
    On Error Resume Next
    originalSheet.Activate
    ThisWorkbook.Sheets(copName).Delete
    On Error GoTo CleanFail

    MsgBox copName & " deleted successfully!", vbInformation

CleanExit:
    Application.Calculate
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    Resume CleanExit

End Sub
