Attribute VB_Name = "Create_New_COP"
Sub CreateNewCOP()

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim wsTemplate As Worksheet
    Dim wsNewCOP As Worksheet
    Dim ws As Worksheet
    Dim wsJob As Worksheet
    Dim wsLabor As Worksheet

    Dim lastCOPNumber As Long
    Dim newCOPName As String
    Dim COPPrefix As String
    Dim tempNumber As Long

    Dim colJob As Long
    Dim colLabor As Long
    Dim colName As String

    Dim rngHeader As Range

    Dim jobStartRow As Long
    Dim laborStartRow As Long
    Dim copStartRow As Long
    Dim totalRows As Long
    Dim r As Long

    Dim lastRowJob As Long
    Dim lastRowLabor As Long

    COPPrefix = "COP"

    Set wsTemplate = ThisWorkbook.Sheets("COP_Template")
    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")

    ' =========================
    ' FIND LAST COP NUMBER
    ' =========================
    lastCOPNumber = 0

    For Each ws In ThisWorkbook.Sheets

        If ws.Name Like COPPrefix & "*" Then

            tempNumber = Val(Mid(ws.Name, Len(COPPrefix) + 1))

            If tempNumber > lastCOPNumber Then
                lastCOPNumber = tempNumber
            End If

        End If

    Next ws

    ' =========================
    ' NEW COP NAME
    ' =========================
    newCOPName = COPPrefix & (lastCOPNumber + 1)
    colName = lastCOPNumber + 1

    ' =========================
    ' COPY TEMPLATE SHEET
    ' =========================
    wsTemplate.Visible = xlSheetVisible

    wsTemplate.Copy After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)

    Set wsNewCOP = ActiveSheet
    wsNewCOP.Name = newCOPName

    wsTemplate.Visible = xlSheetHidden

    ' =========================
    ' FIND TOTAL COLUMNS
    ' =========================

    ' Job Summary
    Set rngHeader = wsJob.Rows(7).Find(What:="TOTAL", LookIn:=xlValues, LookAt:=xlWhole)

    If rngHeader Is Nothing Then
        MsgBox "'TOTAL' column not found in Job Summary!"
        GoTo ClearExit
    End If

    colJob = rngHeader.Column - 1

    ' Labor
    Set rngHeader = wsLabor.Rows(3).Find(What:="TOTAL", LookIn:=xlValues, LookAt:=xlWhole)

    If rngHeader Is Nothing Then
        MsgBox "'TOTAL' column not found in Labor!"
        GoTo ClearExit
    End If

    colLabor = rngHeader.Column - 1

    ' =========================
    ' PARTIAL INSERTS
    ' =========================

    lastRowJob = 48
    lastRowLabor = 45

    ' -------------------------
    ' JOB SUMMARY
    ' Rows 1:6 untouched
    ' -------------------------
    wsJob.Range( _
        wsJob.Cells(7, colJob), _
        wsJob.Cells(lastRowJob, colJob) _
    ).Insert Shift:=xlToRight

    wsJob.Range( _
        wsJob.Cells(7, colJob - 1), _
        wsJob.Cells(lastRowJob, colJob - 1) _
    ).Copy

    wsJob.Cells(7, colJob).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    If colName <> "" Then
        wsJob.Cells(7, colJob).Value = colName
    End If

    ' -------------------------
    ' LABOR
    ' Rows 1:2 untouched
    ' -------------------------
    wsLabor.Range( _
        wsLabor.Cells(3, colLabor), _
        wsLabor.Cells(lastRowLabor, colLabor) _
    ).Insert Shift:=xlToRight

    wsLabor.Range( _
        wsLabor.Cells(3, colLabor - 1), _
        wsLabor.Cells(lastRowLabor, colLabor - 1) _
    ).Copy

    wsLabor.Cells(3, colLabor).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    If colName <> "" Then
        wsLabor.Cells(3, colLabor).Value = colName
    End If

    ' =========================
    ' JOB SUMMARY FORMULAS
    ' =========================

    ' COP name
    wsJob.Cells(8, colJob).Formula = "='" & newCOPName & "'!L5"

    ' Rows 11:32
    jobStartRow = 11
    copStartRow = 14
    totalRows = 22

    For r = jobStartRow To jobStartRow + totalRows - 1

        wsJob.Cells(r, colJob).Formula = _
            "='" & newCOPName & "'!G" & _
            (copStartRow + (r - jobStartRow))

    Next r

    ' Rows 34:36
    jobStartRow = 34
    copStartRow = 38
    totalRows = 3

    For r = jobStartRow To jobStartRow + totalRows - 1

        wsJob.Cells(r, colJob).Formula = _
            "='" & newCOPName & "'!G" & _
            (copStartRow + (r - jobStartRow))

    Next r

    ' Rows 38:40
    jobStartRow = 38
    copStartRow = 42
    totalRows = 3

    For r = jobStartRow To jobStartRow + totalRows - 1

        wsJob.Cells(r, colJob).Formula = _
            "='" & newCOPName & "'!G" & _
            (copStartRow + (r - jobStartRow))

    Next r

    ' =========================
    ' LABOR FORMULAS
    ' =========================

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
            "='" & newCOPName & "'!L" & _
            (copStartRow + (r - laborStartRow))

    Next r

    wsLabor.Cells(34, colLabor).Formula = "=" & wsLabor.Cells(7, colLabor).Address(False, False)

    wsLabor.Cells(35, colLabor).Formula = _
        "=SUM(" & wsLabor.Cells(8, colLabor).Address(False, False) & "," & _
        wsLabor.Cells(9, colLabor).Address(False, False) & ")"

    wsLabor.Cells(36, colLabor).Formula = _
        "=SUM(" & wsLabor.Cells(10, colLabor).Address(False, False) & ":" & _
        wsLabor.Cells(17, colLabor).Address(False, False) & ")"

    wsLabor.Cells(45, colLabor).Formula = _
        "=SUM(" & wsLabor.Cells(34, colLabor).Address(False, False) & ":" & _
        wsLabor.Cells(44, colLabor).Address(False, False) & ")"

    ' =========================
    ' WRITE COP NUMBER
    ' =========================
    wsNewCOP.Range("L4").Value = lastCOPNumber + 1

    ' =========================
    ' RESET SELECTIONS
    ' =========================
    wsJob.Activate
    wsJob.Cells(7, colJob).Select

    wsLabor.Activate
    wsLabor.Cells(3, colLabor).Select

    ' Return to new COP sheet
    wsNewCOP.Activate
    wsNewCOP.Range("L5").Select

    MsgBox "New COP sheet created: " & newCOPName

    If colName <> "" Then
        Call myWorking4("COP" & colName, colName, colName, RGB(242, 242, 242))
    End If

ClearExit:
    Application.Calculate
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

End Sub
