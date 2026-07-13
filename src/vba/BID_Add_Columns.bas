Attribute VB_Name = "BID_Add_Columns"
Sub BIDAddCol()

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim wsJob As Worksheet, wsLabor As Worksheet
    Dim rngHeader As Range
    Dim colJob As Long, colLabor As Long
    Dim colName As String
    Dim lastRowJob As Long, lastRowLabor As Long

    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")

    colName = InputBox("Enter the name of the new column (leave blank if not needed):", "New Column")

    If StrPtr(colName) = 0 Then GoTo ClearExit

    ' Find TRAVEL in Job Summary
    Set rngHeader = wsJob.Rows(8).Find(What:="TRAVEL", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeader Is Nothing Then
        MsgBox "'TRAVEL' column not found in Job Summary!"
        GoTo ClearExit
    End If
    colJob = rngHeader.Column

    ' Find TRAVEL in Labor
    Set rngHeader = wsLabor.Rows(4).Find(What:="TRAVEL", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeader Is Nothing Then
        MsgBox "'TRAVEL' column not found in Labor!"
        GoTo ClearExit
    End If
    colLabor = rngHeader.Column

    ' Keep enough rows included for formulas/formatting
    lastRowJob = 50
    lastRowLabor = 45

    ' =========================
    ' INSERT PARTIAL COLUMN ONLY
    ' =========================

    ' Job Summary: rows 1 to 6 untouched, shift from row 7 down
    wsJob.Range( _
        wsJob.Cells(7, colJob), _
        wsJob.Cells(lastRowJob, colJob) _
    ).Insert Shift:=xlToRight

    ' Copy format from previous column
    wsJob.Range( _
        wsJob.Cells(7, colJob - 1), _
        wsJob.Cells(lastRowJob, colJob - 1) _
    ).Copy

    wsJob.Cells(7, colJob).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    If colName <> "" Then wsJob.Cells(8, colJob).Value = colName

    ' Labor: rows 1 to 2 untouched, shift from row 3 down
    wsLabor.Range( _
        wsLabor.Cells(3, colLabor), _
        wsLabor.Cells(lastRowLabor, colLabor) _
    ).Insert Shift:=xlToRight

    ' Copy format from previous column
    wsLabor.Range( _
        wsLabor.Cells(3, colLabor - 1), _
        wsLabor.Cells(lastRowLabor, colLabor - 1) _
    ).Copy

    wsLabor.Cells(3, colLabor).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    If colName <> "" Then wsLabor.Cells(4, colLabor).Value = colName

    ' =========================
    ' JOB SUMMARY FORMULAS
    ' =========================
    With wsJob
        .Cells(32, colJob).Formula = "=(((SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(31, colJob).Address(False, False) & ")+(SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(31, colJob).Address(False, False) & ")*0.3))+" & .Cells(40, colJob).Address(False, False) & ")*0.0057)-((SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(31, colJob).Address(False, False) & "))*0.0035)"

        .Cells(34, colJob).Formula = "=SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(32, colJob).Address(False, False) & ")"
        .Cells(35, colJob).Formula = "=$M$4"
        .Cells(36, colJob).Formula = "=" & .Cells(34, colJob).Address(True, False) & "/(1-" & .Cells(35, colJob).Address(True, False) & ")"
        .Cells(38, colJob).Formula = "='" & wsLabor.Name & "'!" & wsLabor.Cells(22, colLabor).Address(False, False)
        .Cells(39, colJob).Formula = "=SUM(" & .Cells(40, colJob).Address(True, False) & "-" & .Cells(38, colJob).Address(True, False) & ")/" & .Cells(40, colJob).Address(True, False)
        .Cells(40, colJob).Formula = "='" & wsLabor.Name & "'!" & wsLabor.Cells(28, colLabor).Address(False, False)
        .Cells(44, colJob).Formula = "=" & .Cells(36, colJob).Address(False, False) & "+" & .Cells(40, colJob).Address(False, False)

        .Cells(48, colJob).Formula = _
            "=IF(COUNT(" & .Cells(47, colJob).Address(False, False) & _
            ")=1,(" & .Cells(44, colJob).Address(False, False) & "/" & .Cells(47, colJob).Address(False, False) & _
            "),"""")"
    End With

    ' =========================
    ' LABOR FORMULAS
    ' =========================
    With wsLabor
        .Cells(4, colLabor).Formula = _
            "=IF('" & wsJob.Name & "'!" & wsJob.Cells(8, colJob).Address(False, False) & _
            "=0,"""",'" & wsJob.Name & "'!" & wsJob.Cells(8, colJob).Address(False, False) & ")"

        .Cells(18, colLabor).Formula = "=SUM(" & .Cells(7, colLabor).Address(False, False) & ":" & .Cells(17, colLabor).Address(False, False) & ")"
        .Cells(20, colLabor).Formula = "=$G$2*SUM(" & .Cells(7, colLabor).Address(False, False) & ":" & .Cells(9, colLabor).Address(False, False) & ")"
        .Cells(21, colLabor).Formula = "=$G$3*SUM(" & .Cells(10, colLabor).Address(False, False) & ":" & .Cells(17, colLabor).Address(False, False) & ")"
        .Cells(22, colLabor).Formula = "=SUM(" & .Cells(20, colLabor).Address(False, False) & ":" & .Cells(21, colLabor).Address(False, False) & ")"
        .Cells(24, colLabor).Formula = "=$E$2*SUM(" & .Cells(7, colLabor).Address(False, False) & ":" & .Cells(9, colLabor).Address(False, False) & ")"
        .Cells(25, colLabor).Formula = "=$E$3*SUM(" & .Cells(10, colLabor).Address(False, False) & ":" & .Cells(17, colLabor).Address(False, False) & ")"
        .Cells(26, colLabor).Formula = "=SUM(" & .Cells(24, colLabor).Address(False, False) & ":" & .Cells(25, colLabor).Address(False, False) & ")"
        .Cells(28, colLabor).Formula = "=" & .Cells(26, colLabor).Address(False, False)
        .Cells(31, colLabor).Formula = "='" & wsJob.Name & "'!" & wsJob.Cells(47, colJob).Address(False, False)

        .Cells(32, colLabor).Formula = _
            "=IF(COUNT(" & .Cells(31, colLabor).Address(False, False) & _
            ")=1,((" & .Cells(18, colLabor).Address(False, False) & _
            "*60)/" & .Cells(31, colLabor).Address(False, False) & _
            "),"""")"

        .Cells(34, colLabor).Formula = "=" & .Cells(7, colLabor).Address(False, False)
        .Cells(35, colLabor).Formula = "=SUM(" & .Cells(8, colLabor).Address(False, False) & ":" & .Cells(9, colLabor).Address(False, False) & ")"
        .Cells(36, colLabor).Formula = "=SUM(" & .Cells(10, colLabor).Address(False, False) & ":" & .Cells(17, colLabor).Address(False, False) & ")"
        .Cells(45, colLabor).Formula = "=SUM(" & .Cells(34, colLabor).Address(False, False) & ":" & .Cells(44, colLabor).Address(False, False) & ")"
    End With

    wsLabor.Activate
    wsLabor.Cells(4, colLabor).Select

    wsJob.Activate
    wsJob.Cells(8, colJob).Select

    MsgBox "New column added to both sheets!"

ClearExit:
    Application.Calculate
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

End Sub
