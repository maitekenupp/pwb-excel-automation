Attribute VB_Name = "ALT_Add_Columns"
Sub ALTAddCol()
    
    Application.ScreenUpdating = False
    
    Dim wsJob As Worksheet, wsLabor As Worksheet
    Dim colJob As Long, colLabor As Long
    Dim colName As String
    
    
    ' Set your sheets
    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")
    
    ' Optional: ask for a column name
    colName = InputBox("Enter the name of the new column (leave blank if not needed):", "New Column")
        
    If StrPtr(colName) = 0 Then
        Application.ScreenUpdating = True
    Exit Sub
    End If
    
    ' --- Find the column number of AWARDED CONTRACT/LABOR AMOUNT/HOURS dynamically ---
    ' Job Summary
    Set rngHeader = wsJob.Rows(8).Find(What:="AWARDED CONTRACT AMOUNT", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeader Is Nothing Then
        MsgBox "'AWARDED CONTRACT AMOUNT' column not found in Job Summary!"
        GoTo ClearExit
    Else
        colJob = rngHeader.Column - 1
    End If
    
    ' Labor
    Set rngHeader = wsLabor.Rows(4).Find(What:="AWARDED TOTAL LABOR HOURS", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeader Is Nothing Then
        MsgBox "'AWARDED TOTAL LABOR HOURS' column not found in Labor!"
        GoTo ClearExit
    Else
        colLabor = rngHeader.Column - 1
    End If
    
    ' Insert columns
    wsJob.Columns(colJob).Insert Shift:=xlToRight
    If colName <> "" Then wsJob.Cells(8, colJob).Value = colName ' optional header in row 8
    ' Copy format from the column on the right of the inserted column
    wsJob.Columns(colJob - 1).Copy
    wsJob.Columns(colJob).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    
    wsLabor.Columns(colLabor).Insert Shift:=xlToRight
    If colName <> "" Then wsLabor.Cells(4, colLabor).Value = colName ' optional header in row 4
    
    ' Copy format from the column on the right of the inserted column
    wsLabor.Columns(colLabor - 1).Copy
    wsLabor.Columns(colLabor).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    
    
    ' --- Job Summary formulas for the new column ---

    With wsJob
        ' Row 32 formula
        .Cells(32, colJob).Formula = "=(((SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(31, colJob).Address(False, False) & ")+SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(31, colJob).Address(False, False) & ")*0.3)+" & .Cells(40, colJob).Address(False, False) & ")*0.0057)-(SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(31, colJob).Address(False, False) & ")*0.0035)"
        
        ' Row 34 = sum from row 11 to 32
        .Cells(34, colJob).Formula = "=SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(32, colJob).Address(False, False) & ")"
        
        ' Row 35 = Copies formula from the left cell
        .Cells(35, colJob).Formula = "=$L$4"
        
        ' Row 36 formula = S34 / (1 - S35) in your column
        .Cells(36, colJob).Formula = "=" & .Cells(34, colJob).Address(True, False) & "/(1-" & .Cells(35, colJob).Address(True, False) & ")"
        
        ' Row 38 = Labor row 22 of the same column
        .Cells(38, colJob).Formula = "='" & wsLabor.Name & "'!" & wsLabor.Cells(22, colLabor).Address(False, False)
        
        ' Row 39 = Formula 40-38/40
        .Cells(39, colJob).Formula = "=SUM(" & .Cells(40, colJob).Address(True, False) & "-" & .Cells(38, colJob).Address(True, False) & ")/" & .Cells(40, colJob).Address(True, False)
        
        ' Row 40 = Labor row 28 of the same column
        .Cells(40, colJob).Formula = "='" & wsLabor.Name & "'!" & wsLabor.Cells(28, colLabor).Address(False, False)
        
        ' Row 44 = row 36 + row 40
        .Cells(44, colJob).Formula = "=" & .Cells(36, colJob).Address(False, False) & "+" & .Cells(40, colJob).Address(False, False)

        'Row 48
        .Cells(48, colJob).Formula = _
        "=IF(COUNT(" & .Cells(47, colJob).Address(False, False) & _
        ")=1,(" & .Cells(44, colJob).Address(False, False) & "/" & .Cells(47, colJob).Address(False, False) & _
        "),"""")"
        
    End With
    
 
    With wsLabor
        ' Row 4 = Job Summary row 8
        .Cells(4, colLabor).Formula = _
        "=IF('" & wsJob.Name & "'!" & wsJob.Cells(8, colJob).Address(False, False) & _
        "=0,"""",'" & wsJob.Name & "'!" & wsJob.Cells(8, colJob).Address(False, False) & ")"
        
        ' Row 18 formula
        .Cells(18, colLabor).Formula = "=SUM(" & .Cells(7, colLabor).Address(False, False) & ":" & .Cells(17, colLabor).Address(False, False) & ")"
        
        ' Row 20 = =$G$2*SUM(D7:D9)
        .Cells(20, colLabor).Formula = "=$G$2*SUM(" & .Cells(7, colLabor).Address(False, False) & ":" & .Cells(9, colLabor).Address(False, False) & ")"
        
        ' Row 21 = =$G$3*SUM(LABOR!D10:D17)
        .Cells(21, colLabor).Formula = "=$G$3*SUM(" & .Cells(10, colLabor).Address(False, False) & ":" & .Cells(17, colLabor).Address(False, False) & ")"
        
        ' Row 22 = D20+D21
        .Cells(22, colLabor).Formula = "=SUM(" & .Cells(20, colLabor).Address(False, False) & ":" & .Cells(21, colLabor).Address(False, False) & ")"
        
        ' Row 24 = =$E$2*SUM(D7:D9)
        .Cells(24, colLabor).Formula = "=$E$2*SUM(" & .Cells(7, colLabor).Address(False, False) & ":" & .Cells(9, colLabor).Address(False, False) & ")"
        
        ' Row 25 = =$E$3*SUM(LABOR!D10:D17)
        .Cells(25, colLabor).Formula = "=$E$3*SUM(" & .Cells(10, colLabor).Address(False, False) & ":" & .Cells(17, colLabor).Address(False, False) & ")"
        
        ' Row 26 = D24+D25
        .Cells(26, colLabor).Formula = "=SUM(" & .Cells(24, colLabor).Address(False, False) & ":" & .Cells(25, colLabor).Address(False, False) & ")"
        
        ' Row 28 Formula =D26
        .Cells(28, colLabor).Formula = "=" & .Cells(26, colLabor).Address(False, False)
        
        ' Row 31 copy js 47
        .Cells(31, colLabor).Formula = "='" & wsJob.Name & "'!" & wsJob.Cells(47, colJob).Address(False, False)
        
        'Row 32
        .Cells(32, colLabor).Formula = _
        "=IF(COUNT(" & .Cells(31, colLabor).Address(False, False) & _
        ")=1,((" & .Cells(18, colLabor).Address(False, False) & _
        "*60)/" & .Cells(31, colLabor).Address(False, False) & _
        "),"""")"
        
                       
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

    End With
    
    ' --- Select new header cells ---
    
  
    wsLabor.Activate
    wsLabor.Cells(4, colLabor).Select  ' row 4 in Labor
    
    wsJob.Activate
    wsJob.Cells(8, colJob).Select      ' row 8 in Job Summary
    
    If colName <> "" Then
        ALTReset colName, RGB(242, 242, 242)
    End If


        
ClearExit:
    Application.Calculate
    Application.ScreenUpdating = True
    
    MsgBox "New column added to both sheets!"
    
End Sub

