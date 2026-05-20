Attribute VB_Name = "BID_Add_Columns"
Sub BIDAddCol()
    
    Application.ScreenUpdating = False
    
    Dim wsJob As Worksheet, wsLabor As Worksheet
    Dim colJob As Long, colLabor As Long
    Dim colName As String
    
   
    ' Set your sheets
    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")
    
    'Input Box
    
    colName = InputBox("Enter the name of the new column (leave blank if not needed):", "New Column")
    
    If StrPtr(colName) = 0 Then
        Application.ScreenUpdating = True
        Exit Sub
    End If
    
    ' --- Find the column number of TRAVEL dynamically ---
    ' Job Summary
    Set rngHeader = wsJob.Rows(8).Find(What:="TRAVEL", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeader Is Nothing Then
        MsgBox "'TRAVEL' column not found in Job Summary!"
        GoTo ClearExit
    Else
        colJob = rngHeader.Column
    End If
    
    ' Labor
    Set rngHeader = wsLabor.Rows(4).Find(What:="TRAVEL", LookIn:=xlValues, LookAt:=xlWhole)
    If rngHeader Is Nothing Then
        MsgBox "'TRAVEL' column not found in Labor!"
        GoTo ClearExit
    Else
        colLabor = rngHeader.Column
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

    ' --- Job Summary formulas for the new column ---
    
    With wsJob
        ' Row 32 formula
        .Cells(32, colJob).Formula = "=(((SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(31, colJob).Address(False, False) & ")+(SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(31, colJob).Address(False, False) & ")*0.3))+" & .Cells(40, colJob).Address(False, False) & ")*0.0057)-((SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(31, colJob).Address(False, False) & "))*0.0035)"
        
        ' Row 34 = sum from row 11 to 32
        .Cells(34, colJob).Formula = "=SUM(" & .Cells(11, colJob).Address(False, False) & ":" & .Cells(32, colJob).Address(False, False) & ")"
        
        ' Row 35
        .Cells(35, colJob).Formula = "=$M$4"
        
        ' Row 36
        .Cells(36, colJob).Formula = "=" & .Cells(34, colJob).Address(True, False) & "/(1-" & .Cells(35, colJob).Address(True, False) & ")"
        
        ' Row 38 = Labor row 22
        .Cells(38, colJob).Formula = "='" & wsLabor.Name & "'!" & wsLabor.Cells(22, colLabor).Address(False, False)
        
        ' Row 39
        .Cells(39, colJob).Formula = "=SUM(" & .Cells(40, colJob).Address(True, False) & "-" & .Cells(38, colJob).Address(True, False) & ")/" & .Cells(40, colJob).Address(True, False)
        
        ' Row 40 = Labor row 28
        .Cells(40, colJob).Formula = "='" & wsLabor.Name & "'!" & wsLabor.Cells(28, colLabor).Address(False, False)
        
        ' Row 44
        .Cells(44, colJob).Formula = "=" & .Cells(36, colJob).Address(False, False) & "+" & .Cells(40, colJob).Address(False, False)
    
        ' Row 48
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
                
        ' Row 18
        .Cells(18, colLabor).Formula = "=SUM(" & .Cells(7, colLabor).Address(False, False) & ":" & .Cells(17, colLabor).Address(False, False) & ")"
        
        ' Row 20
        .Cells(20, colLabor).Formula = "=$G$2*SUM(" & .Cells(7, colLabor).Address(False, False) & ":" & .Cells(9, colLabor).Address(False, False) & ")"
        
        ' Row 21
        .Cells(21, colLabor).Formula = "=$G$3*SUM(" & .Cells(10, colLabor).Address(False, False) & ":" & .Cells(17, colLabor).Address(False, False) & ")"
        
        ' Row 22
        .Cells(22, colLabor).Formula = "=SUM(" & .Cells(20, colLabor).Address(False, False) & ":" & .Cells(21, colLabor).Address(False, False) & ")"
        
        ' Row 24
        .Cells(24, colLabor).Formula = "=$E$2*SUM(" & .Cells(7, colLabor).Address(False, False) & ":" & .Cells(9, colLabor).Address(False, False) & ")"
        
        ' Row 25
        .Cells(25, colLabor).Formula = "=$E$3*SUM(" & .Cells(10, colLabor).Address(False, False) & ":" & .Cells(17, colLabor).Address(False, False) & ")"
        
        ' Row 26
        .Cells(26, colLabor).Formula = "=SUM(" & .Cells(24, colLabor).Address(False, False) & ":" & .Cells(25, colLabor).Address(False, False) & ")"
        
        ' Row 28
        .Cells(28, colLabor).Formula = "=" & .Cells(26, colLabor).Address(False, False)
        
        ' Row 31 = Job Summary row 47
        .Cells(31, colLabor).Formula = "='" & wsJob.Name & "'!" & wsJob.Cells(47, colJob).Address(False, False)
        
        ' Row 32
        .Cells(32, colLabor).Formula = _
        "=IF(COUNT(" & .Cells(31, colLabor).Address(False, False) & _
        ")=1,((" & .Cells(18, colLabor).Address(False, False) & _
        "*60)/" & .Cells(31, colLabor).Address(False, False) & _
        "),"""")"
                       
        ' Row 34 = same column row 7
        .Cells(34, colLabor).Formula = "=" & .Cells(7, colLabor).Address(False, False)
    
        ' Row 35 = sum row 8 and 9
        .Cells(35, colLabor).Formula = _
            "=SUM(" & .Cells(8, colLabor).Address(False, False) & ":" & _
            .Cells(9, colLabor).Address(False, False) & ")"
    
        ' Row 36 = sum row 10 to 17
        .Cells(36, colLabor).Formula = _
            "=SUM(" & .Cells(10, colLabor).Address(False, False) & ":" & _
            .Cells(17, colLabor).Address(False, False) & ")"
        
        ' Row 45
        .Cells(45, colLabor).Formula = "=SUM(" & .Cells(34, colLabor).Address(False, False) & ":" & .Cells(44, colLabor).Address(False, False) & ")"
    End With
    
    
    ' --- Select new header cells ---
      
    wsLabor.Activate
    wsLabor.Cells(4, colLabor).Select  ' row 4 in Labor
    
    wsJob.Activate
    wsJob.Cells(8, colJob).Select      ' row 8 in Job Summary
    

            
ClearExit:
    Application.Calculate
    Application.ScreenUpdating = True
    
    MsgBox "New column added to both sheets!"
    
End Sub
