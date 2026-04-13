Attribute VB_Name = "ALT_Delete_Columns"
Sub ALTDelCol()
    
    Application.ScreenUpdating = False

    Dim wsJob As Worksheet, wsLabor As Worksheet
    Dim colJob As Long, colLabor As Long
    Dim colHeaderJob As String, colHeaderLabor As String
    Dim rngHeader As Range
    Dim response As VbMsgBoxResult
    

    
    ' Set sheets
    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")
    
    ' Step 1: Find AMOUNT columns
    Set rngHeaderJob = wsJob.Rows(8).Find("AWARDED CONTRACT AMOUNT", LookIn:=xlValues, LookAt:=xlWhole)
    colJob = rngHeaderJob.Column - 1
    
    Set rngHeaderLabor = wsLabor.Rows(4).Find("AWARDED TOTAL LABOR HOURS", LookIn:=xlValues, LookAt:=xlWhole)
    colLabor = rngHeaderLabor.Column - 1
    
    ' Step 2: Determine column to delete (left of TRAVEL)
    colToDeleteJob = colJob - 1
    colToDeleteLabor = colLabor - 1
    
    ' Prevent deleting the 2nd column after "LEAD ADMIN" (row 8)
    Dim leadCell As Range
    Dim blockedCol As Long
    
    Set leadCell = wsJob.Rows(8).Find(What:="LEAD ADMIN", LookIn:=xlValues, LookAt:=xlWhole)
    
    If leadCell Is Nothing Then
        MsgBox "Header 'LEAD ADMIN' not found on Job Summary row 8.", vbCritical, "Action blocked"
        Exit Sub
    End If
    
    blockedCol = leadCell.Column + 2
    
    If colToDeleteJob = blockedCol Then
        MsgBox "Blocked: cannot delete the 2nd column after 'LEAD ADMIN' (" & _
               Split(wsJob.Cells(1, blockedCol).Address(False, False), "1")(0) & ").", vbCritical, "Action blocked"
        Exit Sub
    End If
    
    ' Step 3: Read headers BEFORE deletion
    colHeaderJob = wsJob.Cells(8, colToDeleteJob).Value
    If Trim(colHeaderJob) = "" Then colHeaderJob = "(empty)"
    
    colHeaderLabor = wsLabor.Cells(4, colToDeleteLabor).Value
    If Trim(colHeaderLabor) = "" Then colHeaderLabor = "(empty)"
    
    ' Step 4: Ask user confirmation
    response = MsgBox("Delete the following columns?" & vbCrLf & _
                      "Job Summary: '" & colHeaderJob & "'" & vbCrLf & _
                      "Labor: '" & colHeaderLabor & "'", vbYesNo + vbExclamation, "Confirm Delete")
    
    ' Step 5: Delete only if confirmed
    If response = vbYes Then
        Application.ScreenUpdating = True
        Application.DisplayAlerts = True
        wsJob.Columns(colToDeleteJob).Delete
        wsLabor.Columns(colToDeleteLabor).Delete
        MsgBox "Columns deleted from both sheets!"
    Else
    
    End If
    
        
    ' --- Select new header cells ---
    
   
    wsLabor.Activate
    wsLabor.Cells(4, colLabor - 2).Select ' row 4 in Labor
    
    wsJob.Activate
    wsJob.Cells(8, colJob - 2).Select    ' row 8 in Job Summary
    

    Application.Calculate
    Application.ScreenUpdating = True
End Sub

