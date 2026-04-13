Attribute VB_Name = "BID_Delete_Column"
Sub BIDDelCol()
    
    Application.ScreenUpdating = False


    Dim wsJob As Worksheet, wsLabor As Worksheet
    Dim colJob As Long, colLabor As Long
    Dim colHeaderJob As String, colHeaderLabor As String
    Dim rngHeader As Range
    Dim response As VbMsgBoxResult
    

    
    ' Set sheets
    Set wsJob = ThisWorkbook.Sheets("Job Summary")
    Set wsLabor = ThisWorkbook.Sheets("Labor")
    
    ' Step 1: Find TRAVEL columns
    Set rngHeaderJob = wsJob.Rows(8).Find("TRAVEL", LookIn:=xlValues, LookAt:=xlWhole)
    colJob = rngHeaderJob.Column
    
    Set rngHeaderLabor = wsLabor.Rows(4).Find("TRAVEL", LookIn:=xlValues, LookAt:=xlWhole)
    colLabor = rngHeaderLabor.Column
    
    ' Step 2: Determine column to delete (left of TRAVEL)
    colToDeleteJob = colJob - 1
    colToDeleteLabor = colLabor - 1
    
    If wsJob.Columns(colToDeleteJob).Address(False, False) = "H:H" Then
    MsgBox "Column H cannot be deleted.", vbCritical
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
    wsLabor.Cells(4, colLabor - 1).Select ' row 4 in Labor
    
    wsJob.Activate
    wsJob.Cells(8, colJob - 1).Select    ' row 8 in Job Summary

    Application.Calculate
    Application.ScreenUpdating = True
End Sub

