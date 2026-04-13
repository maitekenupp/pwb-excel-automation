Attribute VB_Name = "COP_Rejected"
Sub COPRejected()

    Dim copNumber As String
    
    copNumber = InputBox("Enter COP number to Reject:", "Rejected COP")
    
    If copNumber = "" Then Exit Sub
    
    If Not IsNumeric(copNumber) Then
        MsgBox "Please enter a valid number."
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    
    Call myWorking3("COP" & copNumber, copNumber, copNumber, RGB(248, 203, 173))
    Application.Calculate
    
    Application.ScreenUpdating = True

End Sub
