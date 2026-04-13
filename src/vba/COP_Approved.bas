Attribute VB_Name = "COP_Approved"
Sub COPApproved()

    Dim copNumber As String
    
    copNumber = InputBox("Enter COP number to Approve:", "Approve COP")
    
    If copNumber = "" Then Exit Sub
    
    If Not IsNumeric(copNumber) Then
        MsgBox "Please enter a valid number."
        Exit Sub
    End If
    
    Call myWorking1("COP" & copNumber, copNumber, copNumber, RGB(226, 239, 218))
    Application.Calculate

End Sub




