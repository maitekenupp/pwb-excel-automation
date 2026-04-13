Attribute VB_Name = "COP_Reset"
Sub COPReset()

    Dim copNumber As String
    
    copNumber = InputBox("Enter COP number to Reset:", "Reset COP")
    
    If copNumber = "" Then Exit Sub
    
    If Not IsNumeric(copNumber) Then
        MsgBox "Please enter a valid number."
        Exit Sub
    End If
    
    Call myWorking4("COP" & copNumber, copNumber, copNumber, RGB(242, 242, 242))
    Application.Calculate

End Sub
