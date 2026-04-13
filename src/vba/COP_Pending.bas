Attribute VB_Name = "COP_Pending"
Sub COPPending()

    Dim copNumber As String
    
    copNumber = InputBox("Enter COP number to be Pending:", "Pending COP")
    
    If copNumber = "" Then Exit Sub
    
    If Not IsNumeric(copNumber) Then
        MsgBox "Please enter a valid number."
        Exit Sub
    End If
    
    Call myWorking2("COP" & copNumber, copNumber, copNumber, RGB(255, 255, 0))
    Application.Calculate

End Sub

