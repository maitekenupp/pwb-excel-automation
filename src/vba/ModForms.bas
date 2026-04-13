Attribute VB_Name = "ModForms"
Option Explicit

Public Function IsFormLoaded(formName As String) As Boolean
    
    Dim frm As Object
    
    For Each frm In VBA.UserForms
        If frm.Name = formName Then
            IsFormLoaded = True
            Exit Function
        End If
    Next frm
    
    IsFormLoaded = False

End Function
