Attribute VB_Name = "ShowFormMenu"

Sub ShowMyForm()

    On Error Resume Next
    frmMENU.Show vbModeless
    On Error GoTo 0

    frmMENU.Left = Application.Left + 20
    frmMENU.Top = Application.Top + 310

End Sub
