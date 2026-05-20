Attribute VB_Name = "Sheet3"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Private Sub Worksheet_Calculate()

    On Error GoTo SafeExit
    
    If Not IsNumeric(Me.Range("F1").Value) Then Exit Sub
    
    If Me.Range("A1").Value > 1 Then
        Application.EnableEvents = False
        ThisWorkbook.Sheets("results").Range("G1").Value = 1
    End If

SafeExit:
    Application.EnableEvents = True

End Sub
