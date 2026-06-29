Attribute VB_Name = "Sheet15"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Private WithEvents qt As QueryTable
Attribute qt.VB_VarHelpID = -1

Public Sub InitQueryEvent()

    Set qt = Me.ListObjects(1).QueryTable

End Sub

Private Sub qt_AfterRefresh(ByVal Success As Boolean)

    If Success Then
        Me.Range("F1").Value = 1
    End If

End Sub
