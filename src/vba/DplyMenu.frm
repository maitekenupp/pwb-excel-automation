Attribute VB_Name = "DplyMenu"
Attribute VB_Base = "0{106A8B0A-00D8-4E9A-8FCE-3B3BE5664414}{F33078C3-8A1E-4515-BC2D-82FEA9074958}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private Sub menuShow_Click()
    
    ' Show your main menu form
    
        frmMENU.Show vbModeless
   

End Sub

Private Sub menuHide_Click()
    
    ' Hide your main menu form
    
        Unload frmMENU
   

End Sub

Private Sub UserForm_Initialize()

    Me.StartUpPosition = 0
    Me.Left = 30
    Me.Top = 650

End Sub


' =========================
' RESET BUTTON COLORS
' =========================
Private Sub ResetButtonsMenu()

    menuShow.BackColor = RGB(255, 255, 255)
    menuHide.BackColor = RGB(255, 255, 255)

End Sub

' =========================
' HOVER EFFECTS
' =========================
Private Sub menuShow_MouseMove(ByVal Button As Integer, _
                               ByVal Shift As Integer, _
                               ByVal X As Single, _
                               ByVal Y As Single)

    ResetButtonsMenu
    menuShow.BackColor = RGB(191, 220, 205)

End Sub

Private Sub menuHide_MouseMove(ByVal Button As Integer, _
                               ByVal Shift As Integer, _
                               ByVal X As Single, _
                               ByVal Y As Single)

    ResetButtonsMenu
    menuHide.BackColor = RGB(191, 220, 205)

End Sub

' =========================
' RESET WHEN MOUSE LEAVES
' =========================
Private Sub UserForm_MouseMove(ByVal Button As Integer, _
                               ByVal Shift As Integer, _
                               ByVal X As Single, _
                               ByVal Y As Single)

    ResetButtonsMenu

End Sub

Private Sub UserForm_Deactivate()

    ResetButtonsMenu

End Sub

