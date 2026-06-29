Attribute VB_Name = "frmMENU"
Attribute VB_Base = "0{8E51E41A-322C-43F1-A59C-56E5CC1EBD94}{2A620A1C-A84F-4153-922E-82C34880533D}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
#If VBA7 Then
    Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" _
        (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr

    #If Win64 Then
        Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongPtrA" _
            (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr

        Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" _
            (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    #Else
        Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongA" _
            (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr

        Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongA" _
            (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    #End If

    Private Declare PtrSafe Function DrawMenuBar Lib "user32" _
        (ByVal hwnd As LongPtr) As Long
#End If

' Constants
Private Const GWL_STYLE As Long = -16
Private Const WS_MINIMIZEBOX As Long = &H20000
Private Const WS_SYSMENU As Long = &H80000

    Dim origTopNewCOP As Single
    Dim origTopDelCOP As Single
    Dim origTopApproveCOP As Single
    Dim origTopPendingCOP As Single
    Dim origTopRejectCOP As Single
    Dim origTopResetCOP As Single
    Dim origTopAddAlt As Single
    Dim origTopDelAlt As Single
    Dim origTopApproveAlt As Single
    Dim origTopPendingAlt As Single
    Dim origTopRejectAlt As Single
    Dim origTopResetAlt As Single
    Dim origTopAddBid As Single
    Dim origTopDelBid As Single
    
    Private isRefreshing As Boolean


Private Sub ActivateTab(tabName As String)

    FrameBid.Visible = False
    FrameAlt.Visible = False
    FrameCO.Visible = False
    
    BtnBidTable.BackColor = RGB(230, 230, 230)
    BtnAltTable.BackColor = RGB(230, 230, 230)
    BtnChangeOrder.BackColor = RGB(230, 230, 230)
    
    Select Case tabName
    
        Case "BID"
            FrameBid.Visible = True
            BtnBidTable.BackColor = RGB(0, 120, 215)
            
        Case "ALT"
            FrameAlt.Visible = True
            BtnAltTable.BackColor = RGB(255, 153, 0)
            
        Case "CO"
            FrameCO.Visible = True
            BtnChangeOrder.BackColor = RGB(0, 176, 240)
            
    End Select

End Sub

' ###### CALL TO ACTION BUTTONS COP #########

Private Sub BtnNewCOP_Click()
    Call CreateNewCOP
End Sub

Private Sub BtnDelCOP_Click()
    Call DeleteCOP
End Sub

Private Sub BtnApproveCOP_Click()
    Call COPApproved
End Sub

Private Sub BtnPendingCOP_Click()
    Call COPPending
End Sub

Private Sub BtnRejectCOP_Click()
    Call COPRejected
End Sub

Private Sub BtnResetCOP_Click()
    Call COPReset
End Sub

' ###### CALL TO ACTION BUTTONS ALT #########

Private Sub BtnAddAlt_Click()
    Call ALTAddCol
End Sub

Private Sub BtnDelAlt_Click()
    Call ALTDelCol
End Sub

Private Sub BtnApproveAlt_Click()
        If cmbColumns.Value = "" Then
        MsgBox "Please select a column.", vbExclamation
        Exit Sub
    End If
       
    ALTApproved Me.cmbColumns.Value, RGB(226, 239, 218)
End Sub

Private Sub BtnPendingAlt_Click()
        If cmbColumns.Value = "" Then
        MsgBox "Please select a column.", vbExclamation
        Exit Sub
    End If
       
    ALTPending Me.cmbColumns.Value, RGB(255, 255, 0)
End Sub

Private Sub BtnRejectAlt_Click()
        If cmbColumns.Value = "" Then
        MsgBox "Please select a column.", vbExclamation
        Exit Sub
    End If
       
    ALTRejected Me.cmbColumns.Value, RGB(248, 203, 173)
End Sub

Private Sub BtnResetAlt_Click()
        If cmbColumns.Value = "" Then
        MsgBox "Please select a column.", vbExclamation
        Exit Sub
    End If
       
    ALTReset Me.cmbColumns.Value, RGB(242, 242, 242)
End Sub

' ###### CALL TO ACTION BUTTONS BID #########

Private Sub BtnAddBid_Click()
    Call BIDAddCol
End Sub

Private Sub BtnDelBid_Click()
    Call BIDDelCol
End Sub

Private Sub cmbColumns_DropButtonClick()
    RefreshAltDropdown True
End Sub

Private Sub UserForm_Initialize()
    
    ' Enable Minimize button on 64-bit and 32-bit
    Dim hwnd As LongPtr
    Dim style As LongPtr

    
    hwnd = FindWindow("ThunderDFrame", Me.Caption)
    
    If hwnd <> 0 Then
        style = GetWindowLongPtr(hwnd, GWL_STYLE)
        style = style Or WS_MINIMIZEBOX Or WS_SYSMENU
        SetWindowLongPtr hwnd, GWL_STYLE, style
        DrawMenuBar hwnd
    End If
    
    ' Activate default tab
    ActivateTab "BID"
    
    ' Default colors
    BtnNewCOP.BackColor = RGB(191, 201, 209)        ' gray
    BtnDelCOP.BackColor = RGB(191, 201, 209)        ' gray
    BtnApproveCOP.BackColor = RGB(191, 201, 209)    ' gray
    BtnPendingCOP.BackColor = RGB(191, 201, 209)    ' gray
    BtnRejectCOP.BackColor = RGB(191, 201, 209)     ' gray
    BtnResetCOP.BackColor = RGB(191, 201, 209)      ' gray
    BtnAddAlt.BackColor = RGB(191, 201, 209)
    BtnDelAlt.BackColor = RGB(191, 201, 209)
    BtnApproveAlt.BackColor = RGB(191, 201, 209)
    BtnPendingAlt.BackColor = RGB(191, 201, 209)
    BtnRejectAlt.BackColor = RGB(191, 201, 209)
    BtnResetAlt.BackColor = RGB(191, 201, 209)
    BtnAddBid.BackColor = RGB(191, 201, 209)
    BtnDelBid.BackColor = RGB(191, 201, 209)
    
        
    origTopNewCOP = BtnNewCOP.Top
    origTopDelCOP = BtnDelCOP.Top
    origTopApproveCOP = BtnApproveCOP.Top
    origTopPendingCOP = BtnPendingCOP.Top
    origTopRejectCOP = BtnRejectCOP.Top
    origTopResetCOP = BtnResetCOP.Top
    origTopAddAlt = BtnAddAlt.Top
    origTopDelAlt = BtnDelAlt.Top
    origTopApproveAlt = BtnApproveAlt.Top
    origTopPendingAlt = BtnPendingAlt.Top
    origTopRejectAlt = BtnRejectAlt.Top
    origTopResetAlt = BtnResetAlt.Top
    origTopAddBid = BtnAddBid.Top
    origTopDelBid = BtnDelBid.Top
    
    
    RefreshAltDropdown False

End Sub

Private Sub RefreshAltDropdown(Optional ByVal keepSelection As Boolean = True)

    If isRefreshing Then Exit Sub
    isRefreshing = True

    Dim wsJob As Worksheet
    Dim startCol As Long, endCol As Long
    Dim i As Long
    Dim prevValue As String
    Dim foundIndex As Long
    Dim leadAdminHeader As Range
    Dim awardedHeader As Range

    Set wsJob = ThisWorkbook.Sheets("Job Summary")

    prevValue = ""
    If keepSelection Then prevValue = Trim$(CStr(cmbColumns.Value))

    Set leadAdminHeader = wsJob.Rows(8).Find( _
        What:="LEAD ADMIN", _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If leadAdminHeader Is Nothing Then
        MsgBox "'LEAD ADMIN' column not found in Job Summary!"
        GoTo SafeExit
    End If

    Set awardedHeader = wsJob.Rows(8).Find( _
        What:="AWARDED CONTRACT AMOUNT", _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If awardedHeader Is Nothing Then
        MsgBox "'AWARDED CONTRACT AMOUNT' column not found in Job Summary!"
        GoTo SafeExit
    End If

    startCol = leadAdminHeader.Column + 1
    endCol = awardedHeader.Column - 2

    cmbColumns.Clear

    For i = startCol To endCol
        If Len(Trim$(CStr(wsJob.Cells(8, i).Value))) > 0 Then
            cmbColumns.AddItem Trim$(CStr(wsJob.Cells(8, i).Value))
        End If
    Next i

    If keepSelection And prevValue <> "" Then
        foundIndex = -1

        For i = 0 To cmbColumns.ListCount - 1
            If StrComp(Trim$(cmbColumns.List(i)), prevValue, vbTextCompare) = 0 Then
                foundIndex = i
                Exit For
            End If
        Next i

        If foundIndex >= 0 Then
            cmbColumns.ListIndex = foundIndex
        End If
    End If

SafeExit:
    isRefreshing = False

End Sub
    


Private Sub BtnMinimize_Click()
    Me.Hide   ' hides form, keeps it in memory
End Sub


Private Sub BtnAltTable_Click()
ActivateTab "ALT"
ResetAllButtons
End Sub

Private Sub BtnBidTable_Click()
ActivateTab "BID"
ResetAllButtons
End Sub

Private Sub BtnChangeOrder_Click()
ActivateTab "CO"
ResetAllButtons
End Sub

' ######### USER MOUSE GENERAL ########

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonPositionAlt
    ResetActionButtonColorsAlt
    ResetActionButtonPositionsCOP
    ResetActionButtonColorsCOP
    ResetActionButtonPositionBid
    ResetActionButtonColorsBid
End Sub

Private Sub ResetAllButtons()
    ResetActionButtonPositionAlt
    ResetActionButtonColorsAlt
    ResetActionButtonPositionsCOP
    ResetActionButtonColorsCOP
    ResetActionButtonPositionBid
    ResetActionButtonColorsBid
End Sub

' ######################### BID TABLE CODE ######################

Private Sub ResetActionButtonColorsBid()
    BtnAddBid.BackColor = RGB(191, 201, 209)
    BtnDelBid.BackColor = RGB(191, 201, 209)
End Sub

Private Sub ResetActionButtonPositionBid()
    BtnAddBid.Top = origTopAddBid
    BtnDelBid.Top = origTopDelBid

End Sub

Private Sub BtnAddBid_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsBid
    ResetActionButtonPositionBid
    BtnAddBid.BackColor = RGB(0, 176, 240)   ' hover blue
    BtnAddBid.Top = origTopAddBid - 2
End Sub

Private Sub BtnDelBid_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsBid
    ResetActionButtonPositionBid
    BtnDelBid.BackColor = RGB(255, 68, 0)  ' hover red
    BtnDelBid.Top = origTopDelBid - 2
End Sub

Private Sub FrameActionsBid_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ' Reset all action buttons to gray when hovering on empty frame area
    ResetActionButtonPositionBid
    ResetActionButtonColorsBid
End Sub

Private Sub lblBackgroundBid_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
 
    ResetActionButtonPositionBid
    ResetActionButtonColorsBid
End Sub

' ######################### ALT TABLE CODE ######################

Private Sub ResetActionButtonColorsAlt()
    BtnAddAlt.BackColor = RGB(191, 201, 209)
    BtnDelAlt.BackColor = RGB(191, 201, 209)
    BtnApproveAlt.BackColor = RGB(191, 201, 209)
    BtnPendingAlt.BackColor = RGB(191, 201, 209)
    BtnRejectAlt.BackColor = RGB(191, 201, 209)
    BtnResetAlt.BackColor = RGB(191, 201, 209)
End Sub

Private Sub ResetActionButtonPositionAlt()
    BtnAddAlt.Top = origTopAddAlt
    BtnDelAlt.Top = origTopDelAlt
    BtnApproveAlt.Top = origTopApproveAlt
    BtnPendingAlt.Top = origTopPendingAlt
    BtnRejectAlt.Top = origTopRejectAlt
    BtnResetAlt.Top = origTopResetAlt
End Sub

Private Sub BtnAddAlt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsAlt
    ResetActionButtonPositionAlt
    BtnAddAlt.BackColor = RGB(0, 176, 240)   ' hover blue
    BtnAddAlt.Top = origTopAddAlt - 2
End Sub

Private Sub BtnDelAlt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsAlt
    ResetActionButtonPositionAlt
    BtnDelAlt.BackColor = RGB(255, 68, 0)  ' hover red
    BtnDelAlt.Top = origTopDelAlt - 2
End Sub

Private Sub BtnApproveAlt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsAlt
    ResetActionButtonPositionAlt
    BtnApproveAlt.BackColor = RGB(72, 161, 17) ' hover green
    BtnApproveAlt.Top = origTopApproveAlt - 2
End Sub

Private Sub BtnPendingAlt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsAlt
    ResetActionButtonPositionAlt
    BtnPendingAlt.BackColor = RGB(242, 181, 11) ' hover yellow
    BtnPendingAlt.Top = origTopPendingAlt - 2
End Sub

Private Sub BtnRejectAlt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsAlt
    ResetActionButtonPositionAlt
    BtnRejectAlt.BackColor = RGB(255, 68, 0)  ' hover red
    BtnRejectAlt.Top = origTopRejectAlt - 2
End Sub

Private Sub BtnResetAlt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsAlt
    ResetActionButtonPositionAlt
    BtnResetAlt.BackColor = RGB(150, 150, 150) ' optional hover gray
    BtnResetAlt.Top = origTopResetAlt - 2
End Sub


Private Sub FrameActionsAlt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ' Reset all action buttons to gray when hovering on empty frame area
    ResetActionButtonPositionAlt
    ResetActionButtonColorsAlt
End Sub

Private Sub lblBackgroundAlt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
 
    ResetActionButtonPositionAlt
    ResetActionButtonColorsAlt
End Sub


' ######################### COP TABLE CODE ######################

Private Sub ResetActionButtonColorsCOP()
    BtnNewCOP.BackColor = RGB(191, 201, 209)
    BtnDelCOP.BackColor = RGB(191, 201, 209)
    BtnApproveCOP.BackColor = RGB(191, 201, 209)
    BtnPendingCOP.BackColor = RGB(191, 201, 209)
    BtnRejectCOP.BackColor = RGB(191, 201, 209)
    BtnResetCOP.BackColor = RGB(191, 201, 209)
End Sub

Private Sub ResetActionButtonPositionsCOP()
    BtnNewCOP.Top = origTopNewCOP
    BtnDelCOP.Top = origTopDelCOP
    BtnApproveCOP.Top = origTopApproveCOP
    BtnPendingCOP.Top = origTopPendingCOP
    BtnRejectCOP.Top = origTopRejectCOP
    BtnResetCOP.Top = origTopResetCOP
End Sub

Private Sub BtnNewCOP_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsCOP
    ResetActionButtonPositionsCOP
    BtnNewCOP.BackColor = RGB(0, 176, 240)   ' hover blue
    BtnNewCOP.Top = origTopNewCOP - 2
End Sub

Private Sub BtnDelCOP_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsCOP
    ResetActionButtonPositionsCOP
    BtnDelCOP.BackColor = RGB(255, 68, 0)  ' hover red
    BtnDelCOP.Top = origTopDelCOP - 2
End Sub

Private Sub BtnApproveCOP_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsCOP
    ResetActionButtonPositionsCOP
    BtnApproveCOP.BackColor = RGB(72, 161, 17) ' hover green
    BtnApproveCOP.Top = origTopApproveCOP - 2
End Sub

Private Sub BtnPendingCOP_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsCOP
    ResetActionButtonPositionsCOP
    BtnPendingCOP.BackColor = RGB(242, 181, 11) ' hover yellow
    BtnPendingCOP.Top = origTopPendingCOP - 2
End Sub

Private Sub BtnRejectCOP_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsCOP
    ResetActionButtonPositionsCOP
    BtnRejectCOP.BackColor = RGB(255, 68, 0)  ' hover red
    BtnRejectCOP.Top = origTopRejectCOP - 2
End Sub

Private Sub BtnResetCOP_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetActionButtonColorsCOP
    ResetActionButtonPositionsCOP
    BtnResetCOP.BackColor = RGB(150, 150, 150) ' optional hover gray
    BtnResetCOP.Top = origTopResetCOP - 2
End Sub


Private Sub FrameActionsCOP_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ' Reset all action buttons to gray when hovering on empty frame area
    ResetActionButtonPositionsCOP
    ResetActionButtonColorsCOP
End Sub

Private Sub lblBackgroundCOP_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    
    ResetActionButtonPositionsCOP
    ResetActionButtonColorsCOP
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub
