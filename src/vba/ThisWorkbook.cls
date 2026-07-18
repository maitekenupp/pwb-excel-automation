Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Private Sub Workbook_Open()

    Application.ScreenUpdating = False
      
    Dim ws As Worksheet
    Dim defaultSheet As Worksheet
    Dim endCol As Long

    Set defaultSheet = ThisWorkbook.Sheets("Job Summary")

    For Each ws In ThisWorkbook.Worksheets

        ws.Unprotect Password:="<CONFIGURE_LOCALLY>"
        ws.Cells.Locked = False

        If Not (ws Is Sheet14 Or ws Is Sheet15 Or ws Is Sheet16) Then

            On Error Resume Next
            ws.Cells.SpecialCells(xlCellTypeFormulas).Locked = True
            
            If Val(Replace(ws.CodeName, "Sheet", "")) >= 22 Then
                ws.Range("G14:G34,L14:L24,O11:BB72").Locked = False
            End If
            
        If ws.Name = "JOB SUMMARY" Then
        
            endCol = Application.Match("AWARDED CONTRACT AMOUNT", ws.Rows(8), 0) - 1
            ws.Range(ws.Cells(35, 7), ws.Cells(35, endCol)).Locked = False
            ws.Range(ws.Cells(11, 6), ws.Cells(31, endCol)).Locked = False
        
            ' Dynamic column based on header
            Dim targetCol As Long
            
            targetCol = Application.Match("TRAVEL", ws.Rows(8), 0)
            
            ws.Cells(39, targetCol).Locked = False
        
        End If
            
            On Error GoTo 0

            ws.Protect _
                Password:="<CONFIGURE_LOCALLY>", _
                DrawingObjects:=False, _
                Contents:=True, _
                Scenarios:=True, _
                UserInterfaceOnly:=True, _
                AllowFiltering:=True, _
                AllowSorting:=True

            ws.EnableSelection = xlUnlockedCells

        End If

        ws.Activate
        ActiveWindow.Zoom = 70

    Next ws
    
    defaultSheet.Activate
    defaultSheet.Range("F2").Select
    Sheet15.InitQueryEvent
    
    Application.EnableEvents = True
    Application.ScreenUpdating = True

End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)

    On Error Resume Next

    Select Case Sh.Name
        
        Case "JOB SUMMARY", "LABOR"
            
            ' Show DplyMenu if not already open
            If Not IsFormLoaded("DplyMenu") Then
                DplyMenu.Show vbModeless
            End If
            
        Case Else
            
            ' Hide menu if leaving allowed sheets
            If IsFormLoaded("DplyMenu") Then
                Unload DplyMenu
            End If
            
            ' Also hide main menu just in case
            If IsFormLoaded("frmMENU") Then
                Unload frmMENU
            End If

    End Select

End Sub



