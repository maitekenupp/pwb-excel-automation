Attribute VB_Name = "ShowNHide"
Sub Show_Labor_Summary()
Attribute Show_Labor_Summary.VB_Description = "Show Labor Summary Reports"
Attribute Show_Labor_Summary.VB_ProcData.VB_Invoke_Func = "s\n14"
'
' Show_Labor_Summary Macro
' Show Labor Summary Reports
'
' Keyboard Shortcut: Ctrl+s
'
    Rows("1:69").Select
    Range("A69").Activate
    Selection.EntireRow.Hidden = False
    ActiveWindow.SmallScroll Down:=-23
    Range("A1").Select
End Sub
Sub Hide_Summary()
Attribute Hide_Summary.VB_Description = "HIde Rows of Labor Summary Reporting"
Attribute Hide_Summary.VB_ProcData.VB_Invoke_Func = "h\n14"
'
' Hide_Summary Macro
' HIde Rows of Labor Summary Reporting
'
' Keyboard Shortcut: Ctrl+h
'
    Rows("68:68").Select
    ActiveWindow.SmallScroll Down:=-42
    Rows("1:68").Select
    Range("A68").Activate
    Selection.EntireRow.Hidden = True
End Sub
