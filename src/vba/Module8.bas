Attribute VB_Name = "Module8"
Sub FAB_Hide_Summary()
Attribute FAB_Hide_Summary.VB_ProcData.VB_Invoke_Func = " \n14"
'
' FAB_Hide_Summary Macro
'

'
    ActiveWindow.SmallScroll Down:=-2
    Rows("1:41").Select
    Selection.EntireRow.Hidden = True
End Sub
Sub FAB_Show_Summary()
Attribute FAB_Show_Summary.VB_ProcData.VB_Invoke_Func = " \n14"
'
' FAB_Show_Summary Macro
'

'
    Rows("1:42").Select
    Range("A42").Activate
    Selection.EntireRow.Hidden = False
    Range("A1").Select
End Sub
