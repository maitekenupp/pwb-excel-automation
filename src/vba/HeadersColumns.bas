Attribute VB_Name = "HeadersColumns"
Function GetColumnByHeader(ws As Worksheet, headerRow As Long, headerName As String) As Long

    Dim cell As Range
    
    For Each cell In ws.Rows(headerRow).Cells
        If Trim(CStr(cell.Value)) = Trim(headerName) Then
            GetColumnByHeader = cell.Column
            Exit Function
        End If
        
        If cell.Value = "" Then Exit For
    Next cell
    
    MsgBox "Header '" & headerName & "' not found in " & ws.Name

End Function
