Attribute VB_Name = "FormulaSumNoColor"
Function SumWithoutColor(rng As Range, excludedColor1 As Long, excludedColor2 As Long, excludedColor3 As Long) As Double

    Application.Volatile True
    
    Dim cell As Range
    Dim total As Double
    
    For Each cell In rng
        If cell.Interior.Color <> excludedColor1 _
           And cell.Interior.Color <> excludedColor2 _
           And cell.Interior.Color <> excludedColor3 Then
           
            If IsNumeric(cell.Value) Then total = total + cell.Value
        End If
    Next cell
    
    SumWithoutColor = total
End Function
