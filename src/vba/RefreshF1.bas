Attribute VB_Name = "RefreshF1"
Public Sub WriteF1AfterDelay()

    On Error Resume Next

    ThisWorkbook.Sheets("Imported Final Profitability").Range("F1").Value = 1

End Sub
