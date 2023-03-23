Sub countHighSales()
    Dim i As Integer
    Dim j As Integer
    Dim nHigh As Integer
    Dim cuttOff As Currency
    
    cutoff = InputBox("What sales value do you want to check for?")
    For j = 1 To 6
        nHigh = 0
        For i = 1 To 36
        If wsData.Range("Sales").Cells(i, j) >= cutoff Then nHigh = nHigh + 1
        Next i
        MsgBox "For region " & j
        Next j
    
End Sub
