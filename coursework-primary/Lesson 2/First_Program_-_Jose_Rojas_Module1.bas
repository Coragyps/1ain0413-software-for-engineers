Sub CountingHighSales()
    'Jose A. Rojas Ramirez
    
    Dim i As Integer
    Dim j As Integer
    Dim nHigh As Integer
    Dim Cutoff As Currency
    
    Cutoff = InputBox("What sales values do you want to check for?")
    For j = 1 To 6
        nHigh = 0
        For i = 1 To 36
            If wsData.Range("Sales").Cells(i, j) >= Cutoff Then _
                nHigh = nHigh + 1
            Next i
            MsgBox "For region " & j & ", sales were above " & Format(Cutoff, "$0,000") _
                & " on " & nHigh & " of the 36 months."
        Next j
        
End Sub
