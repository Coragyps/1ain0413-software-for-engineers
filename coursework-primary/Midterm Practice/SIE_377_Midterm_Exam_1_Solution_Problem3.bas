Sub Problem3()

    Dim nQuarters As Integer
    
    ' Count the number of quarters (dynamic source data)
    With Range("a1")
        nQuarters = Range(.Offset(1, 0), .End(xlDown)).Rows.Count
    End With
    
    With Range("B1")
        ' Step through each data item (quarterly production) to determine year level
        For i = 1 To nQuarters
            
            ' Set up first and second quarter for comparison
            firstQuarter = .Offset(i, 0).Value
            secondQuarter = .Offset(i + 1, 0).Value
            
            ' Set the second quarterly results as RED
            If firstQuarter > secondQuarter Then
                .Offset(i + 1, 0).Font.Color = vbRed
            End If
        Next
    End With
End Sub
