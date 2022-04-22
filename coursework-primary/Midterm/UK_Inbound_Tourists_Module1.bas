Sub problemone()
        Dim nturistas() As Single
        Dim myear As String
        Dim total As Integer
        Dim i As Integer
        Dim mvalor As Single
        Dim mpos As Integer
        
        'contar
        With Range("B2")
            total = Range("B2", .End(xlDown)).Rows.Count
            ReDim nturistas(total)
            mvalor = 0
        End With
        
        For i = 1 To total
        
            nturistas(i) = Range("B" & i + 1).Value
            Range("B" & i + 1).Font.Color = vbBlack
            Range("A" & i + 1).Font.Color = vbBlack
            
                If nturistas(i) > mvalor Then
                    mvalor = nturistas(i)
                    mpos = i + 1
                    myear = Range("A" & i + 1).Value
                End If
        
        Next
        
        Sheet1.Range("A" & mpos).Value = myear
        Sheet1.Range("A" & mpos).Offset(0, 1).Value = mvalor
        Range("A" & mpos).Font.Color = vbRed
        Range("A" & mpos).Offset(0, 1).Font.Color = vbRed
        
End Sub
