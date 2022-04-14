Option Explicit

Sub ReverseOrder()
    Dim employee() As String
    Dim ssn() As String
    Dim nEmployees As Integer
    Dim i As Integer
    
    With Range("A1")
        nEmployees = Range(.Offset(1, 0), .End(xlDown)).Rows.Count
        
        ReDim employee(1 To nEmployees)
        ReDim ssn(1 To nEmployees)
        
        For i = 1 To nEmployees
            employee(i) = .Offset(i, 0).Value
            ssn(i) = .Offset(i, 1).Value
        Next
        
    End With
    
    With Range("D1")
        
        For i = 1 To nEmployees
            .Offset(i, 0) = employee(nEmployees - i + 1)
            .Offset(i, 1) = ssn(nEmployees - i + 1)
        Next i
        
    End With
    
    
End Sub
