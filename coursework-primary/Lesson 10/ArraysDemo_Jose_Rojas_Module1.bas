Option Base 1


Sub DynamicArrayDemo()
    Dim employee() As String    'an array of employees
    Dim nEmployees As Integer   'number of employees
    
    With Range("A1")
        nEmployees = Range(.Offset(1, 0), .End(xlDown)).Rows.Count
        'nEmployees = Range("Employees").Count   'get the count from the named range
        ReDim employee(1 To nEmployees)         're-dimension the array to the correct count
    End With

    'code to show you displaying a single element from the array
    MsgBox "The number of employees in the array is " & nEmployees, vbInformation
   
End Sub


Sub DynamicArrayDemo2()
    Dim employee() As String    'an array of employees
    Dim nEmployees As Integer   'number of employees
    Dim i As Integer
    
    With Range("A1")
        nEmployees = Range(.Offset(1, 0), .End(xlDown)).Rows.Count
        
        ReDim employee(1 To nEmployees)
        For i = 1 To nEmployees
            employee(i) = .Offset(i, 0).Value
            MsgBox "The name of employee " & i & " is " & employee(i), vbInformation
        Next
    End With
End Sub


