Private Sub Cancel_Click()
    MsgBox "Thank You", vbInformation
End Sub

Private Sub ok_Click()
    MsgBox "The User Entered:" & vbCrLf & "Company: " & ListBox1.Value & vbCrLf & "Brief Summary: " & Summary.Value & vbCrLf & "Show Details: " & Detail.Value & vbCrLf & "Distribute: " & CheckBox1.Value, vbInformation
End Sub

Private Sub UserForm_Initialize()
    Dim last As Integer
    last = 1 + Range("a2", Range("a2").End(xlDown)).Count
    
    Summary = True
    Detail = False
    CheckBox1 = False
    
    ListBox1.RowSource = "a2:a" & last
    
End Sub
