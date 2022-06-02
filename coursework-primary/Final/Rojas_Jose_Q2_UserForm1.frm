Private Sub ButtonCANCEL_Click()
    MsgBox "Thank you.", vbInformation

End Sub

Private Sub ButtonOK_Click()
    Dim num_id As String
    Dim box1 As Boolean
    Dim box2 As Boolean
    num_id = TextBox1.Value
    box1 = CheckBox1.Value
    box2 = CheckBox2.Value
    If num_id = "" Then
        MsgBox "Missing Employee ID", vbExclamation
    Else
        MsgBox "The user entered:" & vbNewLine & "Employee ID: " & num_id & vbNewLine & "Annual Review: " & box1 & vbNewLine & "401K Contribution: " & box2, vbInformation
    End If
End Sub
