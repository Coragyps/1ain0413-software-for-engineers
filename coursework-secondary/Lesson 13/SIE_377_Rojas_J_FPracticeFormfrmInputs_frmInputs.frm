Option Explicit

Private Cancel As Boolean

Public Function showInputsDialog(productIndex As String, region As String, shipping As String, _
isPerishable As Boolean, isFragile As Boolean, customer As String) As Boolean
    Call Initialize
    Me.Show
    If Not Cancel Then
        'capture the users inputs
        productIndex = txtProduct.Text
        If optEast.Value Then region = "East" Else region = "West"
        If optTruck.Value Then shipping = "Truck" Else shipping = "Train"
        isPerishable = chkPerish.Value
        isFragile = chkFragile
        customer = lbCustomer.Value
    End If
    showInputsDialog = Not Cancel
    Unload Me
End Function

Private Function valid() As Boolean
    valid = True
    With txtProduct
        If .Value = "" Or Not IsNumeric(.Value) Then
            MsgBox "Enter a product number from 1 to 100"
            .SetFocus
            Exit Function
        End If
        If .Value < 1 Or .Value > 100 Then
            MsgBox "Enter a product number from 1 to 100"
            .SetFocus
            Exit Function
        End If
    End With
    With lbCustomer
        If .ListIndex = -1 Then
            MsgBox "Select a customer from the list"
            .SetFocus
            Exit Function
        End If
    End With
End Function


Private Sub btnCancel_Click()
    Unload Me
    Cancel = True
End Sub

Private Sub Initialize()
    optEast.Value = True
    optTruck.Value = True
    chkFragile.Value = True
    
    Dim cell As Range
    With lbCustomer
        For Each cell In Range("a2:A28")
            .AddItem cell.Value
        Next
        .ListIndex = 0
    End With
End Sub

Private Sub btnOK_Click()
    If valid Then Me.Hide
    Cancel = False
End Sub


Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then btnCancel_Click
End Sub
