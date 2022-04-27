
Private cancel As Boolean

Public Function showInputsDialog(productIndex As String, region As String, shipping As String, _
isPerishable As Boolean, isFragile As Boolean, customer As String) As Boolean
    Me.Show
    If Not cancel Then
        'capture the users inputs
        productIndex = txtProduct.Text
        If optEast.Value Then region = "East" Else region = "West"
        If optTruck.Value Then shipping = "Truck" Else shipping = "Train"
        isPerishable = chkPerish.Value
        isFragile = chkFragile
    customer = lbCustomer.Value
        End If
    showInputsDialog = Not cancel
    Unload Me
End Function

Private Sub btnCancel_Click()
    Unload Me
    End
End Sub

Private Sub btnOK_Click()
    With txtProduct
        If .Value = "" Or Not IsNumeric(.Value) Then
            MsgBox "Enter a product number from 1 to 100"
            .SetFocus
            Exit Sub
        End If
        If .Value < 1 Or .Value > 100 Then
            MsgBox "Enter a product number from 1 to 100"
            .SetFocus
            Exit Sub
        End If
    End With
    With lbCustomer
        If .ListIndex = -1 Then
            MsgBox "Select a customer from the list"
            .SetFocus
            Exit Sub
        End If
    End With
    
    Me.Hide
    cancel = False
End Sub

Private Sub UserForm_Initialize()
    Dim cell As Range
    
    txtProduct.Value = ""
    optEast.Value = True
    optTruck.Value = True
    chkPerish.Value = False
    chkFragile.Value = True
    
    With lbCustomer
        For Each cell In Range("CustomerList")
            .AddItem cell.Value
        Next
        .ListIndex = 0
    End With
End Sub
