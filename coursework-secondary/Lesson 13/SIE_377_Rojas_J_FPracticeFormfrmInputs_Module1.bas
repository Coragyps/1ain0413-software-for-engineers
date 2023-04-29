Sub Main()
Dim productIndex As String, region As String, shipping As String, isPerishable As Boolean, isFragile As Boolean, customer As String
'Display the inputs form to get the user's inputs
'but quit if the user clicks the Cancel (or X) button.
frmInputs.showInputsDialog productIndex, region, shipping, isPerishable, isFragile, customer
    MsgBox "The user chose the following: " & vbCrLf _
        & "Product index: " & productIndex & vbCrLf _
        & "Region of origin: " & region & vbCrLf _
        & "Shipping mdethod: " & shipping & vbCrLf _
        & "Perishable?  " & isPerishable & vbCrLf _
        & "Fragile? " & isFragile & vbCrLf _
        & "Customer: " & customer, vbInformation, "User inputs"
        
    'The rest of the program would then act on the user's inputs
'End If
        
End Sub




