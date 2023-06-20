Option Explicit

Private cancel As Boolean

Public Function ShowProductsDialog(cn As ADODB.Connection, _
        productID As Integer, productName As String) As Boolean
    Call Initialize(cn)
    Me.Show
    If Not cancel Then
        productID = lbProducts.List(lbProducts.ListIndex, 0)
        productName = lbProducts.List(lbProducts.ListIndex, 1)
    End If
    ShowProductsDialog = Not cancel
    Unload Me
End Function

Private Sub Initialize(cn As ADODB.Connection)
    Dim rs As New ADODB.Recordset
    Dim rowCount As Integer, SQL As String
    Dim productArray(100, 2) As Variant ' Assume no more than 100 products.
    
    ' Populate the two-column list box with items from the recordset.
    SQL = "SELECT ProductID, ProductName FROM Products"
    rs.Open SQL, cn
    rowCount = 0
    With rs
        Do Until .EOF
            productArray(rowCount, 0) = .Fields("ProductID")
            productArray(rowCount, 1) = .Fields("ProductName")
            rowCount = rowCount + 1
            .MoveNext
        Loop
    End With
    lbProducts.List = productArray
    lbProducts.ListIndex = 0
    rs.Close
    Set rs = Nothing
End Sub

Private Sub cmdOK_Click()
    Me.Hide
    cancel = False
End Sub

Private Sub cmdCancel_Click()
    Me.Hide
    cancel = True
End Sub

Private Sub UserForm_QueryClose(cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then cmdCancel_Click
End Sub
