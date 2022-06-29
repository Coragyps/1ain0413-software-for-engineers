Option Explicit

Private cnSalesOrderDB As ADODB.Connection
Private cancel As Boolean
Private buttonSelected As String

Public Sub ShowMainMenuDialog(cnSalesOrder As ADODB.Connection)
    
    Set cnSalesOrderDB = cnSalesOrder
    
    Me.Show
    
    Unload Me

End Sub

Private Sub btnCustomerManagement_Click()
    Call frmCustomerManagement.showCustomerManagementDialog(cnSalesOrderDB)
End Sub

Private Sub btnOrderManagement_Click()
    Call frmOrderManagement.showOrderManagementDialog(cnSalesOrderDB)
End Sub

Private Sub btnProductManagement_Click()
    Call frmProductManagement.showProductManagementDialog(cnSalesOrderDB)
End Sub

Private Sub btnReports_Click()
    frmReports.Show
End Sub

Private Sub btnQuitApplication_Click()
    Unload Me
End Sub



Private Sub Initialize(cn As ADODB.Connection)
    Dim rsProducts As New ADODB.Recordset
    Dim rowCount As Integer, SQL As String
    Dim productArray(100, 2) As Variant ' Assume no more than 100 products.
    
    ' Populate the two-column list box with items from the recordset.
    SQL = "SELECT ProductID, ProductName FROM Products"
    rsProducts.Open SQL, cn
    rowCount = 0
    With rsProducts
        Do Until .EOF
            productArray(rowCount, 0) = .Fields("ProductID")
            productArray(rowCount, 1) = .Fields("ProductName")
            rowCount = rowCount + 1
            .MoveNext
        Loop
    End With
    lbProducts.List = productArray
    lbProducts.ListIndex = 0
    rsProducts.Close
    Set rsProducts = Nothing
End Sub



