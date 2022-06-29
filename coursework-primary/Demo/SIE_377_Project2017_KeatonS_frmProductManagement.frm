Option Explicit

Dim rsProduct As New ADODB.Recordset
Dim cnSalesOrdersDB As New ADODB.Connection

Public Sub showProductManagementDialog(cn As ADODB.Connection)
    
    Call Initialize(cn)
    
    Me.Show
    
    Unload Me
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub lbProducts_Click()
    Dim currentProduct As Integer
    Dim retailPrice As Integer
    
    currentProduct = lbProducts.ListIndex
    rsProduct.MoveFirst
    rsProduct.Move (currentProduct)
    txtProductID = rsProduct.Fields("ProductID")
    txtProductName = rsProduct.Fields("ProductName")
    retailPrice = rsProduct.Fields("RetailPrice")
    txtRetailPrice = FormatCurrency(retailPrice)
    txtQuantityOnHand = rsProduct.Fields("QuantityOnHand")
    txtCategory = rsProduct.Fields("CategoryDescription")

End Sub




Private Sub Initialize(cn As ADODB.Connection)
    Dim queryString As String
    Dim productArray(100, 3) As String
    Dim element As Integer
    Dim retailPrice As String
    
    queryString = "SELECT * FROM Products P, Categories C WHERE P.CategoryID = C.CategoryID"
    
    ' Open the recordset created wtih the sql string
    rsProduct.Open queryString, cn
    
    With rsProduct
        element = 0
        Do Until .EOF
            productArray(element, 0) = .Fields("ProductID")
            productArray(element, 1) = .Fields("ProductName")
            element = element + 1
            .MoveNext
        Loop
    End With
    
    lbProducts.List = productArray
    lbProducts.ListIndex = 0
    
    rsProduct.MoveFirst
    txtProductID = rsProduct.Fields("ProductID")
    txtProductName = rsProduct.Fields("ProductName")
    retailPrice = rsProduct.Fields("RetailPrice")
    txtRetailPrice = FormatCurrency(retailPrice)
    txtQuantityOnHand = rsProduct.Fields("QuantityOnHand")
    txtCategory = rsProduct.Fields("CategoryDescription")

End Sub

