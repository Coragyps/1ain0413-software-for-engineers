Option Explicit

Dim rsCustomer As New ADODB.Recordset
Dim cnSalesOrdersDB As New ADODB.Connection

Public Sub showCustomerManagementDialog(cn As ADODB.Connection)
    Call Initialize(cn)
    Me.Show
'    If Not cancel Then
'        productID = lbProducts.List(lbProducts.ListIndex, 0)
'        productName = lbProducts.List(lbProducts.ListIndex, 1)
'    End If
'    ShowProductsDialog = Not cancel
    Unload Me
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub lbProducts_Click()
    Dim currentCustomer As Integer

    currentCustomer = lbProducts.ListIndex
    rsCustomer.MoveFirst
    rsCustomer.Move (currentCustomer)
    txtCustomerID = rsCustomer.Fields("CustomerID")
    txtFirstName = rsCustomer.Fields("CustFirstName")
    txtLastName = rsCustomer.Fields("CustLastName")
    txtCustStreetAddress = rsCustomer.Fields("CustStreetAddress")
    txtCity = rsCustomer.Fields("CustCity")
    txtState = rsCustomer.Fields("CustState")
    txtZipCode = rsCustomer.Fields("CustZipCode")
    txtAreaCode = rsCustomer.Fields("CustAreaCode")
    txtPhone = rsCustomer.Fields("CustPhoneNumber")
End Sub




Private Sub Initialize(cn As ADODB.Connection)
    Dim queryString As String
    Dim customerArray(100, 3) As String
    Dim element As Integer
    
    queryString = "SELECT * FROM Customers"
    
    'Set up the path and type of datebase, and open it
    With cnSalesOrdersDB
        .ConnectionString = "Data Source=" & ThisWorkbook.Path & "\Sales Orders.mdb"
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .Open
    End With

    ' Open the recordset created wtih the sql string
    rsCustomer.Open queryString, cnSalesOrdersDB
    
    With rsCustomer
        element = 0
        Do Until .EOF
            customerArray(element, 0) = .Fields("CustomerID")
            customerArray(element, 1) = .Fields("CustFirstName")
            customerArray(element, 2) = .Fields("CustLastName")
            element = element + 1
            .MoveNext
        Loop
    End With
    
    lbProducts.List = customerArray
    lbProducts.ListIndex = 0
    
    rsCustomer.MoveFirst
    txtCustomerID = rsCustomer.Fields("CustomerID")
    txtFirstName = rsCustomer.Fields("CustFirstName")
    txtLastName = rsCustomer.Fields("CustLastName")
    txtCustStreetAddress = rsCustomer.Fields("CustStreetAddress")
    txtCity = rsCustomer.Fields("CustCity")
    txtState = rsCustomer.Fields("CustState")
    txtZipCode = rsCustomer.Fields("CustZipCode")
    txtAreaCode = rsCustomer.Fields("CustAreaCode")
    txtPhone = rsCustomer.Fields("CustPhoneNumber")

End Sub
