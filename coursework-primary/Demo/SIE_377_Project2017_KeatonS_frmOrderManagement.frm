Option Explicit

Dim rsOrder As New ADODB.Recordset
Dim cnSalesOrdersDB As New ADODB.Connection

Public Sub showOrderManagementDialog(cn As ADODB.Connection)

    Call Initialize(cn)
    
    Me.Show
    
    Unload Me

End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub Initialize(cn As ADODB.Connection)
    Dim queryString As String
    Dim orderArray(1000, 3) As String
    Dim element As Integer
    
    queryString = "SELECT * FROM Orders O, Customers C where O.CustomerID = C.CustomerID"
    
    'Set up the path and type of datebase, and open it
    With cnSalesOrdersDB
        .ConnectionString = "Data Source=" & ThisWorkbook.Path & "\Sales Orders.mdb"
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .Open
    End With

    ' Open the recordset created wtih the sql string
    rsOrder.Open queryString, cnSalesOrdersDB
    
    With rsOrder
        element = 0
        Do Until .EOF
            orderArray(element, 0) = .Fields("OrderID")
            orderArray(element, 1) = .Fields("CustFirstName")
            orderArray(element, 2) = .Fields("CustLastName")
            element = element + 1
            .MoveNext
        Loop
    End With
    
    lbOrders.List = orderArray
    lbOrders.ListIndex = 0
    
    rsOrder.MoveFirst
    txtOrderID = rsOrder.Fields("OrderID")
    txtFirstName = rsOrder.Fields("CustFirstName")
    txtLastName = rsOrder.Fields("CustLastName")
    txtOrderDate = rsOrder.Fields("OrderDate")
    txtShipDate = rsOrder.Fields("ShipDate")

End Sub

Private Sub btnViewOrder_Click()
    Call frmOrderLineItems.showOrderLineItemsDialog(cnSalesOrdersDB, txtOrderID)
End Sub

Private Sub lbOrders_Click()
    Dim currentOrder As Integer

    currentOrder = lbOrders.ListIndex
    rsOrder.MoveFirst
    rsOrder.Move (currentOrder)
    
    txtOrderID = rsOrder.Fields("OrderID")
    txtFirstName = rsOrder.Fields("CustFirstName")
    txtLastName = rsOrder.Fields("CustLastName")
    txtOrderDate = rsOrder.Fields("OrderDate")
    txtShipDate = rsOrder.Fields("ShipDate")

End Sub

