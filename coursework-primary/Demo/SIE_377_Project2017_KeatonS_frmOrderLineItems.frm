Option Explicit

Dim rsLineItems As New ADODB.Recordset
Dim cnSalesOrdersDB As New ADODB.Connection

Public Sub showOrderLineItemsDialog(cn As ADODB.Connection, OrderID As String)
    
    frmOrderLineItems.Caption = frmOrderLineItems.Caption & OrderID
    Call Initialize(cn, OrderID)
    
    Me.Show
    
    Unload Me

End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub Initialize(cnSalesOrdersDB As ADODB.Connection, OrderID)
    Dim queryString As String
    Dim lineItemArray(5000, 3) As String
    Dim element As Integer
    Dim quotedPrice As String
    
    queryString = "SELECT * FROM LineItems LI, Products P " _
                & "WHERE LI.ProductID = P.ProductID AND LI.OrderID = " _
                & OrderID
        
    ' Open the recordset created wtih the sql string
    rsLineItems.Open queryString, cnSalesOrdersDB
    
    With rsLineItems
        element = 0
        Do Until .EOF
            lineItemArray(element, 0) = .Fields("OrderID")
            lineItemArray(element, 1) = .Fields("ProductName")
            element = element + 1
            .MoveNext
        Loop
    End With
    
    lbLineItems.List = lineItemArray
    lbLineItems.ListIndex = 0
    
    rsLineItems.MoveFirst
    txtOrderID = rsLineItems.Fields("OrderID")
    txtProductName = rsLineItems.Fields("ProductName")
    quotedPrice = rsLineItems.Fields("QuotedPrice")
    txtQuotedPrice = FormatCurrency(quotedPrice)
    txtQuantityOrdered = rsLineItems.Fields("QuantityOrdered")

End Sub


Private Sub lbLineItems_Click()
    Dim currentLineItem As Integer
    Dim quotedPrice As String
    
    currentLineItem = lbLineItems.ListIndex
    rsLineItems.MoveFirst
    rsLineItems.Move (currentLineItem)
    
    txtOrderID = rsLineItems.Fields("OrderID")
    txtProductName = rsLineItems.Fields("ProductName")
    quotedPrice = rsLineItems.Fields("QuotedPrice")
    txtQuotedPrice = FormatCurrency(quotedPrice)
    txtQuantityOrdered = rsLineItems.Fields("QuantityOrdered")


End Sub
