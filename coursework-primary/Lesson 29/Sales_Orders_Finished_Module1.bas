Option Explicit

Sub Main()
    Dim cn As New ADODB.Connection
    Dim productID As Integer
    Dim productName As String
    
    ' Delete any previous results.
    wsOrders.Range("B1") = ""
    With wsOrders.Range("A3")
        Range(.Offset(1, 0), .Offset(1, 4).End(xlDown)).ClearContents
    End With
    
    ' Open connection to database.
    With cn
        .ConnectionString = "Data Source=" & "C:\Users\RFELIXC\OneDrive - Universidad Peruana de Ciencias\IN413-Software para Ingenería\2021-01\Material\Example Files\Chapter 14\Sales Orders.mdb"
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .Open
    End With
    
    ' This is set up so that GetOrderInfo is called only if the user
    ' doesn't cancel from the Products form.
    If frmProducts.ShowProductsDialog(cn, productID, productName) Then
        Call GetOrderInfo(cn, productID, productName)
    End If
    
    ' Close the connection.
    cn.Close
    Set cn = Nothing
    
    wsOrders.Range("A2").Select
End Sub

Sub GetOrderInfo(cn As ADODB.Connection, productID As Integer, productName As String)
    Dim rs As New ADODB.Recordset
    Dim SQL As String
    Dim rowCount As Integer
    Dim topCell As Range
        
    Range("B1").Value = productName
    Set topCell = wsOrders.Range("A3")
    
    ' Define SQL statement to get order info for selected product.
    SQL = "SELECT O.OrderID, O.OrderDate, L.QuantityOrdered, " _
        & "L.QuotedPrice, L.QuantityOrdered * L.QuotedPrice AS ExtendedPrice " _
        & "FROM Orders O INNER JOIN LineItems L ON O.OrderID = L.OrderID " _
        & "WHERE L.ProductID =" & productID & " " _
        & "ORDER BY O.OrderDate, O.OrderID"
    
    ' Run the query and use results to fill Orders sheet.
    With rs
        .Open SQL, cn
        rowCount = 0
        Do While Not .EOF
            rowCount = rowCount + 1
            topCell.Offset(rowCount, 0).Value = .Fields("OrderID")
            topCell.Offset(rowCount, 1).Value = .Fields("OrderDate")
            topCell.Offset(rowCount, 2).Value = .Fields("QuotedPrice")
            topCell.Offset(rowCount, 3).Value = .Fields("QuantityOrdered")
            topCell.Offset(rowCount, 4).Value = .Fields("ExtendedPrice")
            .MoveNext
        Loop
        .Close
    End With
    Set rs = Nothing
End Sub
