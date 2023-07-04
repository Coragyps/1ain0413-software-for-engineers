Option Explicit ' Must declare (diminsion) all variables before using

' Declare this file's global variables
Dim productArray(100, 3) As String
Dim numProducts As Integer

Sub Main()
    Dim cnSalesOrderDB As New ADODB.Connection
 
    ' Open connection to database
    With cnSalesOrderDB
        .ConnectionString = "Data Source=" & ThisWorkbook.Path & "\Sales Orders.accdb"
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .Open
    End With

    ' get a recordset containing product and vendor names
    Call getProducts(cnSalesOrderDB)
    ' create a new worksheet, name it, and fill it with the product and vendor names
    Call fillProductSheet
    
    ' Close the connection.
    cnSalesOrderDB.Close
    Set cnSalesOrderDB = Nothing
    
End Sub

Private Sub getProducts(cnSalesOrderDB As ADODB.Connection)
    Dim queryString As String
    Dim element As Integer
    Dim numRecords As Integer
    Dim rsProducts As New ADODB.Recordset
    

    ' Build the sql string
    queryString = "SELECT Products.ProductName, Categories.CategoryDescription, Products.RetailPrice "
    queryString = queryString & "FROM Products, Categories WHERE Categories.CategoryID = Products.CategoryID "
    queryString = queryString & "ORDER BY Products.RetailPrice;"
    
    ' Open the recordset created with the sql string
    rsProducts.Open queryString, cnSalesOrderDB
    
    ' Read the recordset elements into an array
    With rsProducts
        ' iterator for the array
        element = 0
        Do Until .EOF   ' Read each record until the end of the returned recordset
            productArray(element, 0) = .Fields("ProductName")
'*** Fixed Field to CategoryDescription instead of writing the Product Name in both columns
            productArray(element, 1) = .Fields("ProductName")
'*** Fixed Field to RetailPrice instead of ProductName
            productArray(element, 2) = .Fields("ProductName")
            element = element + 1
            .MoveNext
        Loop
    End With
        
    ' Set global variable for number of products
    numProducts = element
    
End Sub

Private Sub fillProductSheet()
    Dim wsProduct As Worksheet
    Dim element As Integer

    ' Make top line (Column Headers) bold
    wsProblem1.Range("A1:C1").Font.Bold = True
    
    With wsProduct.Range("A1")
        ' Set the column headers
        .Rows.Font.Name = "Calibri"
        .ColumnWidth = 35
        .Offset(0, 0).Value = "ProductName"
        .Offset(0, 1).Value = "CategoryDescription"
        .Offset(0, 2).Value = "RetailPrice"
        
        ' Set the worksheet title
        wsProduct.Name = "Products"
  
        ' Set each row with the record values
        For element = 0 To numProducts
'*** Fixed element problem with writing over the column headers
            .Offset(element, 0).Value = productArray(element, 0)
            .Offset(element + 1, 1).Value = productArray(element, 1)
            .Offset(element + 1, 2).Value = productArray(element, 2)
        Next
    End With

End Sub


