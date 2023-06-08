Option Explicit



Sub WriteTableContentsToWorkSheet()

    Dim rsCustomer As New ADODB.Recordset 'dimension and instantiate an object to hold records
    Dim cnSalesOrdersDB As New ADODB.Connection 'dimension and instantiate a database connections
    Dim myQueryFields() As String 'Variable to hold field names in a recordset.
    Dim mySQL As String 'Query string

    Dim i As Integer, k As Integer 'Used to keep track of rows in a worksheet and fields in a recordset
    
    mySQL = "SELECT * from Customers"
    
    'Set up the path and type of datebase, and open it
    With cnSalesOrdersDB
        .ConnectionString = "Data Source=" & ThisWorkbook.Path & "\Sales Orders.accdb"
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .Open
    End With

    ' Open the recordset created wtih the sql string
    rsCustomer.Open mySQL, cnSalesOrdersDB

    'Determine the fields returned by my query, and store the in myQueryFields
    For k = 1 To rsCustomer.Fields.Count - 1
        ReDim Preserve myQueryFields(k)
        myQueryFields(k) = rsCustomer.Fields(k).Name
        Cells(1, k).Value = rsCustomer.Fields(k).Name 'Also write a header row to a worksheet
    Next

    rsCustomer.MoveFirst 'method associated with a recordset to move to the firsCustomert record
    i = 2
    Do
        For k = 1 To rsCustomer.Fields.Count - 1
            Cells(i, k).Value = rsCustomer.Fields(myQueryFields(k)).Value 'write the value of each field in each record
        Next
        rsCustomer.MoveNext 'moves the recordset focus to the next record
        i = i + 1
    Loop Until rsCustomer.EOF 'stop at the End of File marker in the recordset
    
    rsCustomer.Close 'release the recordset memory
    cnSalesOrdersDB.Close 'release the connection memory

End Sub

Sub WriteTableProductsToWorkSheet()

    Dim rsProduct As New ADODB.Recordset 'dimension and instantiate an object to hold records
    Dim cnSalesOrdersDB As New ADODB.Connection 'dimension and instantiate a database connections
    Dim myQueryFields() As String 'Variable to hold field names in a recordset.
    Dim mySQL As String 'Query string

    Dim i As Integer, k As Integer 'Used to keep track of rows in a worksheet and fields in a recordset
    
    mySQL = "SELECT * from Products"
    
    'Set up the path and type of datebase, and open it
    With cnSalesOrdersDB
        .ConnectionString = "Data Source=" & ThisWorkbook.Path & "\Sales Orders.accdb"
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .Open
    End With

    ' Open the recordset created wtih the sql string
    rsProduct.Open mySQL, cnSalesOrdersDB

    'Determine the fields returned by my query, and store the in myQueryFields
    For k = 1 To rsProduct.Fields.Count - 1
        ReDim Preserve myQueryFields(k)
        myQueryFields(k) = rsProduct.Fields(k).Name
        Cells(1, k).Value = rsProduct.Fields(k).Name 'Also write a header row to a worksheet
    Next

    rsProduct.MoveFirst 'method associated with a recordset to move to the firsCustomert record
    i = 2
    Do
        For k = 1 To rsProduct.Fields.Count - 1
            Cells(i, k).Value = rsProduct.Fields(myQueryFields(k)).Value 'write the value of each field in each record
        Next
        rsProduct.MoveNext 'moves the recordset focus to the next record
        i = i + 1
    Loop Until rsProduct.EOF 'stop at the End of File marker in the recordset
    
    rsProduct.Close 'release the recordset memory
    cnSalesOrdersDB.Close 'release the connection memory

End Sub
