Option Explicit


Sub Main()
    Dim cnSalesOrderDB As New ADODB.Connection
 
    ' Open connection to database.
    With cnSalesOrderDB
        .ConnectionString = "Data Source=" & ThisWorkbook.Path & "\Sales Orders.accdb"
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .Open
    End With

    ' call the Main Menu
    Call frmMainMenu.ShowMainMenuDialog(cnSalesOrderDB)
    
    ' Close the connection.
    cnSalesOrderDB.Close
    Set cnSalesOrderDB = Nothing
    
End Sub

