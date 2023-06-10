Option Explicit



Sub WriteTableContentsToWorkSheet()

    Dim rsCustomer As New ADODB.Recordset 'dimension and instantiate an object to hold records
    Dim cnSalesOrdersDB As New ADODB.Connection 'dimension and instantiate a database connections
    Dim myQueryFields() As String 'Variable to hold field names in a recordset.
    Dim mySQL As String 'Query string
    Dim my_worksheet As Worksheet
    Dim i As Integer, k As Integer 'Used to keep track of rows in a worksheet and fields in a recordset
    Dim pathname As String
    
    ' Create a worksheet for the data
    Set my_worksheet = ThisWorkbook.Sheets.Add()
    my_worksheet.Name = "My Worksheet4"
    
    mySQL = "SELECT * from Customers"
    
    pathname = FolderPicker()
    
    'Set up the path and type of datebase, and open it
    With cnSalesOrdersDB
        .ConnectionString = "Data Source=" & pathname & "\Sales Orders.accdb"
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .Open
    End With

    ' Open the recordset created wtih the sql string
    rsCustomer.Open mySQL, cnSalesOrdersDB

    'Determine the fields returned by my query, and store the in myQueryFields
    For k = 1 To rsCustomer.Fields.Count - 1
        ReDim Preserve myQueryFields(k)
        myQueryFields(k) = rsCustomer.Fields(k).Name
        my_worksheet.Cells(1, k).Value = rsCustomer.Fields(k).Name 'Also write a header row to a worksheet
    Next

    rsCustomer.MoveFirst 'method associated with a recordset to move to the firsCustomert record
    i = 2
    Do
        For k = 1 To rsCustomer.Fields.Count - 1
            my_worksheet.Cells(i, k).Value = rsCustomer.Fields(myQueryFields(k)).Value 'write the value of each field in each record
        Next
        rsCustomer.MoveNext 'moves the recordset focus to the next record
        i = i + 1
    Loop Until rsCustomer.EOF 'stop at the End of File marker in the recordset
    
    rsCustomer.Close 'release the recordset memory
    cnSalesOrdersDB.Close 'release the connection memory

End Sub

Function FolderPicker() As String

    Dim fd As Office.FileDialog
    Dim pathname As String
    Dim notCancel As Boolean ' This lets you select a folder. It gives you access to
        ' the path name of the selected folder. S
        
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    
    With fd
        notCancel = .Show
        If notCancel Then
            pathname = .SelectedItems(1)
            'MsgBox "The selected folder is " & pathname, vbInformation
        End If
    End With
    
    FolderPicker = pathname
End Function
