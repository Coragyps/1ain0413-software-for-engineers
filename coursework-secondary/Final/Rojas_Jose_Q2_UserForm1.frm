Option Explicit

Private Sub btn1_Click()
Dim a As Integer
MsgBox "The user selected " & ListBox1.Value & " " & ListBox1.List(ListBox1.ListIndex, 1), vbInformation, "User Selection"
End Sub

Private Sub CommandButton1_Click()
Unload Me
End Sub

Private Sub UserForm_Initialize()
ListBox1.ColumnCount = 2
Call Main
ListBox1.List = Range("a1:b27").Value
ListBox1.Selected(0) = True
End Sub

Sub Main()
    Dim connSalesOrderDB As New ADODB.Connection
 
    ' Open connection to database
    With connSalesOrderDB
        .ConnectionString = "Data Source=" & ThisWorkbook.Path & "\Sales Orders.accdb"
        .Provider = "Microsoft.ACE.OLEDB.12.0"
        .Open
    End With

    ' get a recordset containing product and vendor names
    Call fillwithdata(connSalesOrderDB)

    connSalesOrderDB.Close
    Set connSalesOrderDB = Nothing
    
End Sub

Private Sub fillwithdata(connSalesOrderDB As ADODB.Connection)
    Dim query As String
    Dim number As Integer
    Dim rsProducts As New ADODB.Recordset
    Dim iterator As Integer
    Dim productArray(100, 2) As String
    Dim numCustomers As Integer
    

    'querry sql
    query = "SELECT Customers.[CustFirstName], Customers.[CustLastName]"
    query = query & "FROM Customers "
    
    rsProducts.Open query, connSalesOrderDB
    
    With rsProducts
        number = 0
        Do Until .EOF
            productArray(number, 0) = .Fields("CustFirstName")
            productArray(number, 1) = .Fields("CustLastName")
            number = number + 1
            .MoveNext
        Loop
    End With
    numCustomers = number
    With Sheet1.Range("A1")
        number = 0
        ' Set each row with the record values
        For number = 0 To numCustomers
'*** Fixed element problem with writing over the column headers
            .Offset(number, 0).Value = productArray(number, 0)
            .Offset(number, 1).Value = productArray(number, 1)
        Next
    End With
    
End Sub
