Option Explicit

Dim rsVendor As New ADODB.Recordset

Public Sub showVendorManagementDialog(cnSalesOrderDB As ADODB.Connection)

    ' load the vendor recordset
    Call getVendors(cnSalesOrderDB)
    
    ' whow this dialog
    Me.Show
    
    ' close this dialog
    Unload Me

End Sub

Private Sub btnCancel_Click()
    ' close this dialog
    Unload Me
End Sub

Private Sub getVendors(cnSalesOrderDB As ADODB.Connection)
    Dim queryString As String
    Dim vendorArray(1000, 3) As String
    Dim element As Integer
    
    ' initialize the SQL query
    queryString = "SELECT * FROM Vendors"
    
    ' Open the recordset created wtih the sql string
    rsVendor.Open queryString, cnSalesOrderDB
    
    ' load the array that will load the listbox
    With rsVendor
        element = 0
        Do Until .EOF
            vendorArray(element, 0) = .Fields("VendorID").Value
            vendorArray(element, 1) = .Fields("VendName").Value
            element = element + 1
            .MoveNext
        Loop
    End With
    
   ' load the listbox
    lbVendors.List = vendorArray
    lbVendors.ListIndex = 0
    
    ' move to the first record in the recordset
    rsVendor.MoveFirst
    txtVendorID = rsVendor.Fields("VendorID").Value
    txtVendorName = rsVendor.Fields("VendName").Value
    txtStreetAddress = rsVendor.Fields("VendStreetAddress").Value
    txtVendorCity = rsVendor.Fields("VendCity").Value

End Sub


Private Sub lbVendors_Click()
    Dim currentVendor As Integer

    ' get the vendor record that is currently highlighted in the listbox
    currentVendor = lbVendors.ListIndex
    rsVendor.MoveFirst
    ' move to the currently selected vendor record
    rsVendor.Move (currentVendor)
    
    ' load the data into the text boxes for this record
    txtVendorID = rsVendor.Fields("VendorID").Value
    txtVendorName = rsVendor.Fields("VendName").Value
    txtStreetAddress = rsVendor.Fields("VendStreetAddress").Value
    txtVendorCity = rsVendor.Fields("VendCity").Value

End Sub


