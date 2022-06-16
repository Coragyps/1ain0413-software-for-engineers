Option Explicit

Private cnSalesOrderDB As ADODB.Connection ' local copy of the connection

Public Sub ShowMainMenuDialog(cnSalesOrder As ADODB.Connection)
    
    ' create a local copy (Private) of the connection
    Set cnSalesOrderDB = cnSalesOrder
    
    Me.Show
    
    Unload Me

End Sub

Private Sub btnChartDisplay_Click()
    ' call the Product Sales Chart Display Dialog
    Call frmChart.showProductSalesChartDisplayDialog
End Sub

Private Sub btnVendorManagement_Click()
    ' call the Vendor Management Dialog
    Call frmVendorManagement.showVendorManagementDialog(cnSalesOrderDB)
End Sub

Private Sub btnQuitApplication_Click()
    ' close the Main Menu Dialog box
    Unload Me
End Sub
