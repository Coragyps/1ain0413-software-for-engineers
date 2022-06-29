Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub btnRunReports_Click()
'    createChart()
    frmChartDisplay.Show
End Sub

Private Sub cbChartType_Change()

End Sub

Private Sub UserForm_Click()

End Sub

Private Sub UserForm_Initialize()
    
    ' set up Top 5 report selection as default
    optTop5 = True
    
    ' set up Top 5 report selection combo box
    cbTop5.AddItem ("By Sales")
    cbTop5.AddItem ("By Quantity")
    cbTop5.ListIndex = 0
    
    ' set up Bottom 5 report selection combo box
    cbBottom5.AddItem ("By Sales")
    cbBottom5.AddItem ("By Quantity")
    cbBottom5.ListIndex = 0
    
    ' set up chart type combo box
    cbChartType.AddItem ("Stacked Bar")
    cbChartType.AddItem ("Clustered Bar")
    cbChartType.AddItem ("3D Stacked Bar")
    cbChartType.AddItem ("3D Clustered Bar")
    cbChartType.ListIndex = 0

End Sub

Private Sub createChart()
    Workbooks.Open ThisWorkbook.Path & "\ProductOrders.xlsx"
    
    
    Workbooks("ProductOrders.xlsx").Close
End Sub
