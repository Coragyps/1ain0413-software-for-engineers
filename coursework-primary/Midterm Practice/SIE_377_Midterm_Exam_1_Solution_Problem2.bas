Sub Problem2()
    Dim salesChart As Chart
    Dim wsSales As Worksheet
    Dim salesSeries As Series
    Dim salesData As SeriesCollection
        
    ' Delete the old chart (if there is one).
    On Error Resume Next
        ThisWorkbook.Charts("Problem 2 Product Sales").Delete
 
    ' Set up the wsPrices variable to access the external workbook Records.xlsx
    Set wsSales = Worksheets("Problem 1")
    
    ' Add the Stock Prices chart sheet
    Set salesChart = ThisWorkbook.Charts.Add
    
    With salesChart
        .Name = "Problem 2 Product Sales"
        .HasLegend = True
        .ChartType = xl3DBarClustered
        salesChart.SetSourceData Source:=wsSales.Range("A1:E5")
    End With


End Sub
