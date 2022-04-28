Sub GenerateChart()
    Dim scoresChart As Chart
    Dim imagefile As String
    
    Set scoresChart = ThisWorkbook.Charts.Add
    
    On Error Resume Next
        ThisWorkbook.Charts("Employees Score Chart").Delete
    
    With scoresChart
        .Name = "Employees Score Chart"
        .HasTitle = True
        .ChartTitle = "Employee Score"
        .HasLegend = True
        .ChartType = xl3DArea
        scoresChart.SetSourceData Source:=wsData.Range("a3:F10")
        imagefile = "C:\Users\joser\My Documents\Carpeta UPC\2022-01\Software for Engineers\Lesson 14\ChartImage.GIF"
        scoresChart.Export Filename:=imagefile
        
    End With
    
End Sub
