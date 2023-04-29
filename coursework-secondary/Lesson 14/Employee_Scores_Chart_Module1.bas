Sub GenerateChart()
    Dim score_chart As Chart
    Dim image_file As String
    
    Set score_chart = ThisWorkbook.Charts.Add
    On Error Resume Next
        ThisWorkbook.Charts("Employees Scores Chart").Delete
    
    With score_chart
        .Name = "Employees Scores Chart"
        .HasLegend = True
        .ChartType = xl3DArea
        .SetSourceData Source:=wsData.Range("a3:f10")
        
        image_file = ThisWorkbook.Path & "\ChartImage.GIF"
        .Export Filename:=image_file
    End With
End Sub
