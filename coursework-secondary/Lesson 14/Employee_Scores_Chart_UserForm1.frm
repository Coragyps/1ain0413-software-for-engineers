Option Explicit
Private Sub btnCreateChart_Click()
    Dim image_file As String
    Call GenerateChart
    image_file = ThisWorkbook.Path & "\ChartImage.GIF"
    imgChart.Picture = LoadPicture(image_file)
End Sub
