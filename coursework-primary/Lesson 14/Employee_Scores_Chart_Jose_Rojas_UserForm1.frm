Private Sub btnCreate_Click()
    Dim imagefile As String
    Call GenerateChart
    
    imagefile = "C:\Users\joser\My Documents\Carpeta UPC\2022-01\Software for Engineers\Lesson 14\ChartImage.GIF"
    ImgChart.Picture = LoadPicture(imagefile)
    
End Sub
