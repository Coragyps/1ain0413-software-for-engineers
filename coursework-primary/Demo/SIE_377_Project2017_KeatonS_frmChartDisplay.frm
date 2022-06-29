

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub UserForm_Initialize()
    Dim imageFile As String
    
    imageFile = ThisWorkbook.Path & "\ChartImage.GIF"
    imgChart.Picture = LoadPicture(imageFile)
End Sub
