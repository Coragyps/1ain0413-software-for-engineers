Private Sub CommandButton2_Click()
Unload Me
frmVISUALIZATION.Show
End Sub

Private Sub UserForm_Initialize()
container.Picture = LoadPicture(ThisWorkbook.Path + "\MainMenuImage.jpg")
End Sub
