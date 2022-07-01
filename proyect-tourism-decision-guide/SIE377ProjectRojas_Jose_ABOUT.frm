Private Sub CommandButton1_Click()
Unload Me
MENU.Show
End Sub

Sub main()
Dim OVERVIEW As Workbook
OVERVIEW = ThisWorkbook.Path & "\international_tourism_data.xlsx"
TextBox1.Value = OVERVIEW.Sheets("Overview").Range("b1").Value
TextBox2.Value = OVERVIEW.Sheets("Overview").Range("b2").Value
TextBox3.Value = OVERVIEW.Sheets("Overview").Range("b3").Value
TextBox4.Value = OVERVIEW.Sheets("Overview").Range("b4").Value
TextBox5.Value = OVERVIEW.Sheets("Overview").Range("b6").Value
TextBox6.Value = OVERVIEW.Sheets("Overview").Range("b7").Value
TextBox7.Value = OVERVIEW.Sheets("Overview").Range("b8").Value
TextBox8.Value = OVERVIEW.Sheets("Overview").Range("b9").Value

End Sub
