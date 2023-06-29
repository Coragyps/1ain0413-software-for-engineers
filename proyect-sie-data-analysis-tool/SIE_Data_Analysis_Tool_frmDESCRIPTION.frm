Private Sub CommandButton2_Click()
Unload Me
frmMain.Show
End Sub

Private Sub UserForm_Initialize()
Workbooks.Open ThisWorkbook.Path + "\processed_imf_inflation_data.xlsx"

TextBox1.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Overview").Range("B1")
TextBox2.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Overview").Range("B2")
TextBox3.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Overview").Range("B3")
TextBox4.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Overview").Range("B4")
TextBox5.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Overview").Range("B5")
TextBox6.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Overview").Range("B6")
TextBox7.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Overview").Range("B7")
TextBox8.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Overview").Range("B8")
End Sub
