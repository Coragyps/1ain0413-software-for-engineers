Private Sub btnCLOSE_Click()
Unload Me
frmMain.Show
End Sub


Private Sub UserForm_Initialize()
Workbooks.Open ThisWorkbook.Path + "\processed_imf_inflation_data.xlsx"
Dim i As Range

For Each i In Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("B1:F1")
    listbox1.AddItem (i.Value)
Next
End Sub


Private Sub listbox1_change()
Dim i As Integer
Dim j As Integer
listbox2.ColumnWidths = "150;150;150"

listbox2.Clear
j = 0
For i = 2 To 44
    listbox2.AddItem Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("A" & i).Value
    listbox2.List(j, 1) = listbox1.Value
    If listbox1.Value = "United Kingdom" Then
        listbox2.List(j, 2) = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("B" & i).Value
    ElseIf listbox1.Value = "France" Then
        listbox2.List(j, 2) = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("C" & i).Value
    ElseIf listbox1.Value = "Germany" Then
        listbox2.List(j, 2) = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("D" & i).Value
    ElseIf listbox1.Value = "Italy" Then
        listbox2.List(j, 2) = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("E" & i).Value
    ElseIf listbox1.Value = "Spain" Then
        listbox2.List(j, 2) = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("F" & i).Value
    End If
    j = j + 1
Next
End Sub

Private Sub listbox2_change()
txt1.Value = listbox2.Value
txt2.Value = listbox1.Value
Dim k As Integer

k = txt1.Value - 1978
If listbox1.Value = "United Kingdom" Then
    txt3.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("B" & k).Value
ElseIf listbox1.Value = "France" Then
    txt3.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("C" & k).Value
ElseIf listbox1.Value = "Germany" Then
    txt3.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("D" & k).Value
ElseIf listbox1.Value = "Italy" Then
    txt3.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("E" & k).Value
ElseIf listbox1.Value = "Spain" Then
    txt3.Value = Workbooks("processed_imf_inflation_data.xlsx").Sheets("Data").Range("F" & k).Value
End If

End Sub
