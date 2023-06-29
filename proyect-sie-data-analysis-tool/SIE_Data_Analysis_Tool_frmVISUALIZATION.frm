Private Sub CommandButton1_Click()
Me.Hide
frmCHART(Box1.Value).Show
End Sub

Private Sub CommandButton2_Click()
Dim chart__object As ChartObject
Dim chartimage As chart

Unload Me
frmMain.Show
End Sub

Private Sub OptionButton1_Click()
Box1.Clear
Box1.AddItem "Stacked Column"
Box1.AddItem "Stacked Bar"
Box1.AddItem "Stacked Area"
End Sub

Private Sub OptionButton2_Click()
Box1.Clear
Box1.AddItem "Clustered Column"
Box1.AddItem "Stacked Column"
Box1.AddItem "Clustered Bar"
End Sub

Private Sub UserForm_Initialize()
Box1.AddItem "Stacked Column"
Box1.AddItem "Stacked Bar"
Box1.AddItem "Stacked Area"
End Sub

