Sub WelcomeRF()
'A comment
'Jose Arturo Rojas Ramirez
    Dim mag As String
    Dim answer As Long
    
    mag = "Are you a student?"
    answer = MsgBox(mag, vbYesNo)
    
    If answer = vbNo Then MsgBox "Oops."
    If answer = vbYes Then MsgBox "Welcome to Class."
    
End Sub
