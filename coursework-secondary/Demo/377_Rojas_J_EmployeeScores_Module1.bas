Option Explicit

Sub EmployeeScores()
    'jose arturo rojas
    
    'a
    Range("a1").Font.Bold = True
    Range("a1").Font.Size = 14
    
    'b
    Range("a3:f3").Font.Bold = True
    Range("a3:f3").Font.Italic = True
    Range("a3:f3").HorizontalAlignment = xlRight
    
    'c
    Range("a4:a21").Font.Color = RGB(0, 0, 255)
    'c part d
    Range("b4:f21").Interior.Color = RGB(192, 192, 192)
        
    'd
    Range("a22") = "Averages"
    Range("a22").Font.Bold = True
    
    'e
    Range("b22").Formula = "=average(b4:b21)"
    'copy
    Range("b22").Select
    Selection.Copy
    Range("c22:f22").PasteSpecial xlPasteFormulas
    Range("b22:f22").Select
    Selection.NumberFormat = "0.00"
    
End Sub
