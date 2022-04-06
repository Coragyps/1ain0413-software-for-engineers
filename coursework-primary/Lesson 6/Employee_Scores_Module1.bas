Option Explicit

Sub EmployeesScores()

    'Step A - font to bold and size 14
    Range("A1").Font.Bold = True
    Range("A1").Font.Size = 14
    
    'Step B - Boldface and italice headings and change horizontal alg. to the right
    Range("A3:F3").Font.Bold = True
    Range("A3:F3").Font.Italic = True
    Range("A3:F3").HorizontalAlignment = xlRigth
    
    
    
End Sub
