Option Explicit
'Jose A. Rojas R.

Sub Lesson4JoseRojas()
    Dim firstName As String
    Dim lastName As String
    Dim nMiles As Integer
    Dim milesPerGalon As Single
    Dim avgPrice As Currency
    Dim tripCost As Currency
    
    firstName = InputBox("What's your first name?")
    lastName = InputBox("What is your last name?")
    nMiles = InputBox("How many miles have you traveled on a recent trip?")
    milesPerGalon = InputBox("How many average miles per galon did you get in the trip?")
    avgPrice = InputBox("What is the average cost?")
    
    tripCost = (nMiles / milesPerGalon) * avgPrice
    
    MsgBox firstName & " " & lastName & " traveled " & nMiles & " miles, got " _
    & milesPerGalon & " miles per gallon on average, and paid $" & avgPrice _
    & " per gallon on average, and paid approximately $" & tripCost & " for gas on the trip."

End Sub


