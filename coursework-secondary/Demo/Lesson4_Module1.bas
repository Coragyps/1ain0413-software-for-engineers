Option Explicit

Sub Lesso4()
    'jose rojas
    
    Dim firstName As String
    Dim lastName As String
    Dim nMiles As Integer
    Dim milesPerGallon As Single
    Dim avgPrice As Currency
    Dim tripCost As Currency
    
    firstName = InputBox("What's your first name?")
    lastName = InputBox("What's your last name?")
    nMiles = InputBox("How many miles have you travel?")
    milesPerGallon = InputBox("How many average miles per galon did you get?")
    avgPrice = InputBox("What is the average cost?")
    
    tripCost = (nMiles / milesPerGallon) * avgPrice
    
    MsgBox firstName & " " & lastName & " traveled " & nMiles & " miles, got " _
    & milesPerGallon & " miles per gallon on average, and paid " & Format(avgPrice, "$#.##") _
    & "per gallon on average, and paid approx. " & FormatCurrency(tripCost, 2) & " for gas."
    
End Sub
