Option Explicit

Sub Worksheets1()
    Dim ws As Worksheet
    
    ' Go through each state and display info for that state.
    For Each ws In ActiveWorkbook.Worksheets
        With ws
            If .CodeName <> "wsAllStates" Then
                MsgBox "The headquarters of " & .Name & " is " _
                    & .Range("B1").Value & ", there are " _
                    & .Range("B2").Value & " branch " _
                    & "offices, and sales in " & Year(Date) & " were " _
                    & Format(.Range("B3").Value, "$#,##0") & ".", _
                    vbInformation, .Name & " info"
            End If
        End With
    Next
End Sub

Sub Worksheets2()
    ' This sub lists all of the states and their headquarters.
    
    Dim ws As Worksheet
    Dim message As String
    
    message = "The states and their headquarters in this workbook are:"
    
    ' Note the built-in vbCrLf constant. It codes in a line break.
    For Each ws In ActiveWorkbook.Worksheets
        With ws
            If .CodeName <> "wsAllStates" Then _
                message = message & vbCrLf & .Name & ": " & .Range("B1")
        End With
    Next
    
    MsgBox message, vbInformation, "State info"
End Sub

Sub Worksheets3()
    ' This sub asks the user for a new state and its information,
    ' then creates a new sheet for the new state.
    
    Dim isNew As Boolean
    Dim newState As String
    Dim headquarters As String
    Dim nBranches As Integer
    Dim sales As Currency
    Dim ws As Worksheet
    Dim wsNew As Worksheet
    
    ' Keep asking for a new state until the user provides one that is new.
    Do
        newState = InputBox("Enter a new state.", "New state")
        isNew = True
        For Each ws In ActiveWorkbook.Worksheets
            If newState = ws.Name Then
                MsgBox "This state already has a worksheet. " _
                    & "Enter another state.", vbExclamation
                isNew = False
                Exit For
            End If
        Next
    Loop Until isNew

    ' Get the required information for the new state. There is
    ' no error checking here. It probably should be added to
    ' check for improper inputs.
    headquarters = InputBox("Enter the headquarters of " & newState)
    nBranches = InputBox("Enter the number branch offices in " & newState, _
        "Branch offices")
    sales = InputBox("Enter sales in " & Year(Date) & " in " & newState)

    ' Add the name of the new state to the list in the AllStates sheet.
    wsAllStates.Range("A1").End(xlDown).Offset(1, 0).Value = newState
    
    ' Copy the second sheet (or any other state's sheet) to obtain a new
    ' sheet, which becomes the active sheet. Then change its name and info.
    Worksheets(2).Copy after:=Worksheets(Worksheets.Count)
    With ActiveSheet
        .Name = newState
        .Range("B1").Value = headquarters
        .Range("B2").Value = nBranches
        .Range("B3").Value = sales
    End With
End Sub

Sub Worksheets4()
    ' This sub puts the state sheets (not including the AllStates sheet)
    ' in alphabetical order. It first sorts the states in the AllStates
    ' sheet, then uses this order.
    
    Dim shtName1 As String
    Dim shtName2 As String
    Dim cell As Range
    
    ' Sort the states in the AllStates sheet.
    With wsAllStates
        .Range("A1").Sort Key1:=.Range("A1"), Order1:=xlAscending, _
            Header:=xlYes
        With .Range("A1")
            Range(.Offset(1, 0), .End(xlDown)).Name = "States"
        End With
    End With
    
    ' Rearrange the order of the other sheets according to the sorted
    ' list in the AllStates sheet. shtName1 is always the name of the
    ' "current" sheet, whereas shtName2 is always the name of the next
    ' sheet in alphabetical order.
    shtName1 = "AllStates"
    For Each cell In Range("States")
        shtName2 = cell.Value
        Worksheets(shtName2).Move after:=Worksheets(shtName1)
        shtName1 = shtName2
    Next
    
    With wsAllStates
        .Activate
        .Range("A1").Select
    End With
    MsgBox "State sheets are now in alphabetical order."
End Sub
