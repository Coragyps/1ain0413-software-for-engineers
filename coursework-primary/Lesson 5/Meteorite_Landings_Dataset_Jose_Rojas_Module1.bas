Option Explicit
'Jose A. Rojas R.

Sub FindMean()
    Dim meanMass As Single
    Dim massRange As Range
    
    Set massRange = ActiveWorkbook.Worksheets("Meteorite_Landings").Range("E2:E45717")
    meanMass = Application.WorksheetFunction.Average(massRange)
    MsgBox "The mean of the mass of meteorites is: " & meanMass, vbOKOnly, "Find Mean"

End Sub

Sub FindMedian()
    Dim medianMass As Single
    Dim medianRange As Range
    
    Set medianRange = ActiveWorkbook.Worksheets("Meteorite_Landings").Range("E2:E45717")
    medianMass = Application.WorksheetFunction.Median(medianRange)
    MsgBox "The median of the mass of meteorites is: " & medianMass, vbOKOnly, "Find Median"

End Sub

Sub FindLargest()
    Dim largestMass As Single
    Dim largestRange As Range
    
    Set largestRange = ActiveWorkbook.Worksheets("Meteorite_Landings").Range("E2:E45717")
    largestMass = Application.WorksheetFunction.Max(largestRange)
    MsgBox "The largest mass of a meteorite is: " & Format(largestMass, "0,000"), vbOKOnly, "Find Largest"

End Sub
