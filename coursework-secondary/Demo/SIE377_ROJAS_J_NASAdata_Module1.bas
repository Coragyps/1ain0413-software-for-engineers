Option Explicit

Sub findMean()
    
    Dim meanMass As Single
    Dim massRange As Range
    
    Set massRange = ActiveWorkbook.Worksheets("Meteorite_Landings").Range("E2:e45717")
    meanMass = Application.WorksheetFunction.Average(massRange)
    
    MsgBox "The mean mass of the meteorites is: " & Format(meanMass, "0,000"), vbOKOnly, "Find Mean"
    
End Sub
Sub findMedian()
    
    Dim medianMass As Single
    Dim medianRange As Range
    
    Set medianRange = ActiveWorkbook.Worksheets("Meteorite_Landings").Range("E2:e45717")
    medianMass = Application.WorksheetFunction.Median(medianRange)
    
    MsgBox "The median of the masses of the meteorites is: " & Format(medianMass, "#,###.##"), vbOKOnly
    
End Sub
Sub findLargest()
    
    Dim largestMass As Single
    Dim largestRange As Range
    
    Set largestRange = ActiveWorkbook.Worksheets("Meteorite_Landings").Range("E2:e45717")
    largestMass = Application.WorksheetFunction.Max(largestRange)
    
    MsgBox "The largest mass of any meteorite is: " & Format(largestMass, "0,000"), vbOKOnly
    
End Sub
