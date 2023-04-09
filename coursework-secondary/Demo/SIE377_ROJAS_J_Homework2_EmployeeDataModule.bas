Option Explicit

Sub Problem1StaticRanges()
    Dim rangeNAME As String
    
    With wsEmployeeData
        rangeNAME = "Title"
        .Names.Add Name:=rangeNAME, RefersTo:=.Range("a1")
        .Range(rangeNAME).Font.Bold = True
        .Range(rangeNAME).Font.Size = 14
        
        rangeNAME = "Headings"
        .Names.Add Name:=rangeNAME, RefersTo:=.Range("a2:f2")
        .Range(rangeNAME).Font.Bold = True
        .Range(rangeNAME).Font.Color = vbWhite
        .Range(rangeNAME).Interior.Color = vbBlue
        
        'delete names
        .Names("Title").Delete
        .Names("Headings").Delete
        
    End With
End Sub

Sub Problem2DynamicRanges()
    Dim anchor As Range
    
    Set anchor = wsEmployeeData.Range("A1")
    With wsEmployeeData
        .Names.Add Name:="Title2", RefersTo:=anchor
        .Names.Add Name:="Headings2", RefersTo:=.Range(anchor.Offset(1, 0), anchor.Offset(1, 0).End(xlToRight))
        .Names.Add Name:="Employees2", RefersTo:=.Range(anchor.Offset(2, 0), anchor.Offset(2, 0).End(xlDown))
        
        .Range("Title2").Font.Bold = True
        .Range("Title2").Font.Size = 14
        
        .Range("Headings2").Font.Bold = True
        .Range("Headings2").Font.Color = vbWhite
        .Range("Headings2").Interior.Color = vbBlue
        
        .Range("Employees2").Font.Bold = True
        .Range("Employees2").HorizontalAlignment = xlCenter
        
        .Names("Title2").Delete
        .Names("Headings2").Delete
        .Names("Employees2").Delete
    
    End With
End Sub

