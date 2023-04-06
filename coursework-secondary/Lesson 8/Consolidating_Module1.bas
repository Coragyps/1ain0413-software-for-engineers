Option Explicit

Sub Consolidating()
    
    Dim wbCustomer As Workbook
    Dim wbName As String
    Dim nDates As Integer
    Dim fileNum As Integer
    Dim nDateIterator As Integer
    Dim nProductIterator As Integer
    Dim totalRevenue As Currency
    
    fileNum = 1
    
    For fileNum = 1 To 5
            
        wbName = "\Customer" & fileNum & ".xlsx"
        Set wbCustomer = Workbooks.Open(ThisWorkbook.Path & wbName)
        
        'first
        
        With wbCustomer.Worksheets("Revenues")
            If fileNum = 1 Then
                With .Range("a1")
                    nDates = Range(.Offset(1, 0), .End(xlDown)).Rows.Count
                    For nDateIterator = 1 To nDates
                        wsSummary.Range("a2").Offset(nDateIterator, 0).Value _
                        = .Offset(nDateIterator, 0).Value
                    Next nDateIterator
                End With
            End If
        
        'second
        
        With .Range("a1")
            nProducts = Range(.Offset(0, 1), .End(xlToRight)).Columns.Count
            For nDateIterator = 1 To nDates
                totalRevenue = 0
                For nProductIterator = 1 To nProducts
                    totalRevenue = totalRevenue + .Offset(nDateIterator, nProductIterator).Value
                Next nProductIterator
                wsSummary.Range("a2").Offset(nDateIterator, 2 * (fileNum - 1) + 1).Value = totalRevenue
            Next nDateIterator
        End With
    End With
    wbCustomer.Close
    
    Next fileNum
    
    With wsSummary.Range("l2")
        Range(.Offset(1, 0), .Offset(nDates, 1)).Formula2R1C1 = _
        "=sum(RC[-10],RC[-8],RC[-6],RC[-4],RC[-2])"
    End With
    
    
End Sub
