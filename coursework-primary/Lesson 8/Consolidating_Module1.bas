Option Explicit

Sub consolidate()
    
    Dim wbCustomer As Workbook
    Dim wbName As String
    Dim fileNumber As Integer
    Dim nDates As Integer
    Dim nDateIterator As Integer
    Dim nProducts As Integer
    Dim totalRevenue As Single
    Dim nProductIterator As Integer
    Dim totalCosts As Single
    
    For fileNumber = 1 To 5
        wbName = "\Customer" & fileNumber & ".xlsx"
        Set wbCustomer = Workbooks.Open(ThisWorkbook.Path & wbName)
        
        With wbCustomer.Worksheets("Revenues")
            If fileNumber = 1 Then
                With Range("A1")
                    nDates = Range(.Offset(1, 0), .End(xlDown)).Rows.Count
                    
                    For nDateIterator = 1 To nDates
                        wsSummary.Range("A2").Offset(nDateIterator, 0).Value _
                        = .Offset(nDateIterator, 0).Value
                    Next nDateIterator
                    
                End With
            
            End If
            
            'ervenues
            With Range("A1")
                'count products
                nProducts = Range(.Offset(0, 1), .End(xlToRight)).Columns.Count
                
                For nDateIterator = 1 To nDates
                    totalRevenue = 0
                
                    For nProductIterator = 1 To nProducts
                        totalRevenue = totalRevenue + _
                        .Offset(nDateIterator, nProductIterator).Value
                    
                    Next nProductIterator
                
                    wsSummary.Range("A2").Offset(nDateIterator, 2 * (fileNumber - 1) + 1).Value _
                    = totalRevenue
                
                Next nDateIterator
            
            End With
            
        End With
        'costs sum
        
        With wbCustomer.Worksheets("Costs")
        
            With .Range("A1")
            
                For nDateIterator = 1 To nDates
                    totalCosts = 0
                    For nProductIterator = 1 To nProducts
                    
                        totalCosts = totalCosts + _
                        .Offset(nDateIterator, nProductIterator).Value
                    
                    Next nProductIterator
                
                    wsSummary.Range("A2").Offset(nDateIterator, 2 * (fileNumber - 1) + 2).Value _
                    = totalCosts
                        
                Next nDateIterator
                
            End With
            
        End With
        
        
        wbCustomer.Close
        
    Next fileNumber
    
    With wsSummary.Range("L2")
        Range(.Offset(1, 0), .Offset(nDates, 1)).FormulaR1C1 _
        = "=SUM(RC[-10],RC[-8],RC[-6],RC[-4],RC[-2])"
    End With

    
End Sub
