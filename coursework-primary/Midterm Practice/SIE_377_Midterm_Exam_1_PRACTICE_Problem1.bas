Option Explicit
Option Base 1

Sub Problem1()

    Dim nQuarters As Integer    ' number of quarters
    Dim nProducts As Integer    ' number of products
    Dim wsData As Worksheet     ' worksheet that contains the data
    Dim initialRowAddress As String     ' initial row address for sums
    Dim initialColumnAddress As String  ' initial column address for sums
    Dim salesHigh As Single ' product with the highest annual sales
    Dim salesLow As Integer ' product with the lowest annual sales
    Dim productSales() As Single    ' array of sales for each product
    Dim productCodes() As String    ' array of codes for each product
    Dim i As Integer      ' used as an iterator
    Dim salesHighProduct As String     ' product with the highest annual sales
    'change to string
    Dim salesLowProduct As String     ' product with the lowest annual sales

    'wrong variable name and worksheet name
    Set wsData = Worksheets("Problem 1")
    
    ' Count the number of quarters and products
    'missing signs in A1 -> ""
    With wsData.Range("A1")
        nProducts = Range(.Offset(1, 0), _
            .Offset(1, 0).End(xlDown)).Rows.Count - 1
        'error on single 1 at the end-added a minus sign
        nQuarters = Range(.Offset(0, 1), _
            .Offset(0, 1).End(xlToRight)).Columns.Count - 1
    End With
        
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    ''' Calculate and display the annual and monthly totals '''
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    ' Find the address of the first row to be summed, making row relative.
    With wsData.Range("A2")
        initialRowAddress = Range(.Offset(0, 1), .Offset(0, nQuarters)) _
            .Address(RowAbsolute:=False)
    End With
    
    ' Enter the sum formula for the initial address and copy across rows
    With wsData.Range("B1").End(xlToRight)
        .Offset(1, 0).Formula = "=Sum(" & initialRowAddress & ")"
        .Offset(1, 0).Copy Destination:=Range(.Offset(2, 0), .Offset(nQuarters, 0))
    End With
    
    ' Enter the sum formula for the initial column and copy across row
    With wsData.Range("B1")
        initialColumnAddress = Range(.Offset(1, 0), .Offset(nProducts, 0)) _
            .Address(ColumnAbsolute:=False)
    End With
    
    ' Enter the sum formula for the initial address and copy down column
    With wsData.Range("A2").End(xlDown)
        .Offset(0, 1).Formula = "=Sum(" & initialColumnAddress & ")"
        .Offset(0, 1).Copy Destination:=Range(.Offset(0, 2), .Offset(0, nProducts))
    End With

    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    ''' Find the Products with the highest and lowest sales for the report '''
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    ' ReDim the arrays
    ReDim productSales(1 To nQuarters)
    ReDim productCodes(1 To nProducts)
    
    ' Get product codes from top line and product sales from total line
    With Range("A1")
        For i = 1 To nProducts
            productCodes(i) = .Offset(i, 0).Value
            productSales(i) = .Offset(i, nQuarters + 1).Value
        Next
    End With
    
    ' Find the highest and lowest values
    salesHigh = 0
    salesLow = productSales(1)
    
    For i = 1 To nProducts
        If productSales(i) < salesLow Then
            salesLow = productSales(i)
            salesLowProduct = productCodes(i)
        End If
        If productSales(i) > salesHigh Then
            salesHigh = productSales(i)
            salesHighProduct = productCodes(i)
        End If
    Next i
    
    ' Display the sales report
    'b11->b10
    With Range("B10")
        For i = 1 To nProducts
            .Offset(0, 0).Value = salesHighProduct
            .Offset(1, 0).Value = salesLowProduct
            .Offset(0, 1).Value = salesHigh
            .Offset(1, 1).Value = salesLow
        Next
    End With
   
    'add new sheet
    Sheets.Add.Name = "Problem 2 Product Sales"
    Dim chart3d As ChartObject
    Set chart3d = Sheets("Problem 2 Product Sales").Charts.Add
    chart3d.Chart.SetSourceData Source:=Sheets("Problem 1").Range("A2:E5")
    chart3d.Chart.ChartType = xl3DBarClustered
    
End Sub
