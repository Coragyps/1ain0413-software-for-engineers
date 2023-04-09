Option Explicit

Sub Problem3StaticData()
    With wsSalesData
        .Names.Add Name:="ColumnTotals", RefersTo:=.Range("n2:n6")
        .Range("ColumnTotals").FormulaR1C1 = "=sum(R[0]C[-12]:R[0]C[-1])"
    
        .Names.Add Name:="RowTotals", RefersTo:=.Range("b7:n7")
        .Range("RowTotals").FormulaR1C1 = "=sum(R[-5]C[0]:R[-1]C[0])"
        
        .Names("ColumnTotals").Delete
        .Names("RowTotals").Delete
        
    End With
End Sub

Sub Problem4DynamicData()
    Dim totalrow As Integer
    Dim totalcol As Integer

    With wsSalesData
        totalcol = Range("b2", Range("b2").End(xlToRight)).Columns.Count
        totalrow = Range("b2", Range("b2").End(xlDown)).Rows.Count
        
        .Names.Add Name:="InfColumns", RefersTo:=.Range(Range("b2").Offset(0, totalcol), Range("b2").Offset(totalrow - 1, totalcol))
        .Range("InfColumns").FormulaR1C1 = "=sum(R[0]C[-" & totalcol & "]:R[0]C[-1])"
        
        .Names.Add Name:="InfRows", RefersTo:=.Range(Range("b2").Offset(totalrow, 0), Range("b2").Offset(totalrow, totalcol))
        .Range("InfRows").FormulaR1C1 = "=sum(R[-" & totalrow & "]C[0]:R[-1]C[0])"
        
        .Names("InfRows").Delete
        .Names("InfColumns").Delete
               
    End With
End Sub
