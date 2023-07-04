import pandas as pd

# Create a Pandas dataframe from some data from the original Excel workbook
df = pd.read_excel('TechStocksQ12020.xlsx', sheet_name='Tech Stocks', skiprows=6)

# Create a Pandas Excel writer using XlsxWriter as the engine
excelWriter = pd.ExcelWriter('stock_chart.xlsx', engine='xlsxwriter')

# Convert the dataframe to an XlsxWriter Excel object (in memory)
df.to_excel(excelWriter, sheet_name='Q1 2020 Data', index=False)

# Get the xlsxwriter workbook and worksheet objects for those just written to memory
workbook  = excelWriter.book
worksheet = excelWriter.sheets['Q1 2020 Data']

stockChart = workbook.add_chart({'type': 'column'})
stockChart.set_title ({'name': 'Technology Stocks 1st Quarter 2020'})
stockChart.set_y_axis({'name': 'Price (in U.S. Dollars)'})

# Configure the series of the chart from the dataframe data.
stockChart.add_series({ # series 1 is the Start Price column
    'name':       "='Q1 2020 Data'!$B$1",      # name of the series (column header)
    'categories': "='Q1 2020 Data'!$A$2:$A$6", # category (row header)
    'values':     "='Q1 2020 Data'!$B$2:$B$6"  # data range of the series (no headers, just data)
})

# Configure the series of the chart from the dataframe data.
stockChart.add_series({ # series 2 is the End Price column
    'name':       "='Q1 2020 Data'!$C$1",      # name of the series (column header)
    'categories': "='Q1 2020 Data'!$A$2:$A$6", # category (row header)
    'values':     "='Q1 2020 Data'!$C$2:$C$6"  # data range of the series (no headers, just data)
})

worksheet.insert_chart('F3', stockChart)

# Close the Pandas Excel writer and output the Excel file.
excelWriter.save()
workbook.close()
