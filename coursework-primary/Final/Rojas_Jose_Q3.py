import pandas as pd
writer=pd.ExcelWriter('pandas_data.xlsx',engine='xlsxwriter')
read=pd.read_excel(r'Super Bowl Wins.xlsx')
data=pd.DataFrame(read)
data.to_excel(writer,sheet_name='Data')

workbook=writer.book
worksheet=writer.sheets['Data']
chart=workbook.add_chart({'type':'column'})
chart.add_series({'values':'Data!$B$2:$C$19'})

chart.set_title({'name':'Super Bowl Wins'})
chart.set_y_axis({'name':'Number of Wins'})
chart.set_x_axis({
    'name':'NFL Team',
    'name_font':{'size':14,'bold':true},
    'num_font':{'italic':true}
})
worksheet.insert_chart('F1',chart)
writer.save()
