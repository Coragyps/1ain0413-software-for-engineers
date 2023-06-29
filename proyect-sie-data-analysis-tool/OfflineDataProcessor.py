from tkinter import messagebox
from tkinter import filedialog 
from tkinter import *
import pandas as pd
import xlsxwriter
import os

def processData():
    Label(root, text='The following Excel Source Data file was selected:', font='bold').grid(row= 0,column= 0, padx= 10, pady= (25,0))
    Label(root, text=SourceDataPath).grid(row= 1,column= 0, padx= 10, pady= 0)
    finaldir=os.getcwd() + '\processed_imf_inflation_data.xlsx'
    
    writer= pd.ExcelWriter(finaldir, engine='xlsxwriter')
    workbook = writer.book
    ws_overview= workbook.add_worksheet('Overview')
    ws_statistics= workbook.add_worksheet('Statistics')
    
    bold = workbook.add_format({'bold': True})
    
    #overview
    df_overview1= pd.read_excel(SourceDataPath, sheet_name='Overview', skiprows=6, nrows=4, usecols='C')
    df_overview2= pd.read_excel(SourceDataPath, sheet_name='Overview', skiprows=18, nrows=3, usecols='C')
    df_overview3= pd.read_excel(SourceDataPath, sheet_name='Overview', skiprows=5, nrows=1, usecols='E')
    df_overview4= pd.read_excel(SourceDataPath, sheet_name='Overview', skiprows=6, nrows=4, usecols='B')
    df_overview5= pd.read_excel(SourceDataPath, sheet_name='Overview', skiprows=18, nrows=3, usecols='B')
    df_overview6= pd.read_excel(SourceDataPath, sheet_name='Overview', skiprows=4, nrows=1, usecols='E')
    
    df_overview1.to_excel(writer, sheet_name="Overview", index= False, header= False, startcol=1)
    df_overview2.to_excel(writer, sheet_name="Overview", index= False, header= False, startcol=1, startrow= 4)
    df_overview3.to_excel(writer, sheet_name="Overview", index= False, header= False, startcol=1, startrow= 7)
    df_overview4.to_excel(writer, sheet_name="Overview", index= False, header= False, startcol=0)
    df_overview5.to_excel(writer, sheet_name="Overview", index= False, header= False, startcol=0, startrow= 4)
    df_overview6.to_excel(writer, sheet_name="Overview", index= False, header= False, startcol=0, startrow= 7)
    ws_overview.set_column(1,1,100)
    ws_overview.set_column(0,0,30, bold)

    #df_overview.to_excel(writer, sheet_name="Overview")
    
    #data
    df_data= pd.read_excel(SourceDataPath, sheet_name='Data', skiprows=3, usecols=[1, 2, 3, 4, 5, 6])
    df_data.to_excel(writer, sheet_name="Data", index= False)
    ws_data= writer.sheets['Data']
    ws_data.set_column(0,5,30)
    
    #statistics
    ws_statistics.write('B2', df_data['United Kingdom'].mean())
    ws_statistics.write('B3', df_data['United Kingdom'].min())
    ws_statistics.write('B4', df_data['United Kingdom'].max())
    ws_statistics.write('C2', df_data['France'].mean())
    ws_statistics.write('C3', df_data['France'].min())
    ws_statistics.write('C4', df_data['France'].max())
    ws_statistics.write('D2', df_data['Germany'].mean())
    ws_statistics.write('D3', df_data['Germany'].min())
    ws_statistics.write('D4', df_data['Germany'].max())
    ws_statistics.write('E2', df_data['Italy'].mean())
    ws_statistics.write('E3', df_data['Italy'].min())
    ws_statistics.write('E4', df_data['Italy'].max())
    ws_statistics.write('F2', df_data['Spain'].mean())
    ws_statistics.write('F3', df_data['Spain'].min())
    ws_statistics.write('F4', df_data['Spain'].max())
    
    ws_statistics.write('A1', 'Statistics by Country', bold)
    ws_statistics.write('B1', 'United Kingdom', bold)
    ws_statistics.write('C1', 'France', bold)
    ws_statistics.write('D1', 'Germany', bold)
    ws_statistics.write('E1', 'Italy', bold)
    ws_statistics.write('F1', 'Spain', bold)
    ws_statistics.write('A2', 'Mean', bold)
    ws_statistics.write('A3', 'Min', bold)
    ws_statistics.write('A4', 'Max', bold)
    
    ws_statistics.set_column(0,5,30)
    
    ws_data.set_default_row(20)
    ws_overview.set_default_row(20)
    ws_statistics.set_default_row(20)
    
    writer.save()
    workbook.close()
    

#create root
root=Tk()
root.title('Offline Data Processor')
root.geometry('700x100')

#get source data at current folder
SourceDataPath = filedialog.askopenfilename(
    parent=root,
    initialdir=os.getcwd(),
    title="Please select the IMF Inflation Data file: ",
    filetypes=[("Excel Files", "*.xlsx")]
    )

#Utilize data to make new worksheet
processData()

#application
mainloop()