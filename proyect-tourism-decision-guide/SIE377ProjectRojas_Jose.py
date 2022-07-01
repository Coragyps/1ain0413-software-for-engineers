import pandas as pd
import xlsxwriter
from tkinter import *
from tkinter import filedialog

root=Tk()

PATH=filedialog.askopenfilename(initialdir='/', title='Please select the International Tourist Arrivals Worldwide file:', filetypes=(('Excel Files', '*.xlsx'),('All Files', '*.*')))

writer=pd.ExcelWriter('international_tourism_data.xlsx',engine='xlsxwriter')
SHEET1=pd.read_excel(PATH, sheet_name='Overview')
SHEET2=pd.read_excel(PATH, sheet_name='Data')

OVERVIEW=pd.DataFrame(SHEET1)
OVERVIEW.to_excel(writer,sheet_name='Overview')

workbook=writer.book
worksheet=writer.sheets['Overview','Data','Statistics']

mainloop()

