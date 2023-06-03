import pandas as pd
import xlsxwriter

def main():
    df = pd.read_excel("C:\Users\Arturo\Desktop\Midterm2\Leading Exporters 2020.xlsx", skiprows=1)
    writer = pd.ExcelWriter("C:\Users\Arturo\Desktop\Midterm2\Pandas Data.xlsx", engine="xlsxwriter")


    df.to_excel(writer, sheet_name="LeadingExporters")
    workbook = writer.book
    worksheet = workbook.add_worksheet("LeadingExporters")
    
    chart = workbook.add_chart({'type': 'barchart'})
    chart.set_title({'name': 'Leading Exporters 2020'})
    worksheet.insert_chart('f1', chart)
    
    writer.save()
    workbook.close()


if __name__ == '__main__':
    main()