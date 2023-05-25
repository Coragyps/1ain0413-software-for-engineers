import pandas as pd
import xlsxwriter

def main():
    #create df
    df = pd.read_excel("C:\\Users\\Arturo\\Documents\\Carpeta UPC\\2023-01\\Software for Engineers\\Lesson 22\\Meteorite_Landings_Dataset.xlsx")
    
    #writer
    writer = pd.ExcelWriter("C:\\Users\\Arturo\\Documents\\Carpeta UPC\\2023-01\\Software for Engineers\\Lesson 22\\nasa_data_from_pandas.xlsx", engine="xlsxwriter")
        
    #copy to the new sheet
    df.to_excel(writer, sheet_name="Nasa Data")
    
    #summarydata
    mass_mean = df['mass (g)'].mean()
    mass_max = df['mass (g)'].max()
    mass_median = df['mass (g)'].median()
    
    #create worksheet
    workbook = writer.book
    worksheet = workbook.add_worksheet("Summary Data")
    
    #format
    bold = workbook.add_format({'bold': True})
    
    #headers
    worksheet.write('A1', 'Mean', bold)
    worksheet.write('A2', 'Max', bold)
    worksheet.write('A3', 'Median', bold)
    
    #add data
    worksheet.write('B1', mass_mean)
    worksheet.write('B2', mass_max)
    worksheet.write('B3', mass_median)
    
    writer.save()
    workbook.close()


if __name__ == '__main__':
    main()