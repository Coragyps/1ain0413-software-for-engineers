import pandas as pd
import xlwriter

def main():
    #create df
    df = pd.read_excel("C:\\Users\\Arturo\\Documents\\Carpeta UPC\\2023-01\\Software for Engineers\\Lesson 23\\StudentGrades.xlsx", skiprows=1)
    excelWriter = pd.ExcelWriter("C:\\Users\\Arturo\\Documents\\Carpeta UPC\\2023-01\\Software for Engineers\\Lesson 23\\pandas_chart_student_grades.xlsx", engine='xlsxwriter')
    
    #create worksheet with original data
    df.to_excel(excelWriter, sheet_name='SIE 377 Data')
    
    #get the xlsxwriter 
    workbook = excelWriter.book
    worksheet = excelWriter.sheets['SIE 377 Data']
    
    #create chart
    gradesChart = workbook.add_chart({'type': 'column'})
    gradesChart.set_title({'name': 'SIE 377 Quiz Grades by Student'})
    
    #configure data
    gradesChart.add_series(
        {'name': "='SIE 377'!$C$1", 'categories': "='SIE 377'!$B$2:$B$4", 'values': "='SIE 377'!$C$2:$C$4"})
    gradesChart.add_series(
        {'name': "='SIE 377'!$d$1", 'categories': "='SIE 377'!$B$2:$B$4", 'values': "='SIE 377'!$d$2:$d$4"})
    gradesChart.add_series(
        {'name': "='SIE 377'!$e$1", 'categories': "='SIE 377'!$B$2:$B$4", 'values': "='SIE 377'!$e$2:$e$4"})
    gradesChart.add_series(
        {'name': "='SIE 377'!$f$1", 'categories': "='SIE 377'!$B$2:$B$4", 'values': "='SIE 377'!$f$2:$f$4"})
    
    worksheet.insert_chart('h5', gradesChart)
    
    ExcelWriter.save()
    workbook.close()

if __name__ == '__main__':
    main()