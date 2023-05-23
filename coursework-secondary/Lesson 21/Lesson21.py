'lesson 21'

import pandas as pd

def main():
    df = pd.read_excel(r"C:\Users\Arturo\Documents\Carpeta UPC\2023-01\Software for Engineers\Lesson 21\Employee Scores Header.xlsx", skiprows=2)
    print(df.mean(axis=1))

if __name__ == '__main__':
    main()
