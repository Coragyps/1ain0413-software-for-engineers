'''Lesson 21 - Jose Arturo Rojas Ramirez '''
def main():
    import pandas as pd
    df=pd.read_excel("Employee Scores Header.xlsx", skiprows=2)
    print (df.mean(axis=1))

if __name__ == '__main__':
    main()
