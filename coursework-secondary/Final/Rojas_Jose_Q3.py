from tkinter import messagebox
from tkinter import *
import pandas as pd

def createWidgets():
    root.wantstoshowbyyear = StringVar()
    root.wantstoshowbyyear.set('False')
    
    root.chkbtn = Checkbutton(root, text="Show By Year", variable=root.wantstoshowbyyear, onvalue="True", offvalue="False")
    root.textlabel = Label(root, text="Regions")
    root.btnOK = Button(root, text="OK", width=10, command=btnOKClick)
    root.btnCancel = Button(root, text="Cancel", width=10, command=btnCancelClick)
    root.list_of_regions = Listbox(root, selectmode=SINGLE)
    
    root.chkbtn.grid(row=0, column=0, padx=10, pady=10)
    root.textlabel.grid(row=1, column = 0, padx=10, pady=10)
    root.btnOK.grid(row=0, column=1, padx=10, pady=10)
    root.btnCancel.grid(row=1, column=1, padx=10, pady=10)
    root.list_of_regions.grid(row=2, column=0, padx=10, pady=10)

    for region in region_list:
        root.list_of_regions.insert(END,region)

def btnOKClick():
    checkboxvalue = root.wantstoshowbyyear.get()
    selected_region= root.list_of_regions.get(ACTIVE)
    region_name= ''.join(selected_region)
    
    messagebox.showinfo(title='Region Selection',    
        message="The user selected the following:",    
        detail= 'Show By Year: '+ checkboxvalue + '\n' +
        'Region: ' + region_name)

def btnCancelClick():
    messagebox.showinfo(title='Thank you',    
        message="Thank you",    
        detail='Thank you...')

root = Tk()
root.title("Regions")
df=pd.read_excel('Regions.xlsx')
region_list= df.values.tolist()

createWidgets()	

mainloop()
