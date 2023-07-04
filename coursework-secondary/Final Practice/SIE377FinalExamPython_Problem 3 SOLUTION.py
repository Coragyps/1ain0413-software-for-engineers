from tkinter import messagebox
from tkinter import *
import pandas as pd

def createWidgets():

    # create product label and entry widget and place them
    Label(root, text="Report Name").grid(row=0, column = 0, padx=10, pady=10)
    root.report_name_txt = Entry(root)
    root.report_name_txt.grid(row= 0, column=1, padx=10, pady=10)
    
    # Select Stock by Radio Button
    root.stock_value = StringVar() # this sets the textvariable across all stock radio buttons
    root.stock_value.set('FB')
    root.stock_frame = LabelFrame(root, text='Select Stock')
    root.stock_frame.grid(row=1, column=0, padx=10, pady=10)
    root.fb = Radiobutton(root.stock_frame, text='FB  ', variable=root.stock_value, value='FB')
    root.fb.grid(row=1, column=0, padx=10, pady=10)
    root.tsla = Radiobutton(root.stock_frame, text='TSLA', variable=root.stock_value, value='TSLA')
    root.tsla.grid(row=2, column=0, padx=10, pady=10)
    root.roku = Radiobutton(root.stock_frame, text='ROKU', variable=root.stock_value, value='ROKU')
    root.roku.grid(row=3, column=0, padx=10, pady=10)
    root.nvda = Radiobutton(root.stock_frame, text='NVDA', variable=root.stock_value, value='NVDA')
    root.nvda.grid(row=4, column=0, padx=10, pady=10)

    # create the OK button and place it on the grid
    btnOK = Button(root, text="OK", width=10, command=btnOKClick)
    btnOK.grid(row=2, column=2, padx=10, pady=10)

    # create the Cancel button and place it on the grid
    btnCancel = Button(root, text="Cancel", width=10, command=btnCancelClick)
    btnCancel.grid(row=3, column=2, padx=10, pady=10)

# Event Handler for the OK Button
def btnOKClick():
    # get the values from the controls
    report_name = root.report_name_txt.get()
    selected_stock = root.stock_value.get()
    messagebox.showinfo(title='User Inputs', message="The user entered the following info: ", detail='Report Name: ' + report_name + ' and ' + 'Selected Stock: ' + selected_stock)
    
# Event Handler for the Cancel Button
def btnCancelClick():
    messagebox.showinfo(title='Event Handler for Cancel Button',    
        message="The user selected the Cancel Button",    
        detail='')

# create the root application
root = Tk()
root.title("Tech Stock Reports")
# create the widgets on the root application window
createWidgets()	

# run the application
mainloop()
