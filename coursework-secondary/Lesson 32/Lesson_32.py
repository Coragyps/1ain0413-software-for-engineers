from tkinter import messagebox
from tkinter import *
import pandas as pd

def createWidget():
    #labels
    Label(root, text='This is for practice only, to see how controls on forms work').grid(row=0,column=0, columnspan=2, padx=10, pady= 10)
    Label(root, text='Product').grid(row=1,column=0, padx=10, pady= 10)
    
    #textbox
    root.product_txt= Entry(root)
    root.product_txt.grid(row=1,column=1, padx=10, pady= 10)
    
    #region origin
    root.region_value= StringVar() #sets textvariable across all the region radio buttons
    root.region_value.set('East')
    root.region_frame= LabelFrame(root, text='Region of Origin')
    root.region_frame.grid(row=2,column=0, padx=10, pady= 10)
    
    root.east = Radiobutton(root.region_frame, text='East', variable = root.region_value, value= 'East')
    root.west = Radiobutton(root.region_frame, text='West', variable= root.region_value, value='West')#what var is it goint to get
    
    root.east.grid(row=0,column=0, padx=10, pady= 10)
    root.west.grid(row=1,column=0, padx=10, pady= 10)
    
    #shipping
    root.shipping_value = StringVar()
    root.shipping_value.set('Train')
    root.shipping_frame= LabelFrame(root, text='Method of Shipping')
    root.shipping_frame.grid(row=2,column=1, padx=10, pady= 10)
    
    root.train = Radiobutton(root.shipping_frame, text='Train', variable= root.shipping_value, value='Train')
    root.truck = Radiobutton(root.shipping_frame, text='Truck', variable= root.shipping_value, value='Truck')
    
    root.train.grid(row=0, column=0, padx=10, pady=10)
    root.truck.grid(row=1, column=0, padx=10, pady=10)
    
    #checkboxes
    root.perishable= Checkbutton(root, text='Perishable', variable=root.checkPerishable)
    root.fragile= Checkbutton(root, text='Fragile', variable= root.checkFragile)
    
    root.perishable.grid(row=4, column=0, padx=10, pady=10)
    root.fragile.grid(row=4, column=1, padx=10, pady=10)
    
    #label customer
    Label(root, text='Customers').grid(row=3, column=2, padx=10, pady=10)
    
    #listbox customer
    root.customer_listbox= Listbox(root)
    root.customer_listbox.grid(row=4, column=2, padx=10, pady=10)
    for customer in customerList:
        root.customer_listbox.insert(END, customer)
    
    #ok
    btnOK= Button(root, text='OK', width=10, command= btnOKClick)
    btnOK.grid(row=0, column=2, padx=10, pady=10)
    
    #cancelbutton
    btnCancel= Button(root, text='Cancel', width=10, command= btnCancelClick)
    btnCancel.grid(row=1, column=2, padx=10, pady=10)
    
#event handlers for ok button
def btnOKClick():
    #get values from controls
    product = root.product_txt.get()
    region = root.region_value.get()
    shipping_method = root.shipping_value.get()
    if root.checkPerishable.get()==1:
        perishable = 'Perishable'
    else:
        perishable = 'Not Perishable'
        
    if root.checkFragile.get()==1:
        fragile = 'Fragile'
    else:
        fragile = 'Not Fragile'
    
    customer_value=''.join(root.customer_listbox.get(ACTIVE))
    
    messagebox.showinfo(title='Event Handler for OK button', message= 'The user entered the following info: ',
                        detail= 'Product: '+ product + '\n' +
                        'Region: '+ region + '\n' +
                        'Shipping Method: '+ shipping_method + '\n' +
                        'Perishable: '+ perishable + '\n' +
                        'Fragile: '+ fragile + '\n' +
                        'Customer: '+ customer_value)

#event handlers for cancel button
def btnCancelClick():
    messagebox.showinfo(title='Event Handler for Cancel button', message= 'The user selected the cancel button', detail='')

#create root
root=Tk()

#read values
df = pd.read_excel('CustomerList.xlsx')
customerList = df.values.tolist()
#initialize
root.checkPerishable = IntVar()
root.checkFragile = IntVar()

#create widget
createWidget()

#application
mainloop()