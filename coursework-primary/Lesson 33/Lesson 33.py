from tkinter import messagebox
from tkinter import *
import pandas as pd

def createWidgets():
	# create the label widgets and place them on the grid
	Label(root, text="This is for practice only, to see how controls on user forms work").grid(row=0, column = 0, columnspan=2,padx=10, pady=10)
	Label(root, text="Product").grid(row=1, column = 0, padx=10, pady=10)

	# create the product entry and place it
	root.product_txt = Entry(root)
	root.product_txt.grid(row=1, column=1, padx=10, pady=10)

	# Region of origin
	root.region_value = StringVar() #this sets the texvariable acrross all region radio buttons
	root.region_value.set('East')
	root.region_frame = LabelFrame(root, text = 'Region of Origin')
	root.region_frame.grid(row=2, column=0, padx=10, pady=10)
	root.east = Radiobutton (root.region_frame, text ='East', variable = root.region_value, value='East')
	root.west = Radiobutton (root.region_frame, text ='West', variable = root.region_value, value='West')
	root.east.grid(row=0, column=0, padx=10, pady=10)
	root.west.grid(row=1, column=0, padx=10, pady=10)

	# Method of shipping
	root.shipping_value = StringVar() #this sets the texvariable acrross all region radio buttons
	root.shipping_value.set('Train')
	root.shipping_frame = LabelFrame(root, text = 'Method of shipping')
	root.shipping_frame.grid(row=2, column=1, padx=10, pady=10)
	root.train = Radiobutton (root.shipping_frame, text ='Train', variable = root.shipping_value, value='Train')
	root.truck = Radiobutton (root.shipping_frame, text ='Truck', variable = root.shipping_value, value='Truck')
	root.train.grid(row=0, column=0, padx=10, pady=10)
	root.truck.grid(row=1, column=0, padx=10, pady=10)

	# Checkboxes
	root.perishable = Checkbutton(root, text = 'Perishable', variable = root.checkPerishable)
	root.fragile = Checkbutton(root, text = 'Fragile', variable = root.checkFragile)
	root.perishable.grid(row=4, column=0, padx=10, pady=10)
	root.fragile.grid(row=4, column=1, padx=10, pady=10)

	#create the label for the customers listbox
	Label(root, text="Customers").grid(row=3, column = 2, padx=10, pady=10)
	root.customers_listbox = Listbox(root)
	root.customers_listbox.grid(row=4, column=2, padx=10, pady=10)
	#read and fill it
	for customer in customerList:
		root.customers_listbox.insert(END, customer)

	# create the OK button and place it on the grid
	btnOK = Button(root, text="OK", width=10, command=btnOKClick)
	btnOK.grid(row=0, column=2, padx=10, pady=10)

	# create the Cancel button and place it on the grid
	btnCancel = Button(root, text="Cancel", width=10, command=btnCancelClick)
	btnCancel.grid(row=1, column=2, padx=10, pady=10)

# Event Handler for the OK Button
def btnOKClick():
	#messagebox.showinfo(title='Event Handler for OK Button', message="The user entered the OK button", detail='')
	product = root.product_txt.get()
	region = root.region_value.get()
	shipping_method = root.shipping_value.get()
	if root.checkPerishable.get() ==1:
		Perishable='Perishable'
	else:
		Perishable='Not Perishable'
	
	if root.checkFragile.get()==1:
		Fragile='Fragile'
	else:
		Fragile='Not Fragile'
	#get customer value
	customer_value = root.customers_listbox.get(ACTIVE)
	customer = ''.join(customer_value)
	
	#messagebox
	messagebox.showinfo(title='Product Inputs', message='The user selected the following information',
						detail= 'Product: ' + str(product) + "\n" +
								'Region: ' + region + "\n" +
								'Shipping Method: ' + shipping_method + "\n" +
								'Perishable: ' + Perishable + "\n" +
								'Fragile: ' + Fragile + "\n" +
								'Customer: ' + customer)

# Event Handler for the Cancel Button
def btnCancelClick():
	messagebox.showinfo(title='Event Handler for Cancel Button',    
		message="The user selected the Cancel Button",    
		detail='')

	

 
# create the root application
root = Tk()
#initialize
root.checkPerishable = IntVar()
root.checkFragile = IntVar()

#read excel
df=pd.read_excel('CustomerList.xlsx')
customerList = df.values.tolist()

# create the widgets on the root application window
createWidgets()	

# run the application
mainloop()
