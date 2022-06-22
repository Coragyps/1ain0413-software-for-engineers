from tkinter import messagebox
from tkinter import *

def createWidgets():
	# create the label widgets for the two textboxes and place them on the grid
	Label(root, text="First Name").grid(row=0, column = 0, padx=10, pady=10)
	Label(root, text="Last Name").grid(row=1, column = 0, padx=10, pady=10)

	Label(root, text="Street Adress").grid(row=2, column = 0, padx=10, pady=10)
	Label(root, text="City").grid(row=3, column = 0, padx=10, pady=10)
	Label(root, text="State").grid(row=4, column = 0, padx=10, pady=10)

	# create the two textboxes
	root.first_name_txt = Entry(root)
	root.last_name_txt = Entry(root)

	root.street_adress_txt = Entry(root)
	root.city_txt = Entry(root)
	root.state_txt = Entry(root)

	# place the two textboxes on the grid
	root.first_name_txt.grid(row=0, column=1, padx=10, pady=10)
	root.last_name_txt.grid(row=1, column=1, padx=10, pady=10)

	root.street_adress_txt.grid(row=2, column=1, padx=10, pady=10)
	root.city_txt.grid(row=3, column=1, padx=10, pady=10)
	root.state_txt.grid(row=4, column=1, padx=10, pady=10)

	# create the OK button and place it on the grid
	btnOK = Button(root, text="OK", width=10, command=btnOKClick)
	btnOK.grid(row=0, column=3, padx=10, pady=10)

	# create the Cancel button and place it on the grid
	btnCancel = Button(root, text="Cancel", width=10, command=btnCancelClick)
	btnCancel.grid(row=1, column=3, padx=10, pady=10)

# Event Handler for the OK Button
def btnOKClick():
    first_name = root.first_name_txt.get()
    last_name = root.last_name_txt.get()
    street_adress = root.street_adress_txt.get()
    city = root.city_txt.get()
    state = root.state_txt.get()
    messagebox.showinfo(title='Event Handler for OK Button', message="The user entered the name", detail=first_name + ' ' + last_name + ' ' + street_adress + ' ' + city + ' ' + state)
    
# Event Handler for the Cancel Button
def btnCancelClick():
	messagebox.showinfo(title='Event Handler for Cancel Button',    
		message="The user selected the Cancel Button",    
		detail='')


# create the root application
root = Tk()

# create the widgets on the root application window
createWidgets()	

# run the application
mainloop()
