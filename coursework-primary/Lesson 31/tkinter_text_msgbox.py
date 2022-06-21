from tkinter import messagebox
from tkinter import *

def createWidgets():
	# create the label widgets for the two textboxes and place them on the grid
	Label(root, text="First Name").grid(row=0, padx=10, pady=10)
	Label(root, text="Last Name").grid(row=1, padx=10, pady=10)

	# create the two textboxes
	first_name_txt = Entry(root)
	last_name_txt = Entry(root)

	# place the two textboxes on the grid
	first_name_txt.grid(row=0, column=1, padx=10, pady=10)
	last_name_txt.grid(row=1, column=1, padx=10, pady=10)

	# create the OK button and place it on the grid
	btnOK = Button(root, text="OK", command=btnOKClick)
	btnOK.grid(row=2, column=2, padx=10, pady=10)

	# create the Cancel button and place it on the grid
	btnCancel = Button(root, text="Cancel", command=btnCancelClick)
	btnCancel.grid(row=2, column=3, padx=10, pady=10)

# Event Handler for the OK Button
def btnOKClick():
	messagebox.showinfo(title='Event Handler for OK Button',    
		message="The user selected the OK Button",    
		detail='')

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