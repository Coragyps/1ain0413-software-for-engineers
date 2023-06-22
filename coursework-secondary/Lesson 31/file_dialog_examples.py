from tkinter import filedialog
from tkinter import *
import os

application_window = Tk()

# ask the user to select a folder
folder = filedialog.askdirectory(parent=application_window, initialdir=os.getcwd(), title="Please Select a Folder: ")

print(folder)

# ask the user to select a single file
filename = filedialog.askopenfilename(parent=application_window, initialdir=os.getcwd(), title="Please Select a File: ")

print(filename)

# ask the user to select one or more file names
filenames = filedialog.askopenfilenames(parent=application_window, initialdir=os.getcwd(), title="Please Select One or More Files: ")
file_list = list(filenames)
print(file_list)
