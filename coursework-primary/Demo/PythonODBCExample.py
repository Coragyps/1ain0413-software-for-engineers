#*********************************************************************************#
# SIE 377 Python ODBC Example                                                     #
# Author: Sherilyn Keaton                                                         #
# Description: Reads an MS Access database, Sales Orders.accdb                    #
#*********************************************************************************#


# load the driver package that allows us to connect to a Microsoft Access Database
import pyodbc

# set up the database connection by setting the parameters of the driver for Access and the specific database
# make sure you change the DBQ to where your file resides (Example: C:\users\)
conn = pyodbc.connect(r'Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=C:\Users\joser\Desktop\Sales Orders.accdb;')
cursor = conn.cursor()

# execute the SQL command
cursor.execute('select * from Products')  # load cursor with the record set returned

# step through each record (as row) returned
for row in cursor.fetchall():
    print (row)
	
# show the object type for the variable row
print(type(row))
