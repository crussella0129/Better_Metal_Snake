#BMS.py

# This script is a command line interface (CLI) application that currently reads a CSV file
# and writes its contents to a JSON file. The final state of the project will 
# be a CLI application that handles multiple input and output formats (CSV, JSON, TOML, 
# YAML, XML, etc...) and preserve the data structure when converting between formats. 
# Presently, the script expects the path to the input CSV file as a command line argument. 
# If no argument is provided, the script will print a usage message and exit.


# sys is what we use to access command line arguments, and create command line
# interface applications, in python. The function "sys.argv" is a list that
# contains the command line arguments passed to the script. sys.argv[0] is the
# name of the script, and sys.argv[1:] are the arguments passed to the script.
import sys 

# csv is a built-in module in python that allows us to work with CSV files. We
# can use it to read and write CSV files in python. In this case, we are using
# it to read the rows of the CSV file and write them to a JSON file.
import csv 

# json is a built-in module in python that allows us to work with JSON data. We
# can use it to convert python objects to JSON strings and vice versa. In this
# case, we are using it to write the rows of the CSV file to a JSON file.

# --> jm, excellent
import json 

class file(): # file class to handle file operations
    def __init__(self,  input_path): # constructor method to initialize the file class
        self.input_path = input_path
    def getRowNumber(self, row_index): # a method to get the number 
        # of rows in the file
        return len(rows) # returns the number of rows in the file, per the 
        # row_index passed to the method
    def getColNumber(self, col_index): # a method to get the number 
        #of columns in the file
        return len(rows[0]) # returns the number of columns in the file, 
        # per the col_index passed to the method
    def getCellByXY(self, row_index, col_index): # a method to get 
        # the value of a cell in the file by its row and column index
        return rows[row_index][col_index] # returns the value of the cell in 
        # the file at the specified row and column index
    def writeCellByXY(self, row_index, col_index, value): # a method to write 
        #a value to a cell in the file by its row and column index
        rows[row_index][col_index] = value # writes the specified value to the 
        # cell in the file at the specified row and column index
        with open(input_path.replace(".csv", ".json"), mode="w", encoding="utf-8", newline="") as out_f: # open the output file in write mode to save the changes made to the cell
            json.dump(rows, out_f, indent=4) # writes the updated rows to the output file in JSON format with an indentation of 4 spaces


# Get the command line arguments passed to the script, excluding the script
# name itself. This is done by slicing the sys.argv list starting from index 1.
# The resulting list of arguments is stored in the variable cli_args.
# --> jm, also good
cli_args = sys.argv[1:] 

# Check if there are any command line arguments passed to the script. If not,
# print a usage message and exit the script.
# --> jm, you could *probably* combine this into one codeblock so you don't 
#         have the assign and condititional. what you have works fine, but it's
#         just a little tidier to have it all together
if not cli_args: 
    # Exit the script with a usage message if no command line arguments are
    # passed. The message indicates that the script expects a filename as an
    # argument.
    # --> jm, in the future you will probably want to have more robust processing
    #         of commandline flags and error handling. sys.exit is pretty rude. 
    #         When you exit, probably the very nicest thing you can do is emit what 
    #         happened, with exit codes, in json on stdout
    sys.exit("Usage: script.py <filename>") 

# Get the first command line argument passed to the script, which is expected
# to be the path to the input CSV file. This value is stored in the variable
# input_path.
input_path = cli_args[0] 

# Open the CSV file passed as a command line argument in read mode. The
# encoding is set to "utf-8" to handle any special characters in the CSV file.
# The newline parameter is set to "" to prevent any issues with line endings
# when reading the file.
with open(input_path, mode="r", encoding="utf-8", newline="") as in_f: 
    # Read the rows of the CSV file using the csv.reader function and store
    # them in a list called rows. The delimiter parameter is set to "," to
    # specify that the CSV file is comma-separated.
    # --> jm, perfect
    rows = list(csv.reader(in_f, delimiter=",")) 

# Open the output file in write mode. The encoding is set to "utf-8" to handle
# any special characters in the JSON file. The newline parameter is set to ""
# to prevent any issues with line endings when writing the file.
with open(input_path.replace(".csv", ".json"), mode="w", encoding="utf-8", newline="") as out_f: 
    # Write the rows to the output file in JSON format with an indentation of 4
    # spaces.
    # --> jm, yes and, you probably want to do different stuff here.
    # --> jm, also json.dump is *notoriously* buggy so you probably want
    #         to be checking here for like.. errors and things you don't
    #         expect because everyone fucks up json, including json.
    json.dump(rows, out_f, indent=4)

