import sys #sys is what we use to access command line arguments, and create command line interface applications, in python. The function "sys.argv" is a list that contains the command line arguments passed to the script. sys.argv[0] is the name of the script, and sys.argv[1:] are the arguments passed to the script.
import csv #csv is a built-in module in python that allows us to work with CSV files. We can use it to read and write CSV files in python. In this case, we are using it to read the rows of the CSV file and write them to a JSON file.
import json #json is a built-in module in python that allows us to work with JSON data. We can use it to convert python objects to JSON strings and vice versa. In this case, we are using it to write the rows of the CSV file to a JSON file.

cli_args = sys.argv[1:] # Get the command line arguments passed to the script, excluding the script name itself. This is done by slicing the sys.argv list starting from index 1. The resulting list of arguments is stored in the variable cli_args.

if not cli_args: # Check if there are any command line arguments passed to the script. If not, print a usage message and exit the script.
    sys.exit("Usage: script.py <filename>") # Exit the script with a usage message if no command line arguments are passed. The message indicates that the script expects a filename as an argument.

input_path = cli_args[0] # Get the first command line argument passed to the script, which is expected to be the path to the input CSV file. This value is stored in the variable input_path.

with open(input_path, mode="r", encoding="utf-8", newline="") as in_f: # Open the CSV file passed as a command line argument in read mode. The encoding is set to "utf-8" to handle any special characters in the CSV file. The newline parameter is set to "" to prevent any issues with line endings when reading the file.
    rows = list(csv.reader(in_f, delimiter=",")) # Read the rows of the CSV file using the csv.reader function and store them in a list called rows. The delimiter parameter is set to "," to specify that the CSV file is comma-separated.

with open(input_path, mode="w", encoding="utf-8", newline="") as out_f: # Open the output file in write mode. The encoding is set to "utf-8" to handle any special characters in the JSON file. The newline parameter is set to "" to prevent any issues with line endings when writing the file.
    json.dump(rows, out_f, indent=4) # Write the rows to the output file in JSON format with an indentation of 4 spaces.
