# Better_Metal_Snake

War has been declared... we are forced to code!

Spec: essentially an operation that takes csv, uses a 'JOIN' function on anything with a check mark (which is represented as a 'true' boolean value in csv i believe) and 
then make it parse to like TOML, YAML, or JSON format (or maybe all 3 but ill start with the easy one which is probably json) 
and that way I can make stuff that can allow my other projects to ingest parsed excel data (such as configs and such).

## csv / tsv parser project
date 15 dec 2026
python
goals
robust parsing of input character-delimited files ('\t', ',') into data structures in a package which can be imported by other tools.

file validation should be possible without blowing up the parser, e.g., file.isValid()

### all of this is pseudocode
object methods for rows in the file

file.index(10)
file.last()
row = file.index(10)
row.column(10)
row.column.last()
search method for file

file.rowSearch(pattern)
file.cellSearch(pattern)
modifying a file

file.updateCell(row, column)
file.addRowAfter(row)
file.addColumn(column) # this is much trickier than you think!
writing a file

file.writeNew(filename)
file.commit()

## constraints
program should use external libraries.

program should handle exceptions.

program should not call out to the shell.

program should follow PEP-8.

import csv
import sys

if not sys.argv[1:]:
    sys.exit("Usage: script.py <filename>")

with open(sys.argv[1], mode="r", encoding="utf-8", newline="") as f:
    rows = list(csv.reader(f, delimiter=","))