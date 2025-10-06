# MultiplicationTableMaker.py

**Multiplication Table Maker Python Script**

This Python script generates a multiplication table in an Excel document using the `openpyxl` library. The script takes one command-line argument, which specifies the maximum number to multiply.

**Functionality**

1. **Argument validation**: The script checks if a command-line argument is provided. If not, it raises an exception.
2. **Create a new Excel document**: A new Excel workbook is created using `openpyxl.Workbook()`.
3. **Get the active sheet**: The active sheet is retrieved and its title is set to "Multiplication Table".
4. **Define font styles**: A bold font style is defined and saved for later use.
5. **Generate the multiplication table**:
	* The script iterates over the rows and columns using nested loops.
	* For the first row, it sets the column labels (1 to `max_num`) and font style.
	* For each subsequent row, it sets the row label (