# About
Code to do initial checks on the supplied spreadsheet

# Functions

## validate_tabs_between_spreadsheets
### Purpose
The `validate_tabs_between_spreadsheets` function compares the sheet names between two openpyxl workbook objects to check if they are identical, ignoring the order of the sheets. If there are any missing sheets in either workbook, the function will return a detailed message indicating which sheets are missing from each workbook.

### Arguments:
- spreadsheet1 (openpyxl.workbook.workbook.Workbook): The first openpyxl workbook object to compare.
- spreadsheet2 (openpyxl.workbook.workbook.Workbook): The second openpyxl workbook object to compare.

### Returns
- tuple:
  - bool: True if both workbooks have the same sheet names (ignoring order), False otherwise.
  - str: A message providing details about missing sheets (if any). The message will indicate which workbook is missing which sheets.

### Raises
- ValueError: If either argument is not a valid openpyxl workbook object.
- InvalidFileException: If there is an issue with loading the workbook.
- Exception: For any unexpected errors during execution

### Example usage
```python
from openpyxl import Workbook
from dqchecks.panacea import validate_tabs_between_spreadsheets

# Creating two sample workbooks
wb1 = Workbook()
wb1.create_sheet("Sheet1")
wb1.create_sheet("Sheet2")

wb2 = Workbook()
wb2.create_sheet("Sheet1")
wb2.create_sheet("Sheet3")

# Compare sheets between the two workbooks
are_tabs_same, message = validate_tabs_between_spreadsheets(wb1, wb2)

if are_tabs_same:
    print("Both spreadsheets have the same sheet names.")
else:
    print(message)
```

### Example output
```bash
Spreadsheet 1 is missing the following sheets: Sheet3
Spreadsheet 2 is missing the following sheets: Sheet2
```

### Use Case
This function is useful for scenarios where you need to ensure that two workbooks contain the same set of sheets before performing further processing. For example, this might be useful in automated checks for consistency across multiple spreadsheets or verifying that all required worksheets are present in a batch of files.

### Example Error Handling
If either workbook is not valid
```bash
ValueError: Both arguments must be valid openpyxl workbook objects.
```

### Notes
- The comparison is case-sensitive, meaning "Sheet1" and "sheet1" will be considered different.
- The function does not compare the content of the sheets, only the sheet names.

## check_sheet_structure

### Purpose
The `check_sheet_structure` function compares the structure of two openpyxl worksheet objects to determine if they have the same number of rows, columns, and column headers. It validates the type of the inputs, checks if either sheet is empty, compares the number of rows and columns, and ensures that the column headers (both name and order) are the same in both sheets.

### Arguments
- sheet1 (openpyxl.worksheet.worksheet.Worksheet): The first openpyxl worksheet object to compare.
- sheet2 (openpyxl.worksheet.worksheet.Worksheet): The second openpyxl worksheet object to compare.

### Returns
- tuple:
  - bool: True if the structures (rows, columns, and headers) of both worksheets are the same, False otherwise.
  - str: A message providing detailed information about the cause of the discrepancy, such as different row/column counts, empty sheets, or mismatched column headers.

### Raises
- ValueError: If either argument is not a valid openpyxl worksheet object.
- TypeError: If the provided arguments are not openpyxl worksheet objects.

### Example usage
```python
from openpyxl import Workbook
from dqchecks.panacea import check_sheet_structure

# Creating two sample worksheets
wb1 = Workbook()
ws1 = wb1.active
ws1.append(["Header1", "Header2", "Header3"])  # Add column headers
ws1.append([1, 2, 3])  # Add some rows

wb2 = Workbook()
ws2 = wb2.active
ws2.append(["Header1", "Header2", "Header3"])  # Same headers
ws2.append([4, 5, 6])  # Same number of rows and columns

# Compare the structure of the two sheets
is_same, message = check_sheet_structure(ws1, ws2)

print(is_same)  # True
print(message)  # Spreadsheets 'Sheet' and 'Sheet' have the same structure
```

### Example Error Handling
- If one of the sheets is empty:
```bash
Sheet 'Sheet1' is empty.
```
- If the sheets have different numbers of rows or columns:
```bash
Different number of rows/columns: 'Sheet1' has 3 rows and 3 columns, 'Sheet2' has 2 rows and 3 columns.
```
- If the column headers do not match:
```bash
Columns are different in 'Sheet1' and 'Sheet2' at positions: Column 1: Header1 != HeaderX
```
### Notes
- The comparison of column headers is case-sensitive and checks for exact matches in both name and order.
- The function compares only the first row (the header row) to ensure that the headers match between the sheets.
- Empty sheets are those with no data (both rows and columns are empty). The function considers these sheets as invalid for comparison.

### Use Case
This function is useful when comparing the structure of two worksheets to ensure consistency. For example, it can be used when comparing data templates, validating that different spreadsheets with the same format contain identical column headers and row counts.

## compare_formulas
### Purpose
The `compare_formulas` function compares the formulas between two openpyxl worksheet objects. It ensures that both sheets have the same dimensions and compares the formulas in each corresponding cell. The function provides detailed information on any differences in formulas between the two sheets.

### Arguments
- sheet1 (openpyxl.worksheet.worksheet.Worksheet): The first worksheet to compare.
- sheet2 (openpyxl.worksheet.worksheet.Worksheet): The second worksheet to compare.

### Returns
- tuple:
  - bool: True if all formulas in both sheets are equivalent, False otherwise.
  - str: A message providing detailed information about which formulas differ, if applicable. This message includes a list of cell names (with sheet names) where the formulas are different.

### Raises
- ValueError: If either argument is not a valid openpyxl worksheet object.

### Example usage
```python
from openpyxl import Workbook
from dqchecks.panacea import compare_formulas

# Create two sample workbooks
wb1 = Workbook()
ws1 = wb1.active
ws1['A1'] = "=SUM(B1:B3)"
ws1['B1'] = 1
ws1['B2'] = 2
ws1['B3'] = 3

wb2 = Workbook()
ws2 = wb2.active
ws2['A1'] = "=SUM(B1:B3)"
ws2['B1'] = 1
ws2['B2'] = 2
ws2['B3'] = 3

# Compare the formulas between the two sheets
are_identical, message = compare_formulas(ws1, ws2)

print(are_identical)  # True
print(message)  # All formulas are equivalent.
```

### Example output
```bash
True
All formulas are equivalent.
```

### Example Error Handling
- If the sheets have different dimensions (e.g., different number of rows or columns):
```bash
Sheets have different dimensions: 'Sheet1' has 5 rows & 5 columns, 'Sheet2' has 5 rows & 4 columns.
```
- If the formulas in certain cells are different:
```bash
The following cells have different formulas:
Cell Sheet1!A1 has different formulas: 'Sheet1' has '=SUM(B1:B3)', 'Sheet2' has '=SUM(C1:C3)'.
```

### Notes
- The function compares formulas exactly as they are written in the openpyxl worksheet object. It does not evaluate the formulas; it simply compares their text representations.
- The function is useful when checking for consistency in formulas between two spreadsheets, ensuring that they perform the same calculations and are written the same way.
- If either of the sheets contains cells with values but no formulas, those cells are skipped in the comparison.

### Use Case
This function is useful when comparing two spreadsheets that should contain identical formulas across all cells. It can be used when ensuring that template formulas have been consistently applied in multiple versions of a spreadsheet or when comparing different iterations of the same workbook.

## check_formula_errors

### Purpose
The `check_formula_errors` function checks for formula errors in a given openpyxl worksheet. It scans through all cells in the sheet, identifying cells that contain formula errors (e.g., #DIV/0!, #N/A, #REF!, etc.). The function returns a boolean indicating whether there are any formula errors and provides a detailed message listing the affected cells.

### Arguments
- sheet (openpyxl.worksheet.worksheet.Worksheet): The worksheet to check for formula errors.

### Returns
- tuple:
  - bool: True if no formulas resulted in errors, False otherwise.
  - str: A message listing the cells with formula errors, including the sheet name and cell reference.

### Raises:
- ValueError: If the input is not a valid openpyxl worksheet object.

### Example Usage
```python
from openpyxl import Workbook
from dqchecks.panacea import check_formula_errors

# Create a sample workbook with formula errors
wb = Workbook()
ws = wb.active
ws['A1'] = "=1/0"  # Division by zero error
ws['A2'] = "=SUM('InvalidRange')"  # Invalid range error

# "Manually" evaluate errors.. This won't be needed if
# your spreadsheet has calculations enabled
ws['A1'].value = '#DIV/0!'
ws['A2'].value = '#REF!'

# Check for formula errors in the sheet
are_no_errors, message = check_formula_errors(ws)

print(are_no_errors)  # False
print(message)
```

### Example Output
```bash
False
Error in Sheet1!A1: #DIV/0!
Error in Sheet1!A2: #REF!
```

### Example Error Handling
- If the sheet contains a #DIV/0! error in cell A1:
```bash
Error in Sheet1!A1: #DIV/0!
```

- If the sheet contains a #REF! error in cell A2:
```bash
Error in Sheet1!A2: #REF!
```

### Notes
- When openpyxl loads Excel it does NOT evaluate formulas, meaning that if Excel has calculations disabled, and there is a division by 0 in a formula which wasn't evaluated, we will not see it!
- The function specifically looks for formula errors identified by the data_type of the cell being 'e', which is how openpyxl identifies cells containing errors in formulas.
- The known Excel error strings used in the function represent the typical errors that Excel can return when a formula has issues, such as division by zero (#DIV/0!), missing references (#REF!), and invalid function names (#NAME?).
- If no formula errors are found, the function will return a message saying "No formula errors found."
- The error messages provide the exact cell reference and error type, which can be helpful for debugging or reviewing the worksheet.

### Use Case
This function is useful for validating that a worksheet does not contain any formula errors. It can be used in automated checks or tests to ensure that calculations and references in the sheet are correct and that there are no broken formulas before processing or reporting results.
