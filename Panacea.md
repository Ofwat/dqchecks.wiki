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
The check_sheet_structure function compares the structure of two openpyxl worksheet objects to determine if they have the same number of rows, columns, and column headers. It validates the type of the inputs, checks if either sheet is empty, compares the number of rows and columns, and ensures that the column headers (both name and order) are the same in both sheets.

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