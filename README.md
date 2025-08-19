# Excel Pivot Analysis Tool

A Python tool that compares two Excel files to identify pivot-friendly columns and analyze differences in their unique values. Perfect for data analysis workflows where you need to understand which columns are suitable for pivot table operations.

## Features

- **Column Validation**: Ensures both Excel files have identical column headers
- **Pivot-Friendly Analysis**: Identifies columns with repeating values suitable for pivot operations
- **Value Comparison**: Shows unique values that exist in one file but not the other
- **Test Data Generation**: Creates sample Excel files with realistic employee data for testing

## What Makes a Column "Pivot-Friendly"?

The tool identifies pivot-friendly columns by analyzing uniqueness patterns:

-  **Pivot-Friendly**: Columns with some repeated values (< 80% unique values)
  - Examples: Department, Location, Status, Category
- L **Not Pivot-Friendly**: 
  - All values identical (no variation for analysis)
  - All values unique (like Employee ID, Full Name)

## Installation

```bash
# Clone the repository
git clone <repository-url>
cd xlscompare

# Install dependencies
pip install -r requirements.txt
```

**Dependencies:**
- `pandas` - Excel file processing
- `openpyxl` - Excel file support
- `xlrd` - Legacy Excel file support

## Usage

### Generate Sample Data

Create two sample Excel files with intentional differences for testing:

```bash
python xlscompare.py --generate
```

This creates:
- `sample_data_1.xlsx` - 1,000 employees with unique values like "Boston", "Alpha Tech"
- `sample_data_2.xlsx` - 1,000 employees with different unique values like "Miami", "Beta Systems"

### Compare Excel Files

Place two Excel files (`.xls` or `.xlsx`) in the current directory and run:

```bash
python xlscompare.py
```

The tool will automatically find and compare the first two Excel files found.

## Example Output

```
Finding XLS files in current directory...
Found 2 XLS files: sample_data_1.xlsx and sample_data_2.xlsx

Extracting column headings...

Comparing column headings...
 Column headings match between sample_data_1.xlsx and sample_data_2.xlsx

Loading data from Excel files...

Analyzing pivot-friendliness for sample_data_1.xlsx (1000 rows):
------------------------------------------------------------
  Full Legal Name              | NOT pivot-friendly | All values unique
  Employee ID                  | NOT pivot-friendly | All values unique  
  Manager ID                   | NOT pivot-friendly | Too many unique values (87.2%)
  Business Title               | NOT pivot-friendly | Too many unique values (94.1%)
  Cost Center - ID             | PIVOT-FRIENDLY     | 7 unique values out of 1000 (0.7%)
  Cost Center                  | PIVOT-FRIENDLY     | 7 unique values out of 1000 (0.7%)
  Company                      | PIVOT-FRIENDLY     | 5 unique values out of 1000 (0.5%)
  Location                     | PIVOT-FRIENDLY     | 12 unique values out of 1000 (1.2%)
  Country                      | PIVOT-FRIENDLY     | 8 unique values out of 1000 (0.8%)
  Worker-Active                | PIVOT-FRIENDLY     | 2 unique values out of 1000 (0.2%)

 Found 6 pivot-friendly column(s): ['Cost Center - ID', 'Cost Center', 'Company', 'Location', 'Country', 'Worker-Active']

================================================================================
COMPARING UNIQUE VALUES IN PIVOT-FRIENDLY COLUMNS
================================================================================

Column: Location
----------------
  | Only in sample_data_1.xlsx     | Only in sample_data_2.xlsx     |
  |--------------------------------|--------------------------------|
  | Boston                         | Austin                         |
  | Seattle                        | Miami                          |
  |--------------------------------|--------------------------------|
  | Total: 2                       | Total: 2                       |

Column: Company
---------------
  | Only in sample_data_1.xlsx     | Only in sample_data_2.xlsx     |
  |--------------------------------|--------------------------------|
  | Alpha Tech                     | Beta Systems                   |
  |--------------------------------|--------------------------------|
  | Total: 1                       | Total: 1                       |

� Found differences in unique values between files.
```

## How It Works

1. **File Discovery**: Automatically finds `.xls` and `.xlsx` files in the current directory
2. **Header Validation**: Ensures both files have identical column names in the same order
3. **Pivot Analysis**: Loads full data and analyzes each column's uniqueness ratio
4. **Value Comparison**: For pivot-friendly columns, compares unique values between files
5. **Results**: Shows tabular output of differences, or confirms identical values

## Expected Column Structure

The tool is designed for structured data with columns like:

- **Unique Columns**: Employee ID, Full Legal Name (should not be pivot-friendly)
- **Pivot-Friendly Columns**: Cost Center, Location, Company, Department, Status
- **Mixed Columns**: Business Title, Manager ID (may or may not be pivot-friendly)

## Error Handling

- Stops if files have mismatched column headers
- Handles missing files gracefully with helpful suggestions
- Provides clear error messages for file reading issues
- Shows detailed analysis of why columns are/aren't pivot-friendly

## Contributing

Feel free to submit issues and enhancement requests!

## License

MIT License - see LICENSE file for details.