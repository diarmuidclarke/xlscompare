import glob
import pandas as pd
import argparse
from data_generator import generate_excel_file


def find_xls_files():
    """Find all XLS files in the current directory."""
    xls_files = glob.glob("*.xls") + glob.glob("*.xlsx")
    return xls_files


def get_column_headings(file_path):
    """Extract column headings from the first worksheet of an Excel file."""
    try:
        # Read the Excel file, using the first sheet
        df = pd.read_excel(file_path, sheet_name=0, nrows=0)  # Only read headers
        return list(df.columns)
    except Exception as e:
        print(f"Error reading {file_path}: {e}")
        return None


def load_excel_data(file_path):
    """Load full data from Excel file."""
    try:
        df = pd.read_excel(file_path, sheet_name=0)
        return df
    except Exception as e:
        print(f"Error loading data from {file_path}: {e}")
        return None


def analyze_pivot_friendliness(df, file_name):
    """Analyze which columns are pivot-friendly."""
    if df is None or df.empty:
        return []
    
    pivot_friendly_columns = []
    total_rows = len(df)
    
    print(f"\nAnalyzing pivot-friendliness for {file_name} ({total_rows} rows):")
    print("-" * 60)
    
    for column in df.columns:
        # Remove null/empty values for analysis
        non_null_values = df[column].dropna()
        unique_count = non_null_values.nunique()
        non_null_count = len(non_null_values)
        
        if non_null_count == 0:
            status = "SKIP (all null)"
            reason = "No data to analyze"
        elif unique_count == 1:
            status = "NOT pivot-friendly"
            reason = "All values identical"
        elif unique_count == non_null_count:
            status = "NOT pivot-friendly"
            reason = "All values unique"
        else:
            # Calculate uniqueness ratio
            uniqueness_ratio = unique_count / non_null_count
            if uniqueness_ratio < 0.8:  # Less than 80% unique values
                status = "PIVOT-FRIENDLY"
                reason = f"{unique_count} unique values out of {non_null_count} ({uniqueness_ratio:.1%})"
                pivot_friendly_columns.append(column)
            else:
                status = "NOT pivot-friendly"
                reason = f"Too many unique values ({uniqueness_ratio:.1%})"
        
        print(f"  {column:30} | {status:15} | {reason}")
    
    return pivot_friendly_columns


def find_pivot_friendly_columns(file1_path, file2_path):
    """Find pivot-friendly columns that exist in both files."""
    print("Loading data from Excel files...")
    
    df1 = load_excel_data(file1_path)
    df2 = load_excel_data(file2_path)
    
    if df1 is None or df2 is None:
        print("Failed to load data from one or both files.")
        return None
    
    pivot1 = analyze_pivot_friendliness(df1, file1_path)
    pivot2 = analyze_pivot_friendliness(df2, file2_path)
    
    # Find columns that are pivot-friendly in both files
    common_pivot_friendly = list(set(pivot1) & set(pivot2))
    
    print(f"\n" + "="*60)
    print("PIVOT-FRIENDLY ANALYSIS RESULTS:")
    print(f"File 1 pivot-friendly columns: {pivot1}")
    print(f"File 2 pivot-friendly columns: {pivot2}")
    print(f"Common pivot-friendly columns: {common_pivot_friendly}")
    
    return common_pivot_friendly, df1, df2


def compare_pivot_column_values(df1, df2, pivot_columns, file1_name, file2_name):
    """Compare unique values in pivot-friendly columns between two files."""
    if not pivot_columns:
        return
    
    print(f"\n" + "="*80)
    print("COMPARING UNIQUE VALUES IN PIVOT-FRIENDLY COLUMNS")
    print("="*80)
    
    has_differences = False
    
    for column in pivot_columns:
        print(f"\nColumn: {column}")
        print("-" * (len(column) + 8))
        
        # Get unique values from both files (excluding nulls)
        values1 = set(df1[column].dropna().unique())
        values2 = set(df2[column].dropna().unique())
        
        # Find differences
        only_in_file1 = values1 - values2
        only_in_file2 = values2 - values1
        
        if only_in_file1 or only_in_file2:
            has_differences = True
            
            # Create table showing differences
            max_rows = max(len(only_in_file1), len(only_in_file2))
            
            # Convert to sorted lists for consistent display
            list1 = sorted(list(only_in_file1))
            list2 = sorted(list(only_in_file2))
            
            # Pad shorter list with empty strings
            while len(list1) < max_rows:
                list1.append("")
            while len(list2) < max_rows:
                list2.append("")
            
            # Print table header
            file1_header = f"Only in {file1_name}"
            file2_header = f"Only in {file2_name}"
            col_width = max(30, len(file1_header), len(file2_header))
            
            print(f"{'':2}| {file1_header:<{col_width}} | {file2_header:<{col_width}} |")
            print(f"{'':2}|{'-'*(col_width+2)}|{'-'*(col_width+2)}|")
            
            # Print table rows
            for i in range(max_rows):
                val1 = list1[i] if i < len(list1) else ""
                val2 = list2[i] if i < len(list2) else ""
                print(f"{'':2}| {val1:<{col_width}} | {val2:<{col_width}} |")
            
            # Summary counts
            print(f"{'':2}|{'-'*(col_width+2)}|{'-'*(col_width+2)}|")
            print(f"{'':2}| Total: {len(only_in_file1):<{col_width-7}} | Total: {len(only_in_file2):<{col_width-7}} |")
        else:
            print(f"{'':2}✓ No differences found - both files have identical unique values")
            common_values = sorted(list(values1))
            print(f"{'':2}  Common values ({len(common_values)}): {', '.join(map(str, common_values[:10]))}")
            if len(common_values) > 10:
                print(f"{'':2}  ... and {len(common_values)-10} more")
    
    if not has_differences:
        print(f"\n✓ All pivot-friendly columns have identical unique values between files!")
    else:
        print(f"\n⚠ Found differences in unique values between files.")
    
    return has_differences


def compare_column_headings(file1_headers, file2_headers, file1_name, file2_name):
    """Compare column headings between two files."""
    if file1_headers is None or file2_headers is None:
        print("Could not compare headers due to reading errors.")
        return False
    
    if file1_headers == file2_headers:
        print(f"✓ Column headings match between {file1_name} and {file2_name}")
        print(f"Headers: {file1_headers}")
        return True
    else:
        print(f"✗ Column headings do not match:")
        print(f"  {file1_name}: {file1_headers}")
        print(f"  {file2_name}: {file2_headers}")
        return False


def main():
    parser = argparse.ArgumentParser(description="Compare Excel files and analyze pivot-friendly columns")
    parser.add_argument("--generate", action="store_true", 
                       help="Generate sample Excel files with employee data")
    
    args = parser.parse_args()
    
    if args.generate:
        # Generate two sample files for testing with different variants
        print("Generating sample Excel files with different unique values...")
        generate_excel_file("sample_data_1.xlsx", 1000, "A")
        print()
        generate_excel_file("sample_data_2.xlsx", 1000, "B")
        print("\n✓ Generated two sample Excel files with different unique values for testing!")
        print("Expected differences:")
        print("  - File A has: Boston, Seattle locations; Alpha Tech company")
        print("  - File B has: Miami, Austin locations; Beta Systems company; R&D cost center")
        return
    
    # Normal comparison mode
    print("Finding XLS files in current directory...")
    
    xls_files = find_xls_files()
    
    if len(xls_files) == 0:
        print("No XLS/XLSX files found in the current directory.")
        print("Use --generate to create sample files for testing.")
        return
    elif len(xls_files) == 1:
        print(f"Only one XLS file found: {xls_files[0]}")
        print("Need at least two files to compare.")
        print("Use --generate to create sample files for testing.")
        return
    elif len(xls_files) > 2:
        print(f"Found {len(xls_files)} XLS files:")
        for i, file in enumerate(xls_files, 1):
            print(f"  {i}. {file}")
        print("Using the first two files for comparison.")
        xls_files = xls_files[:2]
    else:
        print(f"Found 2 XLS files: {xls_files[0]} and {xls_files[1]}")
    
    file1, file2 = xls_files[0], xls_files[1]
    
    print(f"\nExtracting column headings...")
    headers1 = get_column_headings(file1)
    headers2 = get_column_headings(file2)
    
    print(f"\nComparing column headings...")
    match = compare_column_headings(headers1, headers2, file1, file2)
    
    if not match:
        print("\nStopping processing due to column heading mismatch.")
        return
    
    print("\nColumn headings match! Proceeding to pivot analysis...")
    
    # Find pivot-friendly columns
    result = find_pivot_friendly_columns(file1, file2)
    
    if result is None:
        print("\nStopping processing due to data loading errors.")
        return
    
    pivot_columns, df1, df2 = result
    
    if len(pivot_columns) == 0:
        print("\n" + "!"*60)
        print("NO PIVOT-FRIENDLY COLUMNS FOUND!")
        print("All columns are either:")
        print("  - Completely uniform (all values identical)")
        print("  - Too unique (each value appears only once or very rarely)")
        print("  - Present in only one file")
        print("Stopping processing - no meaningful pivot analysis possible.")
        print("!"*60)
        return
    
    print(f"\n✓ Found {len(pivot_columns)} pivot-friendly column(s): {pivot_columns}")
    
    # Compare unique values in pivot-friendly columns
    has_differences = compare_pivot_column_values(df1, df2, pivot_columns, file1, file2)
    
    if has_differences:
        print(f"\nProcessing complete - found differences in pivot column values.")
    else:
        print(f"\nProcessing complete - all pivot columns have identical values.")
    
    print("Ready for further processing...")


if __name__ == "__main__":
    main()
