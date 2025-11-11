# Excel Product ID Search Tool

A high-performance Python script for searching product IDs across multiple Excel files. Optimized to efficiently process 100-500 Excel files using parallel processing.

## Features

- **Fast Parallel Processing**: Uses multiple CPU cores to search files concurrently
- **Integer Comparison**: Converts values to integers before comparison (001 = 1)
- **Multiple Format Support**: Accepts product ID lists in .txt, .csv, or .xlsx format
- **Progress Tracking**: Real-time progress bar showing processing status
- **Comprehensive Results**: Exports matching rows with source filename and row number
- **Error Handling**: Gracefully handles missing sheets or corrupted files

## Requirements

- Python 3.7 or higher
- Dependencies listed in `requirements.txt`

## Installation

1. Clone or download this repository
2. Install required dependencies:

```bash
pip install -r requirements.txt
```

## Usage

1. Run the script:

```bash
python excel_product_search.py
```

2. When prompted, provide:
   - **Folder path**: Location containing your Excel files
   - **Product IDs file**: Path to file containing product IDs (one per line for .txt, or first column for .csv/.xlsx)

3. The script will:
   - Search all Excel files in the specified folder
   - Look for a sheet named "PRICING" in each file
   - Check if product IDs appear in the first two columns (as integers)
   - Export all matching rows to `search_results.xlsx` in the same folder

4. Press Enter to exit when complete

## Product ID File Format

### Text File (.txt)
```
123
456
789
```

### CSV File (.csv)
```csv
123
456
789
```

### Excel File (.xlsx)
Product IDs should be in the first column (Column A)

## Output Format

The results file (`search_results.xlsx`) contains:
- All columns from the original matching rows
- **Row_Number**: Original row number in the source file
- **Source_File**: Name of the Excel file where the match was found

## Performance

- **Optimized for 100-500 files**: Uses parallel processing with automatic worker scaling
- **Memory efficient**: Reads files in read-only mode
- **Fast integer conversion**: Optimized comparison algorithm
- **Progress tracking**: Real-time feedback on processing status

## How It Works

1. **Product ID Loading**: Reads and converts all product IDs to integers
2. **File Discovery**: Finds all Excel files (.xlsx, .xls, .xlsm) in the target folder
3. **Parallel Processing**: Distributes files across multiple CPU cores
4. **Sheet Search**: Looks for "PRICING" sheet in each Excel file
5. **Integer Comparison**: Converts first two columns to integers and compares
6. **Result Collection**: Aggregates all matches with metadata
7. **Export**: Saves consolidated results to Excel file

## Example

```
Excel Product ID Search Tool
======================================================================

Enter the folder path containing Excel files: /path/to/excel/files
✓ Found 250 Excel file(s)

Enter the file path containing product IDs: /path/to/product_ids.txt
✓ Loaded 150 unique product IDs

======================================================================
Searching 250 files using 8 parallel workers...
======================================================================

Processing files: 100%|████████████████| 250/250 [00:45<00:00, 5.50 file/s]

✓ Results saved to: /path/to/excel/files/search_results.xlsx
  Total matches found: 523

======================================================================

Press Enter to exit...
```

## Troubleshooting

**No results found**
- Verify that Excel files contain a sheet named "PRICING" (case-sensitive)
- Check that product IDs are in the first two columns
- Ensure product IDs are numeric values

**Performance issues**
- Close other applications to free up CPU resources
- Ensure Excel files are not corrupted
- Check available disk space for output file

**File access errors**
- Make sure Excel files are not open in another application
- Verify you have read permissions for the folder
- Check that the output location is writable

## Technical Details

- **Parallel Workers**: Automatically scales based on CPU count and file count (max 8 workers)
- **Read-Only Mode**: Files are opened in read-only mode to improve performance
- **Data-Only Mode**: Reads calculated values instead of formulas
- **Error Recovery**: Individual file errors don't stop the entire process

## License

This tool is provided as-is for internal use.
