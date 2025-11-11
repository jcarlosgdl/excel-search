#!/usr/bin/env python3
"""
Excel Product ID Search Tool
Searches multiple Excel files for product IDs and exports matching rows.
Optimized for processing 100-500 Excel files efficiently.
"""

import os
import sys
from pathlib import Path
from typing import List, Set, Tuple, Optional
from concurrent.futures import ProcessPoolExecutor, as_completed
from dataclasses import dataclass
import openpyxl
from openpyxl.worksheet.worksheet import Worksheet
import pandas as pd
from tqdm import tqdm


@dataclass
class SearchResult:
    """Container for a single search result"""
    product_id: int
    row_data: List
    row_number: int
    filename: str


def load_product_ids(file_path: str) -> Set[int]:
    """
    Load product IDs from a file (supports .txt, .csv, .xlsx).

    Args:
        file_path: Path to file containing product IDs

    Returns:
        Set of product IDs as integers
    """
    product_ids = set()
    file_ext = Path(file_path).suffix.lower()

    try:
        if file_ext == '.txt':
            with open(file_path, 'r') as f:
                for line in f:
                    line = line.strip()
                    if line and line.isdigit():
                        product_ids.add(int(line))

        elif file_ext == '.csv':
            df = pd.read_csv(file_path, header=None)
            for val in df.iloc[:, 0]:
                try:
                    product_ids.add(int(val))
                except (ValueError, TypeError):
                    continue

        elif file_ext in ['.xlsx', '.xls']:
            df = pd.read_excel(file_path, header=None)
            for val in df.iloc[:, 0]:
                try:
                    product_ids.add(int(val))
                except (ValueError, TypeError):
                    continue

        else:
            print(f"Unsupported file format: {file_ext}")
            print("Supported formats: .txt, .csv, .xlsx, .xls")
            return set()

        print(f"✓ Loaded {len(product_ids)} unique product IDs")
        return product_ids

    except Exception as e:
        print(f"Error loading product IDs from {file_path}: {e}")
        return set()


def safe_to_int(value) -> Optional[int]:
    """
    Safely convert a value to integer.

    Args:
        value: Value to convert

    Returns:
        Integer value or None if conversion fails
    """
    if value is None:
        return None

    try:
        # Handle numeric types
        if isinstance(value, (int, float)):
            return int(value)

        # Handle string types - strip whitespace
        if isinstance(value, str):
            value = value.strip()
            if value:
                # Remove any decimal points for whole numbers
                if '.' in value:
                    float_val = float(value)
                    if float_val.is_integer():
                        return int(float_val)
                return int(value)

        return None

    except (ValueError, TypeError):
        return None


def search_excel_file(args: Tuple[str, Set[int]]) -> List[SearchResult]:
    """
    Search a single Excel file for product IDs in the PRICING sheet.

    Args:
        args: Tuple of (file_path, product_ids_set)

    Returns:
        List of SearchResult objects
    """
    file_path, product_ids = args
    results = []
    filename = os.path.basename(file_path)

    try:
        # Load workbook in read-only mode for better performance
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)

        # Check if PRICING sheet exists
        if 'PRICING' not in wb.sheetnames:
            wb.close()
            return results

        ws = wb['PRICING']

        # Iterate through rows
        for row_num, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if not row or len(row) < 2:
                continue

            # Check first two columns
            col1_val = safe_to_int(row[0])
            col2_val = safe_to_int(row[1])

            # Check if either column matches any product ID
            matched_id = None
            if col1_val in product_ids:
                matched_id = col1_val
            elif col2_val in product_ids:
                matched_id = col2_val

            if matched_id is not None:
                # Convert row tuple to list and append metadata
                row_data = list(row)
                results.append(SearchResult(
                    product_id=matched_id,
                    row_data=row_data,
                    row_number=row_num,
                    filename=filename
                ))

        wb.close()

    except Exception as e:
        print(f"\nWarning: Error processing {filename}: {e}")

    return results


def get_excel_files(folder_path: str) -> List[str]:
    """
    Get all Excel files from a folder.

    Args:
        folder_path: Path to folder containing Excel files

    Returns:
        List of Excel file paths
    """
    excel_files = []
    for ext in ['*.xlsx', '*.xls', '*.xlsm']:
        excel_files.extend(Path(folder_path).glob(ext))

    return [str(f) for f in excel_files]


def save_results(results: List[SearchResult], output_path: str):
    """
    Save search results to Excel file.

    Args:
        results: List of SearchResult objects
        output_path: Path where to save the results
    """
    if not results:
        print("\n⚠ No matching product IDs found in any files.")
        return

    # Prepare data for DataFrame
    data = []
    for result in results:
        row = result.row_data + [result.row_number, result.filename]
        data.append(row)

    # Find maximum number of columns
    max_cols = max(len(row) for row in data)

    # Create column headers
    headers = [f'Column_{i+1}' for i in range(max_cols - 2)]
    headers.extend(['Row_Number', 'Source_File'])

    # Ensure all rows have same length
    for row in data:
        while len(row) < max_cols:
            row.append(None)

    # Create DataFrame and save
    df = pd.DataFrame(data, columns=headers)
    df.to_excel(output_path, index=False, engine='openpyxl')

    print(f"\n✓ Results saved to: {output_path}")
    print(f"  Total matches found: {len(results)}")


def main():
    """Main execution function"""
    print("=" * 70)
    print("Excel Product ID Search Tool")
    print("=" * 70)

    # Get folder path from user
    folder_path = input("\nEnter the folder path containing Excel files: ").strip()
    folder_path = folder_path.strip('"').strip("'")  # Remove quotes if present

    if not os.path.isdir(folder_path):
        print(f"Error: '{folder_path}' is not a valid directory.")
        input("\nPress Enter to exit...")
        return

    # Get Excel files
    excel_files = get_excel_files(folder_path)

    if not excel_files:
        print(f"\nNo Excel files found in '{folder_path}'")
        input("\nPress Enter to exit...")
        return

    print(f"\n✓ Found {len(excel_files)} Excel file(s)")

    # Get product IDs file
    product_ids_file = input("\nEnter the file path containing product IDs: ").strip()
    product_ids_file = product_ids_file.strip('"').strip("'")

    if not os.path.isfile(product_ids_file):
        print(f"Error: '{product_ids_file}' is not a valid file.")
        input("\nPress Enter to exit...")
        return

    # Load product IDs
    product_ids = load_product_ids(product_ids_file)

    if not product_ids:
        print("\nNo valid product IDs loaded. Exiting.")
        input("\nPress Enter to exit...")
        return

    # Determine optimal number of workers based on file count
    num_workers = min(os.cpu_count() or 4, len(excel_files), 8)

    print(f"\n{'=' * 70}")
    print(f"Searching {len(excel_files)} files using {num_workers} parallel workers...")
    print(f"{'=' * 70}\n")

    # Process files in parallel
    all_results = []

    with ProcessPoolExecutor(max_workers=num_workers) as executor:
        # Submit all tasks
        future_to_file = {
            executor.submit(search_excel_file, (file_path, product_ids)): file_path
            for file_path in excel_files
        }

        # Process completed tasks with progress bar
        with tqdm(total=len(excel_files), desc="Processing files", unit="file") as pbar:
            for future in as_completed(future_to_file):
                try:
                    results = future.result()
                    all_results.extend(results)
                    if results:
                        pbar.set_postfix({'matches': len(all_results)})
                except Exception as e:
                    file_path = future_to_file[future]
                    print(f"\nError processing {os.path.basename(file_path)}: {e}")
                finally:
                    pbar.update(1)

    # Save results
    output_path = os.path.join(folder_path, "search_results.xlsx")
    save_results(all_results, output_path)

    # Wait for user input before closing
    print("\n" + "=" * 70)
    input("\nPress Enter to exit...")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\nOperation cancelled by user.")
        sys.exit(0)
    except Exception as e:
        print(f"\n\nUnexpected error: {e}")
        import traceback
        traceback.print_exc()
        input("\nPress Enter to exit...")
        sys.exit(1)
