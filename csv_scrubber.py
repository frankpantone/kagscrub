#!/usr/bin/env python3
"""
CSV Scrubber Script

This script processes a raw CSV file and extracts only specific columns
for rows where the Dealership column contains "KUNES".

Required columns to extract:
- Column J (Dealership)
- Column N (Address)
- Column O (City)
- Column P (State)
- Column Q (Postal Code)
- Column X (VIN)
- Column BZ (Location Name)
- Column CE (RHP Address)
- Column CF (RHP City)
- Column CG (RHP State)
- Column CH (RHP Postal Code)
"""

import csv
import sys
from pathlib import Path


def scrub_csv(input_file, output_file):
    """
    Process the CSV file and extract specific columns for KUNES dealerships.
    
    Args:
        input_file (str): Path to the input CSV file
        output_file (str): Path to the output CSV file
    """
    
    # Define the column indices (0-based) for the columns we want to extract
    # Column letters converted to 0-based indices:
    # J=9, N=13, O=14, P=15, Q=16, X=23, BZ=77, CE=82, CF=83, CG=84, CH=85
    target_columns = [9, 13, 14, 15, 16, 23, 77, 82, 83, 84, 85]
    
    # Column names for the header
    column_names = [
        "Dealership",
        "Address", 
        "City",
        "State",
        "Postal Code",
        "VIN",
        "Location Name",
        "RHP Address",
        "RHP City", 
        "RHP State",
        "RHP Postal Code"
    ]
    
    try:
        with open(input_file, 'r', newline='', encoding='utf-8') as infile:
            # Use csv.reader to properly handle quoted fields and commas
            reader = csv.reader(infile)
            
            with open(output_file, 'w', newline='', encoding='utf-8') as outfile:
                writer = csv.writer(outfile)
                
                # Write the header row
                writer.writerow(column_names)
                
                # Process each row
                rows_processed = 0
                rows_with_kunes = 0
                
                for row_num, row in enumerate(reader, 1):
                    rows_processed += 1
                    
                    # Skip header row for processing, but count it
                    if row_num == 1:
                        continue
                    
                    # Check if we have enough columns
                    if len(row) <= max(target_columns):
                        print(f"Warning: Row {row_num} has insufficient columns ({len(row)}). Skipping.")
                        continue
                    
                    # Check if Dealership column (index 9) contains "KUNES"
                    dealership = row[9].strip().upper()
                    if "KUNES" in dealership:
                        rows_with_kunes += 1
                        
                        # Extract only the target columns
                        filtered_row = [row[i] if i < len(row) else '' for i in target_columns]
                        writer.writerow(filtered_row)
                
        print(f"Processing complete!")
        print(f"Total rows processed: {rows_processed}")
        print(f"Rows with KUNES dealerships: {rows_with_kunes}")
        print(f"Output saved to: {output_file}")
                
    except FileNotFoundError:
        print(f"Error: Input file '{input_file}' not found.")
        sys.exit(1)
    except Exception as e:
        print(f"Error processing CSV file: {str(e)}")
        sys.exit(1)


def main():
    """Main function to run the CSV scrubber."""
    
    # Default file names
    input_file = "raw.csv"
    output_file = "scrubbed_kunes_data.csv"
    
    # Check if input file exists
    if not Path(input_file).exists():
        print(f"Error: Input file '{input_file}' not found in current directory.")
        print("Please make sure 'raw.csv' exists in the same directory as this script.")
        sys.exit(1)
    
    print(f"Starting CSV scrubbing process...")
    print(f"Input file: {input_file}")
    print(f"Output file: {output_file}")
    print(f"Looking for dealerships containing 'KUNES'...")
    print("-" * 50)
    
    scrub_csv(input_file, output_file)


if __name__ == "__main__":
    main()
