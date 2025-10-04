"""
~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ Jalali To Gregorian ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
This program converts the Persian dates entered in column A to Gregorian and inserts them in column B.

Author: Behnam Rabieyan
Created: 2025
"""

import openpyxl
import jdatetime
import os
import re

def convert_shamsi_to_gregorian(shamsi_date_str):
    """
    Converts a Shamsi date string (e.g., '1398/11/23' or '1398-11-23')
    to a Gregorian datetime object.
    Returns None if the format is invalid.
    """
    if not isinstance(shamsi_date_str, str):
        return None
    
    # Replace slashes with dashes for consistency
    shamsi_date_str = shamsi_date_str.strip().replace('/', '-')
    
    # Check if the format is YYYY-MM-DD
    if not re.match(r"^\d{4}-\d{1,2}-\d{1,2}$", shamsi_date_str):
        return None
        
    try:
        parts = list(map(int, shamsi_date_str.split('-')))
        shamsi_date = jdatetime.date(parts[0], parts[1], parts[2])
        return shamsi_date.togregorian()
    except (ValueError, TypeError, IndexError):
        # Handles invalid dates like month 13, day 32, etc.
        return None

def process_excel_file(file_path):
    """
    Reads an Excel file, converts Shamsi dates in column A to Gregorian
    in column B, and saves to a new file.
    """
    try:
        # Load the workbook and select the active sheet
        workbook = openpyxl.load_workbook(file_path)
        sheet = workbook.active
        print(f"Sheet '{sheet.title}' selected for processing.")
        
        # Add a header for the new column if it doesn't exist
        if sheet.cell(row=1, column=2).value is None:
            sheet.cell(row=1, column=2).value = "Gregorian Date"

        # Iterate over all rows in column A that have a value
        # We start from row 2 to skip the header
        processed_count = 0
        failed_count = 0
        for row_index in range(2, sheet.max_row + 1):
            shamsi_cell = sheet.cell(row=row_index, column=1)
            shamsi_date_str = shamsi_cell.value
            
            if shamsi_date_str:
                gregorian_date = convert_shamsi_to_gregorian(str(shamsi_date_str))
                
                gregorian_cell = sheet.cell(row=row_index, column=2)
                if gregorian_date:
                    # Write the converted date to column B
                    gregorian_cell.value = gregorian_date
                    # Optional: Format the cell to display date as YYYY-MM-DD
                    gregorian_cell.number_format = 'YYYY-MM-DD'
                    processed_count += 1
                else:
                    # If conversion fails, write an error message
                    gregorian_cell.value = "Invalid Format"
                    failed_count += 1
                    print(f"Warning: Could not convert date in row {row_index}: '{shamsi_date_str}'")

        print("\n--- Conversion Report ---")
        print(f"Successfully converted dates: {processed_count}")
        print(f"Failed conversions: {failed_count}")

        # Create the new file name
        dir_name, base_name = os.path.split(file_path)
        file_name, file_ext = os.path.splitext(base_name)
        new_file_path = os.path.join(dir_name, f"{file_name}_converted{file_ext}")

        # Save the workbook to the new file
        workbook.save(new_file_path)
        print(f"\nSuccessfully saved the converted file to:\n{new_file_path}")

    except FileNotFoundError:
        print(f"Error: The file '{file_path}' was not found.")
    except Exception as e:
        print(f"An unexpected error occurred: {e}")

if __name__ == "__main__":
    # Get the file path from the user
    excel_file = input("Please enter the full path to your Excel file and press Enter:\n")
    
    if os.path.exists(excel_file):
        process_excel_file(excel_file)
    else:
        print("The file path you entered does not exist. Please check the path and try again.")


