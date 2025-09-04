import openpyxl
from openpyxl.utils import get_column_letter
import random
import os

def fill_random_values(file_path):
    """
    Prompts the user for a file path, fills random values into the
    'Stock Details' sheet of that workbook, and saves it to a new file.

    Args:
        file_path (str): The full path to the input Excel workbook.
    """
    try:
        if not os.path.exists(file_path):
            print(f"Error: The file at '{file_path}' was not found.")
            return

        print(f"Loading workbook from '{file_path}'...")
        workbook = openpyxl.load_workbook(file_path)

        # Check if the 'Stock Details' sheet exists
        if 'Stock Details' not in workbook.sheetnames:
            print("Error: The 'Stock Details' sheet was not found in the workbook.")
            return

        sheet = workbook['Stock Details']
        print("Found 'Stock Details' sheet. Starting to fill random values...")

        # Determine the last row with data
        last_row = 0
        for row in range(5, sheet.max_row + 1):
            if sheet.cell(row=row, column=1).value is None or str(sheet.cell(row=row, column=1).value).lower() == 'total':
                last_row = row - 1
                break
            if row == sheet.max_row:
                last_row = row
        
        # Columns based on your sheet layout
        qty_opening_col = 4
        rate_opening_col = 5
        value_opening_col = 6
        
        qty_inward_col = 7
        rate_inward_col = 8
        value_inward_col = 9
        
        qty_chargable_col = 10
        rate_chargable_col = 11
        value_chargable_col = 12
        
        qty_outward_col = 13
        rate_outward_col = 14
        value_outward_col = 15
        
        qty_closing_col = 16
        rate_closing_col = 17
        value_closing_col = 18

        # Loop through each item and fill in the random values
        for row in range(5, last_row + 1):
            
            # Generate random rates (reduced range to avoid large values)
            opening_rate = round(random.uniform(50, 500), 2)
            inward_rate = round(random.uniform(50, 500), 2)
            
            # Generate random quantities (reduced range for more realistic values)
            opening_qty = random.randint(10, 200)
            inward_qty = random.randint(5, 100)
            
            total_qty = opening_qty + inward_qty
            chargable_qty = random.randint(0, min(50, total_qty))
            outward_qty = random.randint(0, min(30, total_qty - chargable_qty))
            
            # Opening section
            opening_value = round(opening_qty * opening_rate, 2)
            sheet.cell(row=row, column=qty_opening_col, value=opening_qty)
            sheet.cell(row=row, column=rate_opening_col, value=opening_rate)
            sheet.cell(row=row, column=value_opening_col, value=opening_value)
            
            # Inward/Transfer section
            inward_value = round(inward_qty * inward_rate, 2)
            sheet.cell(row=row, column=qty_inward_col, value=inward_qty)
            sheet.cell(row=row, column=rate_inward_col, value=inward_rate)
            sheet.cell(row=row, column=value_inward_col, value=inward_value)
            
            # Chargable section
            chargable_value = round(chargable_qty * inward_rate, 2)
            sheet.cell(row=row, column=qty_chargable_col, value=chargable_qty)
            sheet.cell(row=row, column=rate_chargable_col, value=inward_rate)
            sheet.cell(row=row, column=value_chargable_col, value=chargable_value)
            
            # Outward/Transfer section
            outward_value = round(outward_qty * inward_rate, 2)
            sheet.cell(row=row, column=qty_outward_col, value=outward_qty)
            sheet.cell(row=row, column=rate_outward_col, value=inward_rate)
            sheet.cell(row=row, column=value_outward_col, value=outward_value)
            
            # Closing section
            closing_qty = opening_qty + inward_qty - chargable_qty - outward_qty
            closing_value = round(closing_qty * inward_rate, 2)
            sheet.cell(row=row, column=qty_closing_col, value=closing_qty)
            sheet.cell(row=row, column=rate_closing_col, value=inward_rate)
            sheet.cell(row=row, column=value_closing_col, value=closing_value)
            
            print(f"Row {row-4}: Values filled.")

        # Adjust column widths to ensure proper display
        for col in range(1, 19):  # Adjust columns 1-18
            sheet.column_dimensions[get_column_letter(col)].width = 12

        # Save the new workbook with a new filename
        base, ext = os.path.splitext(file_path)
        output_path = f"{base}_filled_v2{ext}"
        workbook.save(output_path)
        
        print(f"\nTask complete. The updated workbook has been saved to: {output_path}")

    except Exception as e:
        print(f"An error occurred: {e}")

# --- Main execution ---
if __name__ == "__main__":
    file_path = input("Please enter the full path to your Excel file (e.g., C:\\path\\to\\Working.xlsx): ")
    fill_random_values(file_path)
