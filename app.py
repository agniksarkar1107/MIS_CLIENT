import streamlit as st
import openpyxl
from openpyxl.styles import Font, Alignment
import io
import os

def create_schedule_pl_sheet(workbook):
    """Create exact Schedule PL sheet with all formulas and styling"""
    
    # Create or get Schedule PL sheet
    if 'Schedule PL' in workbook.sheetnames:
        schedule_sheet = workbook['Schedule PL']
        schedule_sheet.delete_rows(1, schedule_sheet.max_row)
    else:
        schedule_sheet = workbook.create_sheet('Schedule PL')
    
    # Define fonts and alignments
    arial_10_italic = Font(name='Arial', size=10, italic=True)
    arial_10_bold_italic = Font(name='Arial', size=10, bold=True, italic=True)
    arial_12_italic = Font(name='Arial', size=12, italic=True)
    calibri_11 = Font(name='Calibri', size=11)
    calibri_11_normal = Font(name='Calibri', size=11, italic=False)
    
    center_center = Alignment(horizontal='center', vertical='center')
    left_center = Alignment(horizontal='left', vertical='center')
    
    # Define all row data
    row_data = [
        # Row 1
        (None, 'Period ended 31.03.2025', arial_10_italic, arial_10_italic, left_center, center_center),
        # Row 2
        ('Schedule 10', ' Rs.        P.', arial_10_bold_italic, arial_12_italic, center_center, center_center),
        # Row 3
        ('Materials and Operating Expenses', None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 4
        ('Consumption of Materials', None, arial_10_bold_italic, arial_10_italic, left_center, None),
        # Rows 5-17: Stock items
        ('TMT', "=VLOOKUP($A5,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('TMT Bar', "=VLOOKUP($A6,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('Cement', "=VLOOKUP($A7,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('HSD', "=VLOOKUP($A8,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('Binding Wire', "=VLOOKUP($A9,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('Sand', "=VLOOKUP($A10,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('Stone Chips 10 MM', "=VLOOKUP($A11,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('Stone Chips 20 MM', "=VLOOKUP($A12,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('Bricks', "=VLOOKUP($A13,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('Stone Dust 0MM', "=VLOOKUP($A14,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('Admixture', "=VLOOKUP($A15,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('MS ANGLE', "=VLOOKUP($A16,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        ('Spares & Consumables', "=VLOOKUP($A17,'Stock Details'!$B$5:$R$17,17,FALSE)", arial_10_italic, arial_10_italic, left_center, None),
        # Row 18
        ('Trading Sale', '=VLOOKUP("SALES ACCOUNT-TRADING",\'TB as on 31.03.2025\'!B5:F194,5,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 19
        ('Materials Cost for Adv, Recvd. From Client', 0, arial_10_italic, arial_10_italic, left_center, None),
        # Row 20
        (None, '=SUM(B5:B19)', arial_10_italic, arial_10_bold_italic, left_center, left_center),
        # Row 21
        (None, None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 22
        (None, None, arial_10_bold_italic, calibri_11, left_center, None),
        # Row 23
        ('Hire Charges of Equipment/Machineries', None, arial_10_bold_italic, calibri_11, left_center, None),
        # Row 24
        ('Hire Charges-Outsiders', None, arial_10_bold_italic, calibri_11, left_center, None),
        # Row 25
        ('Hire Charges of JCB', None, arial_10_italic, calibri_11, left_center, None),
        # Row 26
        ('Hire Charges of Excavator', '=VLOOKUP("Hire Charges of Excavator",\'TB as on 31.03.2025\'!B11:F200,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 27
        ('Hire Charges of Hyva', None, arial_10_italic, calibri_11, left_center, None),
        # Row 28
        ('Hire Charges of Ajax', None, arial_10_italic, calibri_11, left_center, None),
        # Row 29
        ('Hire Charges of Tractor', '=VLOOKUP("Hire Charges of Tractor",\'TB as on 31.03.2025\'!B14:F203,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 30
        ('Hire Charges of DG', '=VLOOKUP("HIRE CHARGES OF DIESEL GENERA",\'TB as on 31.03.2025\'!B15:F204,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 31
        ('Hire Charges of Truck', '=VLOOKUP("Hire Charges of Truck",\'TB as on 31.03.2025\'!B16:F205,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 32
        ('Hire Charges of Pickup Van', '=VLOOKUP("Hire Charges of Pickup Van",\'TB as on 31.03.2025\'!B17:F206,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 33
        ('Hire Charges of Dumper', '=VLOOKUP("Hire Charges of Dumper",\'TB as on 31.03.2025\'!B18:F207,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 34
        (None, '=SUM(B25:B33)', arial_10_bold_italic, arial_10_bold_italic, left_center, left_center),
        # Row 35
        (None, None, arial_10_bold_italic, calibri_11_normal, left_center, None),
        # Row 36
        ('Hire Charges-Co.', None, arial_10_bold_italic, calibri_11_normal, left_center, None),
        # Row 37
        (None, None, arial_10_italic, calibri_11_normal, left_center, None),
        # Row 38
        (None, '=SUM(B37:B37)', arial_10_bold_italic, arial_10_italic, left_center, left_center),
        # Row 39
        (None, None, arial_10_bold_italic, calibri_11_normal, left_center, None),
        # Row 40
        ('Total Hire Charge', '=B38+B34', arial_10_bold_italic, arial_10_italic, left_center, left_center),
        # Row 41
        (None, None, arial_10_bold_italic, calibri_11_normal, left_center, None),
        # Row 42
        ('Contractual/Labour Charges', None, arial_10_italic, arial_10_italic, left_center, left_center),
        # Row 43
        ('Contractual Cost _ Advance Recpt. From Client', None, arial_10_italic, arial_10_italic, left_center, left_center),
        # Row 44
        ('Transporting Charges', '=VLOOKUP("TRANSPORTATION & FREIGHT",\'TB as on 31.03.2025\'!B31:F220,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 45
        ('Consultancy Charges', '=VLOOKUP("Consultancy Charges",\'TB as on 31.03.2025\'!B32:F221,4,FALSE)+VLOOKUP("LEGAL EXPENSES",\'TB as on 31.03.2025\'!B32:F221,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 46
        ('Site Expenses', '=VLOOKUP("Site Expenses",\'TB as on 31.03.2025\'!B33:F222,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 47
        ('Repair & Maintenance', '=VLOOKUP("INSTALLATION CHARGES",\'TB as on 31.03.2025\'!B34:F223,4,FALSE)+VLOOKUP("REPAIR & MAINTENANCE-OPERATING",\'TB as on 31.03.2025\'!B34:F223,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 48
        ('Loading & Unloading', '=VLOOKUP("LOADING & UNLOADING CHG-OPERAT",\'TB as on 31.03.2025\'!B35:F224,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 49
        ('Site Development ', '=VLOOKUP("SITE DEVELOPMENT EXPENSES",\'TB as on 31.03.2025\'!B36:F225,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 50
        ('Testing Charges', '=VLOOKUP("TESTING CHARGES",\'TB as on 31.03.2025\'!B37:F226,4,FALSE)+VLOOKUP("TESTING & CALIBRATION CHARGES",\'TB as on 31.03.2025\'!B37:F226,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 51
        ('wip', None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 52
        ('Royalty Expenses(Paid)', None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 53
        ('Royalty deducted by Client', None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 54
        ('Royalty (Provision) for Earth', None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 55
        ('Royalty (Provision) for Concrete', None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 56
        ('Electricity Expenses', '=VLOOKUP("ELECTRICITY EXPENSES",\'TB as on 31.03.2025\'!B43:F232,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 57
        ('Weighment Charges', '=VLOOKUP("WEIGHMENT CHARGES",\'TB as on 31.03.2025\'!B44:F233,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 58
        ('Mobilisation Charges', None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 59
        ('Provision for COS Work', None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 60
        ('Expense related to Unbilled of GST', None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 61
        (None, '=SUM(B43:B60)', arial_10_italic, arial_10_italic, left_center, left_center),
        # Row 62
        (None, '=B20+B40+B42+B61', arial_10_bold_italic, arial_10_bold_italic, left_center, left_center),
        # Row 63
        ('Direct Overheads', None, arial_10_bold_italic, arial_10_bold_italic, left_center, left_center),
        # Row 64
        ('Provision For Contingencies ', None, arial_10_italic, calibri_11_normal, left_center, None),
        # Row 65
        ('TDS Deducted ', None, arial_10_italic, arial_10_bold_italic, left_center, left_center),
        # Row 66
        ('TDS to be Deducted ', None, arial_10_italic, arial_10_bold_italic, left_center, left_center),
        # Row 67
        ('Labour Cess ', None, arial_10_italic, arial_10_bold_italic, left_center, left_center),
        # Row 68
        ('Labour Cess to be Deducted ', None, arial_10_italic, arial_10_bold_italic, left_center, left_center),
        # Row 69
        ('GST on Debtors upto 30.06.2017', None, arial_10_italic, arial_10_bold_italic, left_center, left_center),
        # Row 70
        ('GST on Sales-July 2017 onwards', None, arial_10_italic, arial_10_bold_italic, left_center, left_center),
        # Rows 71-77: Empty rows
        (None, None, arial_10_bold_italic, arial_10_italic, left_center, left_center),
        (None, None, arial_10_bold_italic, arial_10_bold_italic, left_center, left_center),
        (None, None, arial_10_italic, arial_10_italic, left_center, left_center),
        (None, None, arial_10_italic, arial_10_italic, left_center, left_center),
        (None, None, arial_10_italic, arial_10_italic, left_center, left_center),
        (None, None, arial_10_italic, arial_10_italic, left_center, left_center),
        (None, None, arial_10_italic, arial_10_italic, left_center, left_center),
        # Row 78
        ('Schedule 11', ' Rs.        P.', arial_10_bold_italic, arial_12_italic, center_center, center_center),
        # Row 79
        ('Employee Cost ', None, arial_10_bold_italic, calibri_11_normal, left_center, None),
        # Rows 80-84: Employee cost items
        ('Salary', None, arial_10_italic, arial_10_italic, left_center, left_center),
        ('Arear Salary', None, arial_10_italic, arial_10_italic, left_center, left_center),
        ('Staff Welfare', None, arial_10_italic, arial_10_italic, left_center, left_center),
        ('Watch & Wards', None, arial_10_italic, arial_10_italic, left_center, left_center),
        ('Mess Expenses', None, arial_10_italic, arial_10_italic, left_center, left_center),
        # Row 85
        (None, None, arial_10_italic, arial_10_italic, left_center, left_center),
        # Row 86
        (None, '=SUM(B80:B85)', arial_10_italic, arial_10_bold_italic, left_center, left_center),
        # Row 87
        (None, None, arial_10_italic, arial_10_italic, left_center, left_center),
        # Rows 88-89: Empty
        (None, None, calibri_11_normal, calibri_11_normal, None, None),
        (None, None, calibri_11_normal, calibri_11_normal, None, None),
        # Row 90
        (None, '=B77', arial_10_italic, arial_10_italic, left_center, center_center),
        # Row 91
        ('Schedule 12', ' Rs.        P.', arial_10_bold_italic, arial_12_italic, center_center, center_center),
        # Row 92
        ('Administration and Other Expenses', None, arial_10_bold_italic, calibri_11_normal, left_center, None),
        # Row 93
        ('Postage & Stamp', '=VLOOKUP("POSTAGE & COURIER",\'TB as on 31.03.2025\'!B80:F269,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 94
        ('Car Hire Charges', '=VLOOKUP("CAR HIRE CHARGES",\'TB as on 31.03.2025\'!B81:F270,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 95
        ('Printing & Stationery', '=VLOOKUP("PRINTING & STATIONERY",\'TB as on 31.03.2025\'!B82:F271,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 96
        ('Tour & Travels', '=VLOOKUP("TOUR & TRAVELS",\'TB as on 31.03.2025\'!B83:F272,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 97
        ('Lease Rent', None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 98
        ('Rent', '=VLOOKUP("rent",\'TB as on 31.03.2025\'!B85:F274,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 99
        ('Office Expenses', '=VLOOKUP("OFFICE EXPENSES",\'TB as on 31.03.2025\'!B86:F275,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 100
        ('Hotel Charges', '=VLOOKUP("HOTEL CHARGES",\'TB as on 31.03.2025\'!B87:F276,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 101
        ('Conveyance', '=VLOOKUP("CONVEYANCE",\'TB as on 31.03.2025\'!B88:F277,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 102
        ('Vehicle Running Exp.', '=VLOOKUP("VEHICLE RUNNING & MAINT. EXP.",\'TB as on 31.03.2025\'!B89:F278,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 103
        ('Insurance Charges', '=VLOOKUP("INSURANCE CHARGES",\'TB as on 31.03.2025\'!B90:F279,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 104
        ('Registration Charges', '=VLOOKUP("REGISTRATION CHARGES",\'TB as on 31.03.2025\'!B91:F280,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 105
        ('General Expenses', '=VLOOKUP("GENERAL EXPENSES",\'TB as on 31.03.2025\'!B92:F281,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 106
        ('Refreshment Expenses', '=VLOOKUP("REFRESHMENT EXPENSES",\'TB as on 31.03.2025\'!B93:F282,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 107
        ('Telephone And Fax Expenses', '=VLOOKUP("TELEPHONE AND FAX EXPENSES",\'TB as on 31.03.2025\'!B94:F283,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 108
        ('Amc Charges', '=VLOOKUP("WEIGHMENT CHARGES",\'TB as on 31.03.2025\'!B95:F284,4,FALSE)+VLOOKUP("INTERNET EXPENSES",\'TB as on 31.03.2025\'!B95:F284,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 109
        ('Donation', '=VLOOKUP("DONATION",\'TB as on 31.03.2025\'!B96:F285,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 110
        ('Round off', None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 111
        ('Labour Licenses Fees', '=VLOOKUP("LABOUR LICENSES FEES",\'TB as on 31.03.2025\'!B98:F287,4,FALSE)', arial_10_italic, arial_10_italic, left_center, None),
        # Row 112
        (None, '=SUM(B93:B111)', arial_10_italic, arial_10_bold_italic, left_center, left_center),
        # Rows 113-115: Empty
        (None, None, arial_10_italic, arial_10_italic, left_center, left_center),
        (None, None, arial_10_italic, arial_10_italic, left_center, left_center),
        (None, None, arial_10_italic, arial_10_italic, left_center, left_center),
        # Row 116
        (None, '=+B90', arial_10_italic, arial_10_italic, left_center, center_center),
        # Row 117
        ('Schedule 13', ' Rs.        P.', arial_10_bold_italic, arial_12_italic, center_center, center_center),
        # Row 118
        ('Financial Expenses', None, arial_10_bold_italic, calibri_11_normal, left_center, None),
        # Rows 119-120: Financial items
        ('Bank Charges & Commission', None, arial_10_italic, arial_10_italic, left_center, None),
        ('Interest to HO', None, arial_10_italic, arial_10_italic, left_center, center_center),
        # Row 121
        (None, None, arial_10_italic, arial_10_italic, left_center, None),
        # Row 122
        (None, '=SUM(B119:B121)', arial_10_italic, arial_10_italic, left_center, left_center),
        # Row 123
        (None, None, arial_10_italic, arial_10_italic, left_center, left_center),
    ]
    
    # Apply all row data
    for i, (a_val, b_val, a_font, b_font, a_align, b_align) in enumerate(row_data, 1):
        # Column A
        schedule_sheet[f'A{i}'] = a_val
        schedule_sheet[f'A{i}'].font = a_font
        if a_align:
            schedule_sheet[f'A{i}'].alignment = a_align
        
        # Column B
        schedule_sheet[f'B{i}'] = b_val
        schedule_sheet[f'B{i}'].font = b_font
        if b_align:
            schedule_sheet[f'B{i}'].alignment = b_align
    
    # Set column widths
    schedule_sheet.column_dimensions['A'].width = 40
    schedule_sheet.column_dimensions['B'].width = 20
    
    return workbook

def process_excel_file(uploaded_file):
    """Process uploaded Excel file and create Schedule PL"""
    try:
        workbook = openpyxl.load_workbook(uploaded_file)
        
        # Check required sheets
        required_sheets = ['Stock Details', 'TB as on 31.03.2025']
        missing_sheets = [sheet for sheet in required_sheets if sheet not in workbook.sheetnames]
        
        if missing_sheets:
            return None, f"Missing required sheets: {', '.join(missing_sheets)}"
        
        # Create Schedule PL
        workbook = create_schedule_pl_sheet(workbook)
        
        # Save to bytes
        output = io.BytesIO()
        workbook.save(output)
        output.seek(0)
        
        return output, "Success"
        
    except Exception as e:
        return None, f"Error processing file: {str(e)}"

def main():
    st.set_page_config(
        page_title="Schedule PL Generator",
        page_icon="📊",
        layout="wide"
    )
    
    st.title("📊 Schedule PL Generator")
    st.markdown("Upload an Excel file with 'Stock Details' and 'TB as on 31.03.2025' sheets to generate Schedule PL")
    
    # File upload
    uploaded_file = st.file_uploader(
        "Choose an Excel file",
        type=['xlsx', 'xls'],
        help="Upload an Excel file containing 'Stock Details' and 'TB as on 31.03.2025' worksheets"
    )
    
    if uploaded_file is not None:
        st.success(f"File uploaded: {uploaded_file.name}")
        
        if st.button("Generate Schedule PL", type="primary"):
            with st.spinner("Processing file..."):
                result, message = process_excel_file(uploaded_file)
                
                if result is not None:
                    st.success("✅ Schedule PL generated successfully!")
                    
                    # Download button
                    st.download_button(
                        label="📥 Download Updated Excel File",
                        data=result.getvalue(),
                        file_name=f"schedule_pl_{uploaded_file.name}",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                    
                else:
                    st.error(f"❌ {message}")
    
    # Instructions
    st.markdown("---")
    st.markdown("### 📝 Instructions")
    st.markdown("""
    1. **Prepare your Excel file** with:
       - `Stock Details` worksheet
       - `TB as on 31.03.2025` worksheet
    
    2. **Upload the file** using the file uploader above
    
    3. **Click "Generate Schedule PL"** to create the Schedule PL worksheet
    
    4. **Download the updated file** with the new Schedule PL sheet
    
    The generated Schedule PL includes all formulas from the original Working.xlsx file.
    """)

if __name__ == "__main__":
    main()
