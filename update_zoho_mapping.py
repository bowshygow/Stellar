import pandas as pd
import openpyxl
from openpyxl import load_workbook
import os

def update_zoho_composite_item_id():
    """
    Updates Zoho Books Composite Item ID in Sheet 1 by matching SKU codes
    between Composite Items Report.xlsx and zoho composit item.xlsx
    Now handles the updated structure with ID column
    """
    
    # File paths
    composite_report_file = "Composite Items Report.xlsx"
    zoho_file = "zoho composit item.xlsx"
    
    try:
        # Read the Zoho composite item data (source for mapping)
        print("Reading Zoho composite item data...")
        zoho_df = pd.read_excel(zoho_file)
        print(f"Zoho data columns: {list(zoho_df.columns)}")
        print(f"Zoho data shape: {zoho_df.shape}")
        
        # Create a mapping dictionary from Zoho data
        # Assuming columns are: Composite Item Name, Composite Item ID, SKU
        sku_to_composite_id = {}
        for _, row in zoho_df.iterrows():
            sku = str(row.iloc[2])  # SKU is in 3rd column (index 2)
            composite_id = str(row.iloc[1])  # Composite Item ID is in 2nd column (index 1)
            if sku != 'nan' and composite_id != 'nan':
                sku_to_composite_id[sku] = composite_id
        
        print(f"Created mapping for {len(sku_to_composite_id)} SKUs")
        
        # Load the Composite Items Report file
        print("Loading Composite Items Report...")
        wb = load_workbook(composite_report_file)
        ws = wb.active  # Get the active sheet (Sheet 1)
        
        # Find the column indices
        header_row = 1
        headers = [cell.value for cell in ws[header_row]]
        print(f"Headers in Composite Items Report: {headers}")
        
        # Find column indices - updated for new structure
        id_col_idx = None
        sku_col_idx = None
        zoho_sku_col_idx = None
        zoho_composite_id_col_idx = None
        
        for i, header in enumerate(headers, 1):
            if str(header).strip() == 'ID':
                id_col_idx = i
            elif 'SKU Code' in str(header):
                sku_col_idx = i
            elif 'Zoho Books SKU' in str(header):
                zoho_sku_col_idx = i
            elif 'Zoho Books Composite Item ID' in str(header):
                zoho_composite_id_col_idx = i
        
        print(f"ID column: {id_col_idx}")
        print(f"SKU Code column: {sku_col_idx}")
        print(f"Zoho Books SKU column: {zoho_sku_col_idx}")
        print(f"Zoho Books Composite Item ID column: {zoho_composite_id_col_idx}")
        
        if not all([sku_col_idx, zoho_sku_col_idx, zoho_composite_id_col_idx]):
            print("Error: Could not find required columns")
            return
        
        # Update the Composite Item IDs
        updated_count = 0
        total_rows = ws.max_row
        
        for row in range(2, total_rows + 1):  # Start from row 2 (skip header)
            # Get the ID (Zoho creator record ID) for reference
            record_id = ws.cell(row=row, column=id_col_idx).value if id_col_idx else "N/A"
            zoho_sku = ws.cell(row=row, column=zoho_sku_col_idx).value
            
            if zoho_sku and str(zoho_sku) != 'None':
                zoho_sku_str = str(zoho_sku).strip()
                
                # Try to find matching composite ID
                if zoho_sku_str in sku_to_composite_id:
                    composite_id = sku_to_composite_id[zoho_sku_str]
                    ws.cell(row=row, column=zoho_composite_id_col_idx).value = composite_id
                    updated_count += 1
                    print(f"Updated row {row} (ID: {record_id}): SKU {zoho_sku_str} -> Composite ID {composite_id}")
                else:
                    print(f"No mapping found for SKU: {zoho_sku_str} (ID: {record_id})")
            else:
                print(f"Row {row} (ID: {record_id}): No Zoho Books SKU found")
        
        # Save the updated file
        output_file = "Composite Items Report_Updated.xlsx"
        wb.save(output_file)
        
        print(f"\nUpdate completed!")
        print(f"Updated {updated_count} rows")
        print(f"Saved to: {output_file}")
        
    except FileNotFoundError as e:
        print(f"Error: File not found - {e}")
    except Exception as e:
        print(f"Error: {e}")

if __name__ == "__main__":
    update_zoho_composite_item_id()
