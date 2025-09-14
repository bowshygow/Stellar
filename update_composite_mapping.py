import pandas as pd
import openpyxl
from openpyxl import load_workbook
import os

def update_composite_mapping():
    """
    Two-step mapping process:
    1. Map SKU Code → Zoho Books SKU (from Composite Items Report.xlsx to Composite Items Report with zoho creator id.xlsx)
    2. Map Zoho Books SKU → Zoho Books Composite Item ID (using zoho composit item.xlsx)
    """
    
    # File paths
    source_file = "Composite Items Report.xlsx"  # Source for Zoho Books SKU
    target_file = "Composite Items Report with zoho creator id.xlsx"  # File to update
    zoho_file = "zoho composit item.xlsx"  # Source for Composite Item ID mapping
    
    try:
        print("=== STEP 1: Reading source data ===")
        
        # Read the source file (Composite Items Report.xlsx)
        print("Reading Composite Items Report.xlsx...")
        source_df = pd.read_excel(source_file)
        print(f"Source data columns: {list(source_df.columns)}")
        print(f"Source data shape: {source_df.shape}")
        
        # Create SKU Code → Zoho Books SKU mapping
        sku_to_zoho_sku = {}
        for _, row in source_df.iterrows():
            sku_code = str(row['SKU Code']).strip() if pd.notna(row['SKU Code']) else ""
            zoho_sku = str(row['Zoho Books SKU']).strip() if pd.notna(row['Zoho Books SKU']) else ""
            
            if sku_code and zoho_sku and sku_code != 'nan' and zoho_sku != 'nan':
                sku_to_zoho_sku[sku_code] = zoho_sku
        
        print(f"Created SKU Code → Zoho Books SKU mapping for {len(sku_to_zoho_sku)} items")
        
        # Read the Zoho composite item data
        print("Reading zoho composit item.xlsx...")
        zoho_df = pd.read_excel(zoho_file)
        print(f"Zoho data columns: {list(zoho_df.columns)}")
        print(f"Zoho data shape: {zoho_df.shape}")
        
        # Create Zoho Books SKU → Composite Item ID mapping
        zoho_sku_to_composite_id = {}
        for _, row in zoho_df.iterrows():
            zoho_sku = str(row.iloc[2]).strip() if pd.notna(row.iloc[2]) else ""  # SKU is in 3rd column
            composite_id = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else ""  # Composite Item ID is in 2nd column
            
            if zoho_sku and composite_id and zoho_sku != 'nan' and composite_id != 'nan':
                zoho_sku_to_composite_id[zoho_sku] = composite_id
        
        print(f"Created Zoho Books SKU → Composite Item ID mapping for {len(zoho_sku_to_composite_id)} items")
        
        print("\n=== STEP 2: Loading target file ===")
        
        # Load the target file
        print("Loading Composite Items Report with zoho creator id.xlsx...")
        wb = load_workbook(target_file)
        ws = wb.active
        
        # Find column indices
        header_row = 1
        headers = [cell.value for cell in ws[header_row]]
        print(f"Target file headers: {headers}")
        
        # Find column indices
        sku_code_col_idx = None
        zoho_sku_col_idx = None
        zoho_composite_id_col_idx = None
        
        for i, header in enumerate(headers, 1):
            if 'SKU Code' in str(header):
                sku_code_col_idx = i
            elif 'Zoho Books SKU' in str(header):
                zoho_sku_col_idx = i
            elif 'Zoho Books Composite Item ID' in str(header):
                zoho_composite_id_col_idx = i
        
        print(f"SKU Code column: {sku_code_col_idx}")
        print(f"Zoho Books SKU column: {zoho_sku_col_idx}")
        print(f"Zoho Books Composite Item ID column: {zoho_composite_id_col_idx}")
        
        if not all([sku_code_col_idx, zoho_sku_col_idx, zoho_composite_id_col_idx]):
            print("Error: Could not find required columns in target file")
            return
        
        print("\n=== STEP 3: Updating target file ===")
        
        # Update the target file
        zoho_sku_updated = 0
        composite_id_updated = 0
        total_rows = ws.max_row
        
        for row in range(2, total_rows + 1):  # Start from row 2 (skip header)
            sku_code = ws.cell(row=row, column=sku_code_col_idx).value
            current_zoho_sku = ws.cell(row=row, column=zoho_sku_col_idx).value
            
            if sku_code:
                sku_code_str = str(sku_code).strip()
                
                # Step 1: Update Zoho Books SKU if empty
                if not current_zoho_sku or str(current_zoho_sku).strip() == 'None':
                    if sku_code_str in sku_to_zoho_sku:
                        zoho_sku_value = sku_to_zoho_sku[sku_code_str]
                        ws.cell(row=row, column=zoho_sku_col_idx).value = zoho_sku_value
                        zoho_sku_updated += 1
                        print(f"Row {row}: Updated Zoho Books SKU for SKU {sku_code_str} → {zoho_sku_value}")
                    else:
                        print(f"Row {row}: No Zoho Books SKU found for SKU {sku_code_str}")
                else:
                    print(f"Row {row}: Zoho Books SKU already exists: {current_zoho_sku}")
                
                # Step 2: Update Zoho Books Composite Item ID
                current_composite_id = ws.cell(row=row, column=zoho_composite_id_col_idx).value
                if not current_composite_id or str(current_composite_id).strip() == 'None':
                    # Use the Zoho Books SKU (either existing or newly updated)
                    zoho_sku_to_use = ws.cell(row=row, column=zoho_sku_col_idx).value
                    if zoho_sku_to_use:
                        zoho_sku_str = str(zoho_sku_to_use).strip()
                        if zoho_sku_str in zoho_sku_to_composite_id:
                            composite_id_value = zoho_sku_to_composite_id[zoho_sku_str]
                            ws.cell(row=row, column=zoho_composite_id_col_idx).value = composite_id_value
                            composite_id_updated += 1
                            print(f"Row {row}: Updated Composite Item ID for SKU {zoho_sku_str} → {composite_id_value}")
                        else:
                            print(f"Row {row}: No Composite Item ID found for Zoho Books SKU {zoho_sku_str}")
                    else:
                        print(f"Row {row}: No Zoho Books SKU available for Composite Item ID mapping")
                else:
                    print(f"Row {row}: Composite Item ID already exists: {current_composite_id}")
        
        # Save the updated file
        output_file = "Composite Items Report with zoho creator id_Updated.xlsx"
        wb.save(output_file)
        
        print(f"\n=== UPDATE COMPLETED ===")
        print(f"Zoho Books SKU updates: {zoho_sku_updated}")
        print(f"Zoho Books Composite Item ID updates: {composite_id_updated}")
        print(f"Total rows processed: {total_rows - 1}")
        print(f"Saved to: {output_file}")
        
    except FileNotFoundError as e:
        print(f"Error: File not found - {e}")
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    update_composite_mapping()
