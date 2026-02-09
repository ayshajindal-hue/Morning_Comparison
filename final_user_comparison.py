import pandas as pd
import os

# --- Configuration ---
BASE_DIR = r"c:\Users\admin\Desktop\Comparison"
EXCEL_FILE = os.path.join(BASE_DIR, "All User Details Daily Updated .xlsx")
CSV_FILE = os.path.join(BASE_DIR, "running-users .csv")
OUTPUT_FILE = os.path.join(BASE_DIR, "Mismatch_Report_Formatted.xlsx")

# Output Configuration
OUTPUT_COLUMNS = ['userId', 'alias', 'algo', 'server', 'max_loss', 'allocation']

def clean_id(uid):
    """Normalize User ID: string, uppercase, stripped."""
    if pd.isna(uid):
        return ""
    return str(uid).strip().upper()

def is_valid_server(val):
    """Filter distinct invalid server values."""
    s = str(val).strip().upper()
    # Invalid constants
    if s in ['0', '0.0', 'NAN', '', 'NOT RUNNING']:
        return False
    # Check for numeric 0
    try:
         if float(s) == 0: return False
    except:
         pass
    return True

def get_col_name(df, candidates):
    """Case-insensitive search for a column name from a list of candidates."""
    for c in df.columns:
        if str(c).lower().replace(" ","") in candidates:
            return c
    return None

def main():
    print(f"--- Starting User Comparison ---")
    print(f"Excel Input: {EXCEL_FILE}")
    print(f"CSV Input:   {CSV_FILE}")
    
    # 1. Load Excel Data
    try:
        xl = pd.ExcelFile(EXCEL_FILE)
        all_users_df = xl.parse(0) # Main sheet
        not_running_df = xl.parse("Not Running Users")
    except Exception as e:
        print(f"CRITICAL ERROR loading Excel file: {e}")
        return

    # User ID Columns
    all_uid_col = get_col_name(all_users_df, ['userid', 'user_id']) or all_users_df.columns[0]
    nr_uid_col = get_col_name(not_running_df, ['userid', 'user_id']) or not_running_df.columns[0]
    server_col = get_col_name(all_users_df, ['server'])

    if not server_col:
        print("WARNING: 'Server' column not found in All Users file. Server validation will be skipped.")

    # Normalize IDs
    all_users_df['Normalized_ID'] = all_users_df[all_uid_col].apply(clean_id)
    not_running_ids = set(not_running_df[nr_uid_col].apply(clean_id))
    
    # --- Filtering Logic ---
    total_users = len(all_users_df)
    
    # Filter 1: Not Running List
    mask_active_list = ~all_users_df['Normalized_ID'].isin(not_running_ids)
    
    # Filter 2: Invalid Server (0, Not Running)
    if server_col:
        mask_valid_server = all_users_df[server_col].apply(is_valid_server)
    else:
        mask_valid_server = pd.Series([True] * total_users)

    # Apply Filters
    active_users_df = all_users_df[mask_active_list & mask_valid_server].copy()
    
    # Stats
    excluded_not_running = total_users - mask_active_list.sum()
    excluded_server = mask_active_list.sum() - len(active_users_df) # Excluded from the remaining
    
    print(f"\nStats:")
    print(f"Total Users in Excel: {total_users}")
    print(f"Excluded (Not Running List): {excluded_not_running}")
    print(f"Excluded (Invalid Server):   {excluded_server}")
    print(f"Final Active Users:          {len(active_users_df)}")
    
    # Prepare Map for lookup
    active_users_map = active_users_df.set_index('Normalized_ID').to_dict('index')
    active_users_ids = set(active_users_df['Normalized_ID'])

    # 2. Load CSV Data
    try:
        csv_df = pd.read_csv(CSV_FILE)
    except Exception as e:
        print(f"CRITICAL ERROR loading CSV file: {e}")
        return

    csv_uid_col = get_col_name(csv_df, ['userid', 'user_id']) or csv_df.columns[0]
    csv_df['Normalized_ID'] = csv_df[csv_uid_col].apply(clean_id)
    csv_users_map = csv_df.set_index('Normalized_ID').to_dict('index')
    csv_users_ids = set(csv_df['Normalized_ID'])
    
    print(f"Running Users in CSV:      {len(csv_users_ids)}")

    # 3. Compare (Set Difference)
    # A - B: Active Users Missing from CSV
    missing_from_csv_ids = active_users_ids - csv_users_ids
    
    # B - A: CSV Users Missing from Active List
    missing_from_all_ids = csv_users_ids - active_users_ids
    
    print(f"\nDiscrepancies:")
    print(f"[Sheet 1] In Active List but MISSING in CSV: {len(missing_from_csv_ids)}")
    print(f"[Sheet 2] In CSV but MISSING in Active List: {len(missing_from_all_ids)}")

    # 4. Format Output
    def format_rows(uid_set, source_map, default_uid_col='userId'):
        rows = []
        for uid in uid_set:
            if not uid: continue
            src_row = source_map.get(uid, {})
            new_row = {}
            for target in OUTPUT_COLUMNS:
                # Fuzzy match for column name (ignore case/tokens)
                t_clean = target.lower().replace("_","").strip()
                val = ""
                # Try exact match first
                if target in src_row:
                    val = src_row[target]
                else:
                    # Try fuzzy search
                    found_key = next((k for k in src_row.keys() if str(k).lower().replace("_","").strip() == t_clean), None)
                    if found_key:
                        val = src_row[found_key]
                new_row[target] = val
            
            # Ensure ID is populated
            if not new_row.get(default_uid_col):
                new_row[default_uid_col] = uid
            rows.append(new_row)
        return rows

    sheet1_data = format_rows(missing_from_csv_ids, active_users_map)
    sheet2_data = format_rows(missing_from_all_ids, csv_users_map)
    
    df1 = pd.DataFrame(sheet1_data, columns=OUTPUT_COLUMNS)
    df2 = pd.DataFrame(sheet2_data, columns=OUTPUT_COLUMNS)

    # 5. Save
    print(f"\nSaving to: {OUTPUT_FILE}")
    with pd.ExcelWriter(OUTPUT_FILE) as writer:
        # Sheet 1
        s1_name = 'All User Details'
        if not df1.empty:
            df1.to_excel(writer, sheet_name=s1_name, index=False)
        else:
            pd.DataFrame(columns=OUTPUT_COLUMNS).to_excel(writer, sheet_name=s1_name, index=False)
            
        # Sheet 2
        s2_name = 'Running Users'
        if not df2.empty:
            df2.to_excel(writer, sheet_name=s2_name, index=False)
        else:
            pd.DataFrame(columns=OUTPUT_COLUMNS).to_excel(writer, sheet_name=s2_name, index=False)
            
    print("Done.")

if __name__ == "__main__":
    main()
