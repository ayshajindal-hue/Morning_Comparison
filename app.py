import streamlit as st
import pandas as pd
import io

# --- Configuration ---
OUTPUT_COLUMNS = ['userId', 'alias', 'algo', 'server', 'max_loss', 'allocation']

# --- Helper Functions (From final_user_comparison.py) ---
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

def run_comparison(excel_file, csv_file):
    # 1. Load Excel Data
    try:
        xl = pd.ExcelFile(excel_file)
        # Check sheet names
        sheet_names = xl.sheet_names
        
        # Assume first sheet is main if distinct name not found, but try to find a list if plausible
        all_users_df = xl.parse(0) 
        
        # Check for Not Running
        not_running_df = pd.DataFrame()
        # Try finding "Not Running Users" or similar
        nr_sheet_name = next((s for s in sheet_names if "not running" in s.lower()), None)
        if nr_sheet_name:
            not_running_df = xl.parse(nr_sheet_name)
        else:
            st.warning("Warning: 'Not Running Users' sheet not found in Excel. Skipping that filter.")

    except Exception as e:
        st.error(f"Error loading Excel file: {e}")
        return None, None

    # User ID Columns
    all_uid_col = get_col_name(all_users_df, ['userid', 'user_id']) or all_users_df.columns[0]
    
    server_col = get_col_name(all_users_df, ['server'])
    if not server_col:
        st.warning("Warning: 'Server' column not found in Excel. Server validation skipped.")

    # Normalize IDs
    all_users_df['Normalized_ID'] = all_users_df[all_uid_col].apply(clean_id)
    
    not_running_ids = set()
    if not not_running_df.empty:
        nr_uid_col = get_col_name(not_running_df, ['userid', 'user_id']) or not_running_df.columns[0]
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
    excluded_server = mask_active_list.sum() - len(active_users_df) 
    
    st.info(f"**Excel Stats**: Total Rows: {total_users} | Excluded (Not Running List): {excluded_not_running} | Excluded (Server '0'/Invalid): {excluded_server} | **Final Active**: {len(active_users_df)}")
    
    active_users_map = active_users_df.set_index('Normalized_ID').to_dict('index')
    active_users_ids = set(active_users_df['Normalized_ID'])

    # 2. Load CSV Data
    try:
        csv_df = pd.read_csv(csv_file)
    except Exception as e:
        st.error(f"Error loading CSV file: {e}")
        return None, None

    csv_uid_col = get_col_name(csv_df, ['userid', 'user_id']) or csv_df.columns[0]
    csv_df['Normalized_ID'] = csv_df[csv_uid_col].apply(clean_id)
    csv_users_map = csv_df.set_index('Normalized_ID').to_dict('index')
    csv_users_ids = set(csv_df['Normalized_ID'])
    
    st.info(f"**CSV Stats**: Running Users Found: {len(csv_users_ids)}")

    # 3. Compare
    missing_from_csv_ids = active_users_ids - csv_users_ids
    missing_from_all_ids = csv_users_ids - active_users_ids
    
    # 4. Format
    sheet1_data = format_rows(missing_from_csv_ids, active_users_map)
    sheet2_data = format_rows(missing_from_all_ids, csv_users_map)
    
    df1 = pd.DataFrame(sheet1_data, columns=OUTPUT_COLUMNS)
    df2 = pd.DataFrame(sheet2_data, columns=OUTPUT_COLUMNS)
    
    return df1, df2

# --- Main App ---
def main():
    st.set_page_config(page_title="User Data Comparison", layout="wide")
    st.title("User Data Comparison Tool")
    st.markdown("Compare **Active User Details** (Excel) against **Running Users** (CSV).")

    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("1. Upload Excel")
        excel_file = st.file_uploader("All User Details .xlsx", type=["xlsx"])
        
    with col2:
        st.subheader("2. Upload CSV")
        csv_file = st.file_uploader("Running Users .csv", type=["csv"])

    if excel_file and csv_file:
        if st.button("Run Comparison", type="primary"):
            with st.spinner("Processing..."):
                df1, df2 = run_comparison(excel_file, csv_file)
                
            if df1 is not None and df2 is not None:
                st.success("Comparison Complete!")
                
                tab1, tab2 = st.tabs([f"All User Details (Active but Missing in CSV) [{len(df1)}]", 
                                      f"Running Users (In CSV but Missing in Excel) [{len(df2)}]"])
                
                with tab1:
                    st.dataframe(df1, use_container_width=True)
                
                with tab2:
                    st.dataframe(df2, use_container_width=True)
                
                # Download Logic
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    s1 = 'All User Details'
                    if df1.empty: 
                        pd.DataFrame(columns=OUTPUT_COLUMNS).to_excel(writer, sheet_name=s1, index=False)
                    else:
                        df1.to_excel(writer, sheet_name=s1, index=False)
                        
                    s2 = 'Running Users'
                    if df2.empty:
                        pd.DataFrame(columns=OUTPUT_COLUMNS).to_excel(writer, sheet_name=s2, index=False)
                    else:
                        df2.to_excel(writer, sheet_name=s2, index=False)
                
                st.download_button(
                    label="Download Comparison Report (Excel)",
                    data=output.getvalue(),
                    file_name="Mismatch_Report_Formatted.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

    st.markdown("---")
    st.markdown("<div style='text-align: center; color: grey;'>&copy; Developed for Megaserve Technologies by AYSHA JINDAL instructed by YV23</div>", unsafe_allow_html=True)

if __name__ == "__main__":
    main()
