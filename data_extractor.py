import xlwings as xw
import numpy as np
import re
import os
from datetime import datetime

# --- 1. HELPER FUNCTIONS ---

def standardize_name_final(name):
    """Standardizes wine names for consistent grouping across all files."""
    if name is None or name == "STOP_SIGNAL": return name
    name_str = str(name).replace('\xa0', ' ').strip()
    name_upper = name_str.upper()
    if name_upper == "AMR":
        name_str = "Ameritage Reserve"
    elif any(x in name_upper for x in ["CHARDONNAY - SS", "CHARDONNAY - 12 PEARLS", "12 PEARLS CHARD"]):
        name_str = "12 Pearls Chardonnay"
    elif name_upper == "CFR":
        name_str = "Cabernet Franc"
    replacements = {r'\bCab\b': 'Cabernet', r'\bSauv\b': 'Sauvignon', r'\bRes\b': 'Reserve', r'\bPetit\b': 'Petite'}
    for pattern, replacement in replacements.items():
        name_str = re.sub(pattern, replacement, name_str, flags=re.IGNORECASE)
    return " ".join(name_str.replace("Petitee", "Petite").split())

def clean_wine_name_exact(name):
    """Filters out noise and strips years to allow vintage summation."""
    if name is None or str(name).strip() == "": return None
    raw_val = str(name).replace('\xa0', ' ').strip()
    # List of specific items to ignore
    EXCLUDE_LIST = ["AMR KEGS", "ALENTO", "CAMEO RO", "CLEARLY ROS", "CLEARLY SAR", 
                    "CLEARLY WH", "DRY RIELSIN", "SPARKLING", "SPARKLING R", 
                    "SPARKLING W", "SWEET PETI", "SYRAH", "TUGS CUVEE", "VA'S HERITA"]
    if raw_val.upper() in EXCLUDE_LIST: return None
    if "BLACK OPS" in raw_val.upper():
        raw_val = re.sub(r'\b\d+(st|nd|rd|th)\b', '', raw_val, flags=re.IGNORECASE)
        return "Black Ops"
    clean_val = raw_val.upper()
    if any(clean_val.startswith(sw) for sw in ["TOTAL", "COMPARISON", "DIFFERENCE +/-"]):
        return "STOP_SIGNAL"
    noise = ["YEAR END", "BULK WINE", "BARREL", "TOTE", "TANK", "SHINERS"]
    if any(nk in clean_val for nk in noise): return None
    # Strip the 4-digit year to group across vintages
    return re.sub(r'\b\d{4}\b', '', raw_val).strip()

def safe_float_convert(value):
    if value is None: return 0.0
    try:
        val_str = str(value).strip().replace(',', '').replace('$', '').replace('(', '-').replace(')', '')
        if not val_str or val_str.lower() == 'none': return 0.0
        return float(val_str)
    except: 
        return 0.0

def get_class_mapping():
    """Fetches the class mapping from an external excel file."""
    mapping = {}
    try:
        # Looking for class_mapping.xlsx in the same directory as the workbook
        current_dir = os.path.dirname(xw.books.active.fullname)
        mapping_path = os.path.join(current_dir, "class_mapping.xlsx")
        if not os.path.exists(mapping_path):
            print(f"!!! Mapping File Not Found: {mapping_path}")
            return mapping
        app_map = xw.App(visible=False)
        wb_map = app_map.books.open(mapping_path)
        data = wb_map.sheets[0].range("A2:B500").value
        for row in data:
            if row and row[0]:
                std_n = standardize_name_final(str(row[0]))
                mapping[std_n] = str(row[1]).strip().split('.')[0]
        wb_map.close()
        app_map.quit()
    except Exception as e:
        print(f"Error fetching class mapping: {e}")
    return mapping

# --- 2. MAIN EXTRACTION LOGIC ---

def run_extraction():
    print("--- Starting Extraction (Temporal Cutoff & Inv Summation) ---")
    try:
        wb = xw.books.active
        app = wb.app
        app.screen_updating = False
        
        class_map = get_class_mapping()
        
        # Temporal logic
        now = datetime.now()
        curr_year_val = now.year 
        curr_month_val = now.month

        # Detect year sheets
        all_years = sorted([s.name for s in wb.sheets if s.name.isdigit() and len(s.name) == 4])
        if not all_years:
            print("!!! ERROR: No year sheets found.")
            return

        latest_year = all_years[-1]
        train_years = all_years[-3:] # Last 3 years
        
        months_list = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]
        master_series = {}

        NAME_COL = 2  # Column C
        INV_COL = 21  # Column V

        for target_year in train_years:
            sheet = wb.sheets[target_year]
            data_raw = sheet.range("A1:AG1000").value 
            
            # Find the header row
            h_row_idx = None
            for idx, r in enumerate(data_raw[:150]):
                if r and any("WINE" in str(col).upper() for col in r if col):
                    h_row_idx = idx
                    break
            
            if h_row_idx is None: continue
            
            headers = data_raw[h_row_idx]
            offset = train_years.index(target_year) * 12
            m_map = {str(h).strip().upper()[:3]: i for i, h in enumerate(headers) if h and str(h).strip().upper()[:3] in months_list}

            for row in data_raw[h_row_idx + 1:]:
                if not row or len(row) <= NAME_COL: continue
                
                raw_n = clean_wine_name_exact(row[NAME_COL])
                if raw_n == "STOP_SIGNAL": break
                if not raw_n: continue
                
                final_n = standardize_name_final(raw_n)
                
                if final_n not in master_series:
                    master_series[final_n] = {
                        'data': [0.0]*36, 
                        'class': class_map.get(final_n, "N/A"), 
                        'inventory': 0.0
                    }
                
                # Accumulate inventory ONLY from the latest sheet found (dynamic)
                if target_year == latest_year:
                    if len(row) > INV_COL:
                        master_series[final_n]['inventory'] += safe_float_convert(row[INV_COL])

                # Accumulate monthly sales data with temporal cutoff
                for m_key, col_pos in m_map.items():
                    m_idx = months_list.index(m_key)
                    
                    # Logic: If current sheet year matches current real-world year, skip current/future months
                    if int(target_year) == curr_year_val:
                        if (m_idx + 1) >= curr_month_val:
                            continue
                    
                    master_series[final_n]['data'][offset + m_idx] += safe_float_convert(row[col_pos])

        # --- EXCEL OUTPUT ---
        if 'Data_Audit' in [s.name for s in wb.sheets]:
            audit_sheet = wb.sheets['Data_Audit']
            audit_sheet.clear()
        else:
            audit_sheet = wb.sheets.add('Data_Audit', after=wb.sheets[-1])
        
        # Build Headers
        headers_row = ["Wine Name", "Class", "Remaining Inv", "Planned 2026"]
        valid_history_count = 0
        for y_label in train_years:
            for i, m_name in enumerate(months_list):
                if int(y_label) == curr_year_val and (i + 1) >= curr_month_val:
                    break
                headers_row.append(f"{m_name} {y_label}")
                valid_history_count += 1
        
        headers_row.extend(["Moving Average", "Total"])
        output = [headers_row]

        found_stock_count = 0
        for name, content in sorted(master_series.items()):
            if content['inventory'] > 0: found_stock_count += 1
            
            # Slice the history to only show valid months
            valid_data = content['data'][:valid_history_count]
            
            # Trailing 12-month average (excluding zeros from current month onwards)
            mv_avg = round(np.mean(valid_data[-12:]), 2) if any(valid_data) else 0.0
            output.append([name, content['class'], content['inventory'], 0] + valid_data + [mv_avg, sum(valid_data)])

        audit_sheet.range('A1').value = output
        app.screen_updating = True
        print(f"--- SUCCESS: Found {found_stock_count} unique wines with stock. History is truncated to {valid_history_count} months. ---")

    except Exception as e:
        import traceback
        traceback.print_exc()
        if 'app' in locals(): app.screen_updating = True

# --- 3. TRIGGER ---

if __name__ == "__main__":
    run_extraction()