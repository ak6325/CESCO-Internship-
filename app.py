import pandas as pd
import numpy as np

# ==============================================================================
# --- CONFIGURATION: CHANGE THESE VALUES EACH MONTH ---
# ==============================================================================
TARGET_MONTH = 9
TECHNICIANS_LIST = [
    'ABDUR RASHID', 'AHMED ZAFAR', 'FARUK UL ISLAAM', 'Muzammil Faiz',
    'NASIR AHMED', 'Romeo Reantaso', 'Shaukat Mehmood', 'SYED AZAZ HAIDER',
    'ZEESHAN NAWAZ BATTH'
]

# ==============================================================================
# --- SCRIPT LOGIC: DO NOT CHANGE ANYTHING BELOW THIS LINE ---
# ==============================================================================

# --- 1. SETUP ---
HBB_INS_FILE = '1. HBB INS.csv'
WFBB_INS_FILE = '2. WFBB INS.csv'
HBB_FR_FILE = '3. HBB FR.xlsx'
WFBB_FR_FILE = '4. WFBB FR.xlsx'
ITEM_ID_FILE = 'Item ID.xlsx'
INVENTORY_FILE = 'INVENTORY.xlsx'
HBB_FAULT_FILE = '5. HBB FAULT.csv'
WFBB_FAULT_FILE = '6. WFBB FAULT.csv'
month_map = {
    1: "January",
    2: "February",
    3: "March",
    4: "April",
    5: "May",
    6: "June",
    7: "July",
    8: "August",
    9: "September",
    10: "October",
    11: "November",
    12: "December"
}
month_name = month_map.get(TARGET_MONTH, f'Month_{TARGET_MONTH}')
OUTPUT_FILE = f'POS Check {month_name}.xlsx'

FINAL_REPORT_COLUMNS = [
    'Sr. No.', 'NEW DEVICE ITEM CODE', 'NEW DEVICE SERIAL NUMBER', 'OLD ITEM ID',
    'OLD DEVICE ITEM CODE', 'OLD DEVICE SERIAL NUMBER', 'ORDER / TICKET NO',
    'FIXED LINE', 'DOC', 'INSTALLED BY', 'STATUS',
    '5 Speed Test Pic', '5 Speed Test Special Instructions', 'POS Status',
    'Type Of Installation', 'Faulty Replacement', 'CPE not supported high speed'
]

print(f"--- Starting Report Generation for {month_name} (Fully Automatic Logic) ---")

# --- 2. LOAD ALL FILES ---
try:
    # This dictionary forces pandas to read specific columns as text (string).
    # <<< CHANGE: Removed 'Phone Number' and 'Phone #' from this map. >>>
    # This allows pandas/Excel to treat them as numbers and removes the green flag.
    dtype_map = {
        'Order ID/Ticket #': str,
        'WO Number': str,
        'New Device Item Code': str,
        'New Device Serial Number': str,
        'Old Device Item Code': str,
        'Old Device Serial Number': str,
        'OLD DEVICE ITEM CODE': str,
        'OLD ITEM ID': str,
        'Order No': str,
        'Item Code': str,
        'Serial No': str
    }

    # Load INS files using the dtype_map
    hbb_ins_df = pd.read_csv(HBB_INS_FILE, dtype=dtype_map)
    hbb_ins_df['Type Of Installation'] = 'HBB INS'

    wfbb_ins_df = pd.read_csv(WFBB_INS_FILE, dtype=dtype_map)
    wfbb_ins_df['Type Of Installation'] = 'WFBB INS'

    all_ins_data = pd.concat([hbb_ins_df, wfbb_ins_df], ignore_index=True)

    # Load FR files using the dtype_map
    hbb_fr_df = pd.read_excel(HBB_FR_FILE, dtype=dtype_map)
    hbb_fr_df['Type Of Installation'] = 'HBB FR'

    wfbb_fr_df = pd.read_excel(WFBB_FR_FILE, dtype=dtype_map)
    wfbb_fr_df['Type Of Installation'] = 'WFBB FR'

    all_fr_data = pd.concat([hbb_fr_df, wfbb_fr_df], ignore_index=True)

    # Load other files using the dtype_map to ensure IDs are treated as text
    item_id_lookup = pd.read_excel(ITEM_ID_FILE, dtype=dtype_map)
    inventory_data = pd.read_excel(INVENTORY_FILE, header=5, dtype=dtype_map)
    
    print("Successfully loaded all files.")

except Exception as e:
    print(f"An error occurred while loading files: {e}")
    exit()

# --- PART 1: PROCESS THE INS DATA ---
print("\n--- Processing INS Files ---")
ins_data_to_process = all_ins_data.copy()
ins_data_to_process['Closed Date & Time'] = pd.to_datetime(ins_data_to_process['Closed Date & Time'], errors='coerce')

is_closed_in_month = (ins_data_to_process['Closed Date & Time'].dt.month == TARGET_MONTH)
ins_data_to_process['Technician'] = ins_data_to_process['Technician'].str.strip()
technician_matches = ins_data_to_process['Technician'].isin(TECHNICIANS_LIST)

ins_data_filtered = ins_data_to_process[technician_matches & (is_closed_in_month)]
print(f"Found {len(ins_data_filtered)} records in INS files matching criteria.")

ins_report = pd.merge(ins_data_filtered, inventory_data, left_on='Order ID/Ticket #', right_on='Order No', how='left')
print(f"After merging with INVENTORY, there are now {len(ins_report)} rows for the INS report.")

ins_report['ORDER / TICKET NO'] = ins_report['Order ID/Ticket #']
ins_report['STATUS'] = ins_report['Job Status']
ins_report['DOC'] = ins_report['Closed Date & Time'].dt.strftime('%Y-%m-%d')
ins_report['INSTALLED BY'] = ins_report['Technician']
ins_report['FIXED LINE'] = ins_report['Phone Number']
ins_report['NEW DEVICE ITEM CODE'] = ins_report.get('Item Code')
ins_report['NEW DEVICE SERIAL NUMBER'] = ins_report.get('Serial No')


# --- PART 2: PROCESS THE FR DATA ---
print("\n--- Processing FR Files ---")
fr_data_to_process = all_fr_data.copy()
fr_data_to_process['Technician Name'] = fr_data_to_process['Technician Name'].str.strip()
technician_fr_data = fr_data_to_process[fr_data_to_process['Technician Name'].isin(TECHNICIANS_LIST)].copy()

technician_fr_data['Job Completed Date'] = pd.to_datetime(technician_fr_data['Job Completed Date'], errors='coerce')
is_completed_in_month = (technician_fr_data['Job Completed Date'].dt.month == TARGET_MONTH)
fr_data_filtered = technician_fr_data[is_completed_in_month]
print(f"Found {len(fr_data_filtered)} records in FR files matching criteria.")

fr_report = pd.DataFrame()
fr_report['ORDER / TICKET NO'] = fr_data_filtered['WO Number']
fr_report['INSTALLED BY'] = fr_data_filtered['Technician Name']
fr_report['FIXED LINE'] = fr_data_filtered['Phone #']
fr_report['DOC'] = fr_data_filtered['Job Completed Date'].dt.strftime('%Y-%m-%d')
fr_report['NEW DEVICE ITEM CODE'] = fr_data_filtered['New Device Item Code']
fr_report['NEW DEVICE SERIAL NUMBER'] = fr_data_filtered['New Device Serial Number']
fr_report['OLD DEVICE ITEM CODE'] = fr_data_filtered['Old Device Item Code']
fr_report['OLD DEVICE SERIAL NUMBER'] = fr_data_filtered['Old Device Serial Number']
fr_report['Type Of Installation'] = fr_data_filtered['Type Of Installation']

fr_report = pd.merge(fr_report, item_id_lookup, on='OLD DEVICE ITEM CODE', how='left')


# --- PART 3: COMBINE THE TWO DATASETS ---
print("\n--- Combining INS and FR data ---")
final_report_data = pd.concat([ins_report, fr_report], ignore_index=True)

if 'Sr. No' in final_report_data.columns:
    final_report_data = final_report_data.drop(columns=['Sr. No'])
if 'Sr. No.' in final_report_data.columns:
    final_report_data = final_report_data.drop(columns=['Sr. No.'])

final_report_data = final_report_data.reindex(columns=[col for col in FINAL_REPORT_COLUMNS if col != 'Sr. No.'])
final_report_data.insert(0, 'Sr. No.', range(1, len(final_report_data) + 1))

# --- PART 4: EXPORT THE FINAL REPORT ---
final_report_data.to_excel(OUTPUT_FILE, index=False)

print(f"\n--- SUCCESS! ---")
print(f"Report '{OUTPUT_FILE}' has been generated with a total of {len(final_report_data)} rows.")