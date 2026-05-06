"""
===========================================
📅 APPOINTMENT CREATION TOOL v1.5
===========================================
- Extracts Address & Cell Numbers
- Cleans phone numbers (+260 format)
- Aggregates unique values per client
- Outputs ready-to-use appointment dataset
===========================================

Developer: lipco4e
Email: remote.brittle616@passinbox.com
Support: Please contact the developer via email for assistance
"""

import os
import pandas as pd
import re
import openpyxl
import time
from tkinter import Tk, filedialog, Label, Frame
from tkinter import font as tkFont

# -------------------------------
# 🔹 SPLASH SCREEN
# -------------------------------
def show_splash_screen():
    """Display splash screen with contact information"""
    splash = Tk()
    splash.title("Appointment Creation Tool")
    splash.geometry("500x300")
    splash.configure(bg='#2c3e50')
    
    # Center the window
    splash.update_idletasks()
    width = splash.winfo_width()
    height = splash.winfo_height()
    x = (splash.winfo_screenwidth() // 2) - (width // 2)
    y = (splash.winfo_screenheight() // 2) - (height // 2)
    splash.geometry(f'+{x}+{y}')
    
    # Main frame
    main_frame = Frame(splash, bg='#2c3e50')
    main_frame.pack(fill='both', expand=True, padx=20, pady=20)
    
    # Title
    title_font = tkFont.Font(family="Helvetica", size=18, weight="bold")
    title_label = Label(main_frame, text="📅 APPOINTMENT CREATION TOOL", 
                       font=title_font, bg='#2c3e50', fg='#ecf0f1')
    title_label.pack(pady=10)
    
    # Version
    version_font = tkFont.Font(family="Helvetica", size=10)
    version_label = Label(main_frame, text="v1.5", 
                         font=version_font, bg='#2c3e50', fg='#95a5a6')
    version_label.pack()
    
    # Separator
    sep_label = Label(main_frame, text="─" * 40, bg='#2c3e50', fg='#34495e')
    sep_label.pack(pady=10)
    
    # Description
    desc_font = tkFont.Font(family="Helvetica", size=9)
    desc_text = ("Extracts Address & Cell Numbers\n"
                "Cleans phone numbers (+260 format)\n"
                "Aggregates unique values per client")
    desc_label = Label(main_frame, text=desc_text, 
                      font=desc_font, bg='#2c3e50', fg='#bdc3c7', justify='center')
    desc_label.pack(pady=10)
    
    # Separator
    sep_label2 = Label(main_frame, text="─" * 40, bg='#2c3e50', fg='#34495e')
    sep_label2.pack(pady=10)
    
    # Contact info
    contact_font = tkFont.Font(family="Helvetica", size=9, weight="bold")
    contact_label = Label(main_frame, text="👨‍💻 Developer: lipco4e", 
                         font=contact_font, bg='#2c3e50', fg='#3498db')
    contact_label.pack()
    
    email_font = tkFont.Font(family="Helvetica", size=9)
    email_label = Label(main_frame, text="📧 remote.brittle616@passinbox.com", 
                       font=email_font, bg='#2c3e50', fg='#e74c3c')
    email_label.pack(pady=5)
    
    support_font = tkFont.Font(family="Helvetica", size=8, slant="italic")
    support_label = Label(main_frame, text="For support or feedback, please contact the developer", 
                         font=support_font, bg='#2c3e50', fg='#95a5a6')
    support_label.pack(pady=5)
    
    # Auto-close timer
    splash.after(4000, splash.destroy)  # Close after 4 seconds
    splash.mainloop()

# Show splash screen on startup
show_splash_screen()

# -------------------------------
# 🔹 FILE PATHS - USER SELECTION
# -------------------------------
def select_file(title, filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]):
    """Open file dialog for user to select a file"""
    root = Tk()
    root.withdraw()  # Hide the root window
    root.attributes('-topmost', True)  # Bring dialog to front
    
    file_path = filedialog.askopenfilename(title=title, filetypes=filetypes)
    root.destroy()
    
    if not file_path:
        print(f"❌ Error: No file selected for {title}")
        exit(1)
    
    return file_path

def select_output_location(default_name="Appointment_Output.xlsx"):
    """Open file dialog for user to select output location"""
    root = Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    
    file_path = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        initialfile=default_name,
        filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        title="Select output file location"
    )
    root.destroy()
    
    if not file_path:
        print("❌ Error: No output location selected")
        exit(1)
    
    return file_path

# Request files from user
print("=" * 50)
print("📅 ART APPOINTMENT CREATION TOOL")
print("=" * 50)
print("\nPlease select your working files...\n")

RAW_FILE = select_file("Select the Appointment List")
SOURCE_FILE = select_file("Select the Source List")
OUTPUT_FILE = select_output_location()

# -------------------------------
# 🔹 COLUMN SETTINGS (EDIT THESE)
# -------------------------------
KEY_COLS = ['NUPN', 'ART/SM Number']
ADDRESS_COL = 'Address'
CELL_COL = 'Cell'
OUTPUT_ADDRESS_COL = 'extracted_address'
OUTPUT_CELL_COL = 'extracted_cellnumber'
RAW_HEADER_ROW = 8

# -------------------------------
# 🔹 PHONE CLEANING FUNCTION
# -------------------------------
def clean_phone(number):
    if pd.isna(number):
        return None

    num = re.sub(r'\D', '', str(number))
    if not num:
        return None

    # Reject invalid all-zero numbers and obviously malformed values
    if set(num) == {'0'}:
        return None

    def valid_local(subscriber):
        return len(subscriber) == 9 and subscriber[0] != '0' and set(subscriber) != {'0'}

    # Normalize international prefix from 00 to +
    if num.startswith('00'):
        num = num[2:]

    if num.startswith('260') and len(num) == 12 and valid_local(num[3:]):
        return '+' + num

    if num.startswith('0'):
        num = num.lstrip('0')

    if valid_local(num):
        return '+260' + num

    return None


# -------------------------------
# 🔹 LOAD DATA
# -------------------------------
raw_df = pd.read_excel(RAW_FILE, header=RAW_HEADER_ROW)
source_df = pd.read_excel(SOURCE_FILE)

# Ensure expected output date columns are parsed properly
DATE_COLUMNS = [
    'Last Visit Date',
    'Date due for Clinical visit',
    'Date due for Pharmacy',
    'Next VL Test',
    'Due For Follow up TPT(3 Years )'
]
for date_col in DATE_COLUMNS:
    if date_col in raw_df.columns:
        raw_df[date_col] = pd.to_datetime(raw_df[date_col], dayfirst=True, errors='coerce')

# Normalize source columns to match raw report keys
source_df = source_df.rename(columns={
    'NUPIN': 'NUPN',
    'ArtNumber': 'ART/SM Number',
    'StreetName': 'Address',
    'MobilePhoneNumber': 'Cell',
    'PhoneNumber': 'PhoneNumber'
})

# Prefer mobile phone if available, otherwise fall back to phone number
if 'Cell' not in source_df.columns:
    source_df['Cell'] = source_df.get('PhoneNumber')
else:
    source_df['Cell'] = source_df['Cell'].fillna(source_df.get('PhoneNumber'))

# -------------------------------
# 🔹 CLEAN DATA
# -------------------------------
source_df[ADDRESS_COL] = (
    source_df[ADDRESS_COL]
    .astype(str)
    .str.strip()
    .replace('nan', '')
)

source_df[CELL_COL] = source_df[CELL_COL].apply(clean_phone).fillna('')

# -------------------------------
# 🔹 GROUP & AGGREGATE
# -------------------------------
grouped = source_df.groupby(KEY_COLS).agg({
    ADDRESS_COL: lambda x: ', '.join(sorted(set(str(i).strip() for i in x if pd.notna(i) and str(i).strip()))),
    CELL_COL: lambda x: ', '.join(sorted(set(str(i).strip() for i in x if pd.notna(i) and str(i).strip())))
}).reset_index()

grouped = grouped.rename(columns={
    ADDRESS_COL: OUTPUT_ADDRESS_COL,
    CELL_COL: OUTPUT_CELL_COL
})

# -------------------------------
# 🔹 MERGE WITH RAW REPORT
# -------------------------------
final_df = raw_df.merge(grouped, on=KEY_COLS, how='left')

# Fill blanks
final_df[OUTPUT_ADDRESS_COL] = final_df[OUTPUT_ADDRESS_COL].fillna('')
final_df[OUTPUT_CELL_COL] = final_df[OUTPUT_CELL_COL].fillna('')

# Ensure date columns remain datetime after the merge
for date_col in DATE_COLUMNS:
    if date_col in final_df.columns:
        final_df[date_col] = pd.to_datetime(final_df[date_col], dayfirst=True, errors='coerce')

# Normalize merge keys and common column names
final_df = final_df.rename(columns={
    'NHIPN': 'NUPN'
})

# Insert extracted columns immediately after raw Address
if 'Address' in final_df.columns:
    columns = final_df.columns.tolist()
    for col in [OUTPUT_ADDRESS_COL, OUTPUT_CELL_COL]:
        if col in columns:
            columns.remove(col)
    insert_pos = columns.index('Address') + 1
    columns[insert_pos:insert_pos] = [OUTPUT_ADDRESS_COL, OUTPUT_CELL_COL]
    for suffix_col in ['notes', 'phone_flag']:
        if suffix_col in columns:
            columns.remove(suffix_col)
            columns.append(suffix_col)
    if 'appointment_date' in columns:
        columns.remove('appointment_date')
    final_df = final_df[columns]

# -------------------------------
# 🔹 ADD APPOINTMENT FIELDS
# -------------------------------
final_df['notes'] = ''

# Add logic for notes based on dates
final_df['notes'] = final_df.apply(
    lambda row: 'Investigate Pharmacy' if pd.notna(row['Last Visit Date']) and pd.notna(row['Date due for Pharmacy']) and row['Last Visit Date'] >= row['Date due for Pharmacy'] else '',
    axis=1
)

# Handle Phone Number column G to J
if 'Phone Number' in final_df.columns and 'extracted_cellnumber' in final_df.columns:
    final_df['Phone Number'] = final_df['Phone Number'].apply(clean_phone).fillna('')
    final_df['extracted_cellnumber'] = final_df.apply(
        lambda row: row['Phone Number'] if pd.isna(row['extracted_cellnumber']) or row['extracted_cellnumber'] == '' else f"{row['extracted_cellnumber']}, {row['Phone Number']}" if row['Phone Number'] != '' else row['extracted_cellnumber'],
        axis=1
    )
    final_df.drop(columns=['Phone Number'], inplace=True)

# -------------------------------
# 🔹 FLAG ISSUES
# -------------------------------
def flag_phone(cell):
    if cell == '':
        return 'NO NUMBER'
    return ''

final_df['phone_flag'] = final_df[OUTPUT_CELL_COL].apply(flag_phone)

# -------------------------------
# 🔹 SAVE OUTPUT
with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
    final_df.to_excel(writer, index=False, sheet_name='Sheet1')
    ws = writer.sheets['Sheet1']

    for date_col in DATE_COLUMNS:
        if date_col in final_df.columns:
            col_idx = final_df.columns.get_loc(date_col) + 1
            col_letter = openpyxl.utils.get_column_letter(col_idx)
            for row in range(2, len(final_df) + 2):
                ws[f'{col_letter}{row}'].number_format = 'DD/MM/YYYY'

print("✅ Appointment Creation Tool completed!")
print(f"📁 Output saved to: {OUTPUT_FILE}")