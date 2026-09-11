import os
import glob
import tkinter as tk
from tkinter import filedialog
import pandas as pd

def select_folders():
    """Opens file dialogs to select input and output directories."""
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)

    print("Select input folder containing .txt files...")
    input_folder = filedialog.askdirectory(title="Select Input Folder")
    
    if not input_folder:
        print("Operation cancelled.")
        return None, None

    print("Select output folder to save the spreadsheet...")
    output_folder = filedialog.askdirectory(title="Select Output Folder")
    
    return input_folder, output_folder

def verify_comma_count(files):
    """
    Checks the comma count in each .txt file and outputs terminal warnings
    if the count is less than or greater than 59.
    """
    print("\n--- 1. VERIFYING COMMA COUNT IN TXT FILES ---")
    for file_path in files:
        file_name = os.path.basename(file_path)
        with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
            content = "".join(line.strip() for line in f)
            comma_count = content.count(',')

            if comma_count < 59:
                print(f"ATTENTION: The file '{file_name}' has FEWER THAN 59 commas! (Total: {comma_count})")
            elif comma_count > 59:
                print(f"NOTICE: The file '{file_name}' has MORE THAN 59 commas! (Total: {comma_count})")
    print("---------------------------------------------------\n")

def check_sensor_errors(files):
    """Checks for sensor error flags ('////') in any column of the .txt files."""
    print("--- 2. CHECKING FOR SENSOR FAILURE FLAGS ('////') ---")
    errors_found = 0

    for file_path in files:
        file_name = os.path.basename(file_path)
        with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
            content = f.read().replace('\n', '').replace('\r', '')
            parts = [p.strip() for p in content.split(',')]
            
            for idx, value in enumerate(parts, start=1):
                if value.startswith('//'):
                    print(f"⚠️ Error flag detected! File: '{file_name}' | Column: {idx} | Value: '{value}'")
                    errors_found += 1

    if errors_found == 0:
        print("No '////' error flags were found in the text files.")
    else:
        print(f"Total '////' failure flags detected: {errors_found}")
    print("----------------------------------------------------\n")

def audit_generated_spreadsheet(excel_path, expected_columns):
    """
    Reads the generated spreadsheet and validates:
    1. If column names match expected list.
    2. If any columns are completely empty.
    3. If timestamps in 'UTC-3' have a 15-minute interval (with ±5s tolerance).
    """
    print("\n--- 3. AUDITING GENERATED EXCEL SPREADSHEET ---")
    if not os.path.exists(excel_path):
        print(f"Error: File '{excel_path}' was not found.")
        return

    df = pd.read_excel(excel_path, sheet_name="Meteorological Data")

    # A. Check Column Names
    current_columns = list(df.columns)
    if current_columns == expected_columns:
        print("✅ Column structure and names: CORRECT.")
    else:
        print("⚠️ COLUMN MISMATCH DETECTED:")
        missing_columns = set(expected_columns) - set(current_columns)
        if missing_columns:
            print(f"   -> Missing columns: {missing_columns}")

    # B. Check for Entirely Empty Columns
    empty_columns = [col for col in df.columns if df[col].isnull().all()]
    if empty_columns:
        print(f"⚠️ COMPLETELY EMPTY COLUMNS FOUND ({len(empty_columns)}):")
        for col in empty_columns:
            print(f"   -> Column: '{col}'")
    else:
        print("✅ No column is 100% empty.")

    # C. Check Time Intervals (15 minutes ± 5 seconds)
    if "UTC-3" in df.columns:
        df['dt_utc3'] = pd.to_datetime(df['UTC-3'], format='%d/%m/%Y %H:%M:%S', errors='coerce')
        df_valid = df.dropna(subset=['dt_utc3']).sort_values('dt_utc3')

        if len(df_valid) > 1:
            differences_seconds = df_valid['dt_utc3'].diff().dt.total_seconds()
            
            # Acceptance window: 15 minutes (900s) ± 5 seconds -> [895s, 905s]
            min_allowed = (15 * 60) - 5  # 895 seconds
            max_allowed = (15 * 60) + 5  # 905 seconds
            
            anomalies = df_valid[(differences_seconds < min_allowed) | (differences_seconds > max_allowed)]
            anomalies = anomalies.iloc[1:] if len(anomalies) > 0 and pd.isna(differences_seconds.iloc[0]) else anomalies

            if len(anomalies) == 0:
                print("✅ Time interval: All records are spaced by 15 minutes (within ±5s tolerance).")
            else:
                print(f"⚠️ TIME ANOMALIES FOUND ({len(anomalies)} occurrences outside tolerance):")
                for idx, row in anomalies.head(10).iterrows():
                    total_sec = differences_seconds[idx]
                    minutes = int(total_sec // 60)
                    seconds = int(total_sec % 60)
                    print(f"   -> Excel Row {idx + 2}: Timestamp {row['UTC-3']} (Diff: {minutes}m {seconds}s from previous record)")
                if len(anomalies) > 10:
                    print(f"   ... and {len(anomalies) - 10} more timestamp misalignments.")
        else:
            print("⚠️ Insufficient records to validate time intervals in 'UTC-3' column.")
    else:
        print("❌ 'UTC-3' column not found for time auditing.")

    print("-----------------------------------------------------\n")

def process_weather_files():
    input_folder, output_folder = select_folders()
    if not input_folder or not output_folder:
        return
        
    files = glob.glob(os.path.join(input_folder, "*.txt"))

    if not files:
        print("No .txt files found in the input folder.")
        return

    # Run preliminary checks on text files
    verify_comma_count(files)
    check_sensor_errors(files)

    final_columns = [
        "Place", "freq", "UTC", "UTC-3", "Int temp", "Inst press", "Avg press", "Max press", "Min press",
        "Inst temp", "Avg temp", "Max temp", "Min temp", 
        "Inst RH", "Avg RH", "Max RH", "Min RH",
        "Inst Solar Rad LPPYRA02", "Avg Solar Rad LPPYRA02", "Max Solar Rad LPPYRA02", "Min Solar Rad LPPYRA02",
        "Inst Solar Rad LPNET14", "Avg Solar Rad LPNET14", "Max Solar Rad LPNET14", "Min Solar Rad LPNET14",
        "Inst Refl Solar Rad", "Radiação solar refletida med", "Avg Refl Solar Rad", "Min Refl Solar Rad",
        "Inst IR Rad", "Avg IR Rad", "Max IR Rad", "Min IR Rad",
        "Inst Surf Rad", "Avg Surf Rad", "Max Surf Rad", "Min Surf Rad",
        "Inst Net Solar Rad", "Avg Net Solar Rad", "Max Net Solar Rad.", "Min Net Solar Rad.",
        "Inst LPNET14 NTC Temp", "Avg LPNET14 NTC Temp", "Max. LPNET14 NTC Temp", "Min LPNET14 NTC Temp",
        "Avg Wind Dir", "Max Wind Dir", "Min Wind Dir",
        "Avg Wind Spd", "Max Wind Spd", "Min Wind Spd",
        "Inst Soil Temp", "Avg Soil Temp", "Max Soil Temp", "Min Soil Temp",
        "Inst Soil Moist", "Avg Soil Moist", "Max Soil Moist", "Min Soil Moist",
        "Precipitation"
    ]

    spreadsheet_rows = []

    for file_path in files:
        with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
            full_content = f.read().replace('\n', '').replace('\r', '')
            
            # Keep empty fields between consecutive commas
            parts = [p.strip() for p in full_content.split(',')]
            
            if len(parts) < 4:
                continue
            
            local = parts[0]
            freq = parts[1]
            data_utc = parts[2]
            hora_utc = parts[3]
            
            utc_combined = f"{data_utc} {hora_utc}"
            
            try:
                dt_utc = pd.to_datetime(utc_combined, errors='coerce')
                if pd.notnull(dt_utc):
                    dt_utc_3 = dt_utc - pd.Timedelta(hours=3)
                    utc3_combined = dt_utc_3.strftime('%d/%m/%Y %H:%M:%S')
                    utc_combined = dt_utc.strftime('%d/%m/%Y %H:%M:%S')
                else:
                    utc3_combined = ""
            except Exception:
                utc3_combined = ""
            
            remaining_data = parts[4:]
            processed_line = [local, freq, utc_combined, utc3_combined] + remaining_data
            
            # Replace "////" flags or empty values with None
            processed_line = [
                None if (str(item).startswith('//') or item == "") else item 
                for item in processed_line
            ]
            
            if len(processed_line) < len(final_columns):
                processed_line += [None] * (len(final_columns) - len(processed_line))
            else:
                processed_line = processed_line[:len(final_columns)]
                
            spreadsheet_rows.append(processed_line)

    if not spreadsheet_rows:
        print("No data could be extracted.")
        return

    df_consolidated = pd.DataFrame(spreadsheet_rows, columns=final_columns)
    
    ignored_columns = ["Place", "freq", "UTC", "UTC-3"]
    for col in df_consolidated.columns:
        if col not in ignored_columns:
            df_consolidated[col] = pd.to_numeric(df_consolidated[col], errors='coerce')

    save_path = os.path.join(output_folder, "METEOROLOGICAL_PROCESSED.xlsx")
    
    print("Saving final Excel file...")
    with pd.ExcelWriter(save_path, engine='openpyxl') as writer:
        df_consolidated.to_excel(writer, sheet_name="Meteorological Data", index=False)
        
        worksheet = writer.sheets["Meteorological Data"]
        for col in worksheet.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = col[0].column_letter
            worksheet.column_dimensions[col_letter].width = max(max_len + 3, 11)

    print(f"\nCompleted successfully! Spreadsheet generated at:\n-> {save_path}")

    # Audit the output Excel spreadsheet
    audit_generated_spreadsheet(save_path, final_columns)

if __name__ == "__main__":
    process_weather_files()