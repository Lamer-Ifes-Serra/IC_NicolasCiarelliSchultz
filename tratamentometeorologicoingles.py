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

def audit_generated_spreadsheet(excel_path, expected_columns, tolerance_seconds=10):
    """
    Reads the generated spreadsheet and validates:
    1. Column structure and 100% empty columns.
    2. Time gaps considering a +/- 10 seconds tolerance window around each 15-minute expected point.
    3. Daily edge protection (starts at 00:00:00 on day 1 and ends at 23:45:00 on the last day).
    4. Duration formatting in clean minutes, hours, and days.
    """
    print("\n--- 3. AUDITING GENERATED EXCEL SPREADSHEET ---")
    if not os.path.exists(excel_path):
        print(f"Error: File '{excel_path}' was not found.")
        return

    df = pd.read_excel(excel_path, sheet_name="Meteorological Data")

    # A. Column Validation
    current_columns = list(df.columns)
    if current_columns == expected_columns:
        print("✅ Column structure and names: CORRECT.")
    else:
        print("⚠️ COLUMN MISMATCH DETECTED:")
        missing_columns = set(expected_columns) - set(current_columns)
        if missing_columns:
            print(f"   -> Missing columns: {missing_columns}")

    # B. Check for 100% Empty Columns
    empty_columns = [col for col in df.columns if df[col].isnull().all()]
    if empty_columns:
        print(f"⚠️ COMPLETELY EMPTY COLUMNS FOUND ({len(empty_columns)}):")
        for col in empty_columns:
            print(f"   -> Column: '{col}'")
    else:
        print("✅ No column is 100% empty.")

    # C. Gap Analysis with +/- 10s Tolerance Window
    if "UTC-3" in df.columns:
        dt_raw = pd.to_datetime(df['UTC-3'], format='%d/%m/%Y %H:%M:%S', errors='coerce').dropna().sort_values()

        if len(dt_raw) == 0:
            print("❌ No valid date records found to audit time intervals.")
            print("-----------------------------------------------------\n")
            return

        min_date = dt_raw.min()
        max_date = dt_raw.max()

        # Start of sequence: 00:00:00 on the 1st day of the month
        start_expected = min_date.floor('D').replace(day=1)
        
        # End of sequence: Last day of the month at 23:45:00
        last_day_of_month = min_date.to_period('M').end_time.date()
        end_expected = pd.to_datetime(last_day_of_month) + pd.Timedelta(hours=23, minutes=45)

        # Generate expected 15-minute sequence
        expected_range = pd.date_range(start=start_expected, end=end_expected, freq='15min')
        total_expected = len(expected_range)

        # Convert actual records to DatetimeIndex for fast range matching
        real_dt_index = pd.DatetimeIndex(dt_raw)

        missing_timestamps = []
        tolerance = pd.Timedelta(seconds=tolerance_seconds)

        # Check each expected timestamp against real timestamps within tolerance window
        for expected_time in expected_range:
            window_start = expected_time - tolerance
            window_end = expected_time + tolerance
            
            # Find readings in window [expected_time - 10s, expected_time + 10s]
            matches = real_dt_index.slice_indexer(window_start, window_end)
            if matches.start == matches.stop:
                missing_timestamps.append(expected_time)

        total_missing = len(missing_timestamps)

        print(f"\n📊 SUMMARY OF EXAMINED PERIOD:")
        print(f"   - Series start: {start_expected.strftime('%d/%m/%Y %H:%M:%S')}")
        print(f"   - Series end:   {end_expected.strftime('%d/%m/%Y %H:%M:%S')}")
        print(f"   - Total expected readings (15 min): {total_expected}")
        print(f"   - Total valid readings found (within +/- {tolerance_seconds}s): {total_expected - total_missing}")
        print(f"   - Total MISSING readings:           {total_missing} ({(total_missing/total_expected)*100:.1f}%)")

        if total_missing > 0:
            print(f"\n⚠️ GAP DETAILS AND MISSING DATA WINDOWS (Tolerance: +/- {tolerance_seconds}s):")
            
            missing_series = pd.Series(missing_timestamps)
            gap_groups = (missing_series.diff() != pd.Timedelta(minutes=15)).cumsum()
            
            for _, group in missing_series.groupby(gap_groups):
                first_missing = group.iloc[0]
                last_missing = group.iloc[-1]
                record_count = len(group)
                
                is_start_edge = (first_missing == start_expected)
                is_end_edge = (last_missing == end_expected)
                
                gap_start_valid = start_expected if is_start_edge else (first_missing - pd.Timedelta(minutes=15))
                gap_end_valid = end_expected if is_end_edge else (last_missing + pd.Timedelta(minutes=15))
                
                if is_start_edge or is_end_edge:
                    total_gap_minutes = record_count * 15
                else:
                    total_gap_minutes = (record_count + 1) * 15

                # 💡 Formatação limpa em Dias, Horas e Minutos
                days = total_gap_minutes // (24 * 60)
                remaining_mins = total_gap_minutes % (24 * 60)
                hours = remaining_mins // 60
                mins = remaining_mins % 60

                time_parts = []
                if days > 0:
                    time_parts.append(f"{days} day{'s' if days > 1 else ''}")
                if hours > 0:
                    time_parts.append(f"{hours} hour{'s' if hours > 1 else ''}")
                if mins > 0 or not time_parts:
                    time_parts.append(f"{mins} min")

                if len(time_parts) > 1:
                    time_str = f"{', '.join(time_parts[:-1])} and {time_parts[-1]}"
                else:
                    time_str = time_parts[0]

                print(f"   -> 🔴 GAP: From {gap_start_valid.strftime('%d/%m/%Y %H:%M')} to {gap_end_valid.strftime('%d/%m/%Y %H:%M')} | Duration: {time_str} | Missing records: {record_count}")
        else:
            print(f"✅ Perfect coverage! No 15-minute gaps found (all readings within +/- {tolerance_seconds}s of nominal time).")

    else:
        print("❌ Column 'UTC-3' not found for time auditing.")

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
        "Avg Wind Spd", "Max Wind Spd", "Min Wind Spd", "Inst Soil Temp", "Avg Soil Temp", "Max Soil Temp", "Min Soil Temp",
        "Inst Soil Moist", "Avg Soil Moist", "Max Soil Moist", "Min Soil Moist",
        "Precipitation"
    ]

    spreadsheet_rows = []

    for file_path in files:
        with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
            full_content = f.read().replace('\n', '').replace('\r', '')
            
            parts = [p.strip() for p in full_content.split(',')]
            
            if len(parts) < 4:
                continue
            
            place = parts[0]
            freq = parts[1]
            original_date = parts[2]
            original_time = parts[3]
            
            # The date and time read from the TXT are now treated as UTC
            utc_combined = f"{original_date} {original_time}"
            
            try:
                dt_utc = pd.to_datetime(utc_combined, errors='coerce')
                if pd.notnull(dt_utc):
                    # Subtracts 3 hours to calculate UTC-3
                    dt_utc_3 = dt_utc - pd.Timedelta(hours=3)
                    
                    utc_combined_str = dt_utc.strftime('%d/%m/%Y %H:%M:%S')
                    utc3_combined_str = dt_utc_3.strftime('%d/%m/%Y %H:%M:%S')
                else:
                    utc_combined_str = ""
                    utc3_combined_str = ""
            except Exception:
                utc_combined_str = ""
                utc3_combined_str = ""
            
            remaining_data = parts[4:]
            
            # Column order: local, freq, UTC, UTC-3, ...
            processed_line = [place, freq, utc_combined_str, utc3_combined_str] + remaining_data
            
            # Replaces "////" or empty strings with None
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