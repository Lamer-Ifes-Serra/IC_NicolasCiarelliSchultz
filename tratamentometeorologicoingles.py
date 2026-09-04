import os
import glob
import tkinter as tk
from tkinter import filedialog
import pandas as pd

def select_folder():
    """Opens file dialogs to select input and output directories."""
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)

    print("Select input folder with .txt files...")
    input_folder = filedialog.askdirectory(title="Select Input Folder")
    
    if not input_folder:
        print("Operação cancelada.")
        return None, None

    print("Select output folder to save the spreadsheet...")
    output_folder = filedialog.askdirectory(title="Select output folder")
    
    return input_folder, output_folder

def verify_comma_count(files):
    """
    Checks the comma count in each .txt file and outputs a terminal warning
if the count is less than (or not equal to) 59.
    """
    print("\n--- Starting comma verification in files ---")
    found_discrepancy = False

    for file_path in files:
        file_name = os.path.basename(file_path)
        with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
            content = f.read()
            comma_count = content.count(',')

            if comma_count < 59:
                print(f"ATTENTION: The file '{file_name}' has FEWER THAN 59 commas (Total:{comma_count}).")
                found_discrepancy = True
            elif comma_count > 59:
                print(f"ATTENTION: The file '{file_name}' has MORE THAN 59 commas (Total: {comma_count}).")
                found_discrepancy = True

    if not found_discrepancy:
        print("All files have exactly 59 commas.")
    print("------------------------------------------------------\n")

def process_weather_files():
    input_folder, output_folder = select_folder()
    if not input_folder or not output_folder:
        return
    
    # Exact list of columns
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
    files = glob.glob(os.path.join(input_folder, "*.txt"))
    # Performs a preliminary comma check before processing
    verify_comma_count(files)

    if not files:
        print("Nenhum arquivo .txt encontrado na pasta de entrada.")
        return

    for file_path in files:
        with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
            full_content = ""
            for linha in f:
                # Remove line breaks and join everything into a single continuous string
                full_content += " " + linha.strip()
            
            # Split the data using a comma as the separator
            parts = [p.strip() for p in full_content.split(',') if p.strip()]
            
            if len(parts) < 5:
                continue
            
            # Extract the initial parameters
            local = parts[0]      # E.g., EMA_SER_01
            freq = parts[1]       # E.g., 15m
            data_utc = parts[2]   # E.g., 2026-01-01
            hora_utc = parts[3]   # E.g., 00:00:07
            
            # Rule: 3rd and 4th data points combined into the same UTC cell
            utc_combined = f"{data_utc} {hora_utc}"
            
            # Automatic UTC-3 calculation (Subtracts 3 hours from UTC)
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
            
            # The remaining numerical data (from original index 4 onwards)
            remaining_data = parts[4:]
            
            # Assemble the final row structure aligned with the requested columns
            processed_line = [local, freq, utc_combined, utc3_combined] + remaining_data
            
            # Replace error flags ("////") or empty strings with None so Excel recognizes them as empty cells
            processed_line = [None if (str(item).startswith('//') or item == "") else item for item in processed_line]
            
            # Adjust the size in case there are missing or extra columns in the text file
            if len(processed_line) < len(final_columns):
                processed_line += [None] * (len(final_columns) - len(processed_line))
            else:
                processed_line = processed_line[:len(final_columns)]
                
            spreadsheet_rows.append(processed_line)

    if not spreadsheet_rows:
        print("No data could be extracted.")
        return

    # Generate the DataFrame and export to Excel
    df_consolidated = pd.DataFrame(spreadsheet_rows, columns=final_columns)
    
    # Try to convert numerical columns to the correct format (prevents numbers from being saved as text)
    ignored_columns = ["local", "freq", "UTC", "UTC-3"]
    for col in df_consolidated.columns:
        if col not in ignored_columns:
            df_consolidated[col] = pd.to_numeric(df_consolidated[col], errors='coerce')

    save_path = os.path.join(output_folder, "METEOROLOGICAL_PROCESSED.xlsx")
    
    print("Saving final Excel file...")
    with pd.ExcelWriter(save_path, engine='openpyxl') as writer:
        df_consolidated.to_excel(writer, sheet_name="Dados Meteorológicos", index=False)
        
        # Automatic column width adjustment
        worksheet = writer.sheets["Dados Meteorológicos"]
        for col in worksheet.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = col[0].column_letter
            worksheet.column_dimensions[col_letter].width = max(max_len + 3, 11)

    print(f"\nConcluído com sucesso! Planilha gerada em:\n-> {save_path}")

if __name__ == "__main__":
    process_weather_files()