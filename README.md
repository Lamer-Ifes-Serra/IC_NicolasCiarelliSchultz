# TECHNICAL DOCUMENTATION: METEOROLOGICAL DATA PROCESSOR

## 1. SYSTEM OVERVIEW

This Python script automates the processing, structural validation, time-series auditing, and consolidation of raw weather station data (in .txt format) into standardized spreadsheets in Microsoft Excel format (.xlsx). The solution features a graphical user interface for directory selection, continuous record processing, time zone standardization (UTC and UTC-3), and automatic data type formatting.

## 2. MANDATORY DATA ORGANIZATION REQUIREMENT (MONTH BY MONTH)

To ensure the integrity of monthly data consolidation, files must strictly follow this preliminary organization structure:

* **Pre-processing:** The .txt files must be grouped in advance into separate directories corresponding to their respective reference month (e.g., `/Data_2026/01_January/`).
* **Batch Execution:** Processing must be executed by selecting the specific month folder as the input directory.
* **Storage:** The generated spreadsheet will consolidate exclusively the records contained within the selected directory.

## 3. TECHNICAL FEATURES

* **Operational Interface:** Input and output directory selection via system dialog boxes (Tkinter).
* **Preliminary Structural Audit:** File integrity check through delimiter counting (expecting exactly 59 commas per file), outputting warnings to the console upon discrepancies.
* **Sensor Failure Flag Detection:** Scans text files for sensor error flags (such as strings starting with `//` or `////`), logging the specific file, column, and value to the console.
* **Time Normalization & Time Zone Handling:** Reading original date and time fields from the TXT as **UTC** and automatically calculating **UTC-3** (subtracting 3 hours).
* **Data Cleaning:** Automatic detection and conversion of sensor reading error flags (such as "////") into null values (blank cells).
* **Data Typing:** Enforced conversion of numeric sensor series to prevent text-formatting warnings in Excel (ignoring structural metadata columns).
* **Layout Auto-Adjustment:** Dynamic column width adjustment in the final spreadsheet based on content length.
* **Advanced Time-Series Audit (Gap Analysis):** Post-Excel generation validation that checks 15-minute coverage across the entire month (from day 01 at 00:00:00 to the last day at 23:45:00), using a +/- 10-second tolerance window per reading and printing gap details and duration (cleanly formatted in days, hours, and minutes) to the console.

## 4. ENVIRONMENT AND PREREQUISITES

* **Interpreter:** Python version 3.8 or higher.
* **Third-Party Dependencies:** `pandas` (data manipulation and structuring), `openpyxl` (Excel writing and formatting engine), and `tkinter` (native GUI framework).
* **Dependency installation command:** `pip install pandas openpyxl`

## 5. INPUT FILE STRUCTURE (.TXT)

* **Naming Convention:** `EMA_SER_01_15mYYYYMMDD_HHMM.txt`
* **Delimiter:** Comma (,)
* **Sequence Mapping:**
* `[0]` Station Identifier (Place)
* `[1]` Sampling Frequency (freq)
* `[2]` UTC Date (DD/MM/YYYY)
* `[3]` UTC Time (HH:MM:SS)
* `[4 onwards]` Sequential weather sensor readings.



## 6. EXECUTION PROCEDURE

1. Verify that the .txt files for the target month are isolated in their respective directory.
2. Run the routine via command line: `python script_name.py`
3. In the first popup window, select the INPUT directory for the target month.
4. In the second popup window, select the DESTINATION directory for the output spreadsheet.
5. Monitor preliminary comma verification, sensor error flags, structural audit warnings, and gap analysis detailed in the console.
6. Upon completion, the `METEOROLOGICAL_PROCESSED.xlsx` file will be available in the chosen destination directory.

## 7. CONSOLIDATED COLUMN MAPPING

The generated spreadsheet contains standardized columns in the "Meteorological Data" sheet, arranged in the following order:

* **Time Metadata:** Place, freq, UTC, UTC-3
* **Atmospheric Pressure & Internal Temp:** Int temp, Inst press, Avg press, Max press, Min press
* **Air Temperature:** Inst temp, Avg temp, Max temp, Min temp
* **Relative Humidity:** Inst RH, Avg RH, Max RH, Min RH
* **Solar Radiation LPPYRA02:** Inst Solar Rad LPPYRA02, Avg Solar Rad LPPYRA02, Max Solar Rad LPPYRA02, Min Solar Rad LPPYRA02
* **Solar Radiation LPNET14:** Inst Solar Rad LPNET14, Avg Solar Rad LPNET14, Max Solar Rad LPNET14, Min Solar Rad LPNET14
* **Reflected Radiation:** Inst Refl Solar Rad, Radiação solar refletida med, Avg Refl Solar Rad, Min Refl Solar Rad
* **Infrared Radiation:** Inst IR Rad, Avg IR Rad, Max IR Rad, Min IR Rad
* **Surface Radiation:** Inst Surf Rad, Avg Surf Rad, Max Surf Rad, Min Surf Rad
* **Net Radiation:** Inst Net Solar Rad, Avg Net Solar Rad, Max Net Solar Rad., Min Net Solar Rad.
* **LPNET14 NTC Temperature:** Inst LPNET14 NTC Temp, Avg LPNET14 NTC Temp, Max. LPNET14 NTC Temp, Min LPNET14 NTC Temp
* **Wind Data:** Avg Wind Dir, Max Wind Dir, Min Wind Dir, Avg Wind Spd, Max Wind Spd, Min Wind Spd
* **Soil & Rainfall:** Inst Soil Temp, Avg Soil Temp, Max Soil Temp, Min Soil Temp, Inst Soil Moist, Avg Soil Moist, Max Soil Moist, Min Soil Moist, Precipitation