<<<<<<< HEAD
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
* **Time Normalization & Time Zone Handling:** Reading original date and time fields as local time (UTC-3) and automatically calculating UTC time (adding 3 hours).
* **Data Cleaning:** Automatic detection and conversion of sensor reading error flags (such as "////") into null values (blank cells).
* **Data Typing:** Enforced conversion of numeric sensor series to prevent text-formatting warnings in Excel.
* **Layout Auto-Adjustment:** Dynamic column width adjustment in the final spreadsheet based on content length.
* **Advanced Time-Series Audit (Gap Analysis):** Post-Excel generation validation that checks 15-minute coverage across the entire month (from day 01 at 00:00:00 to the last day at 23:45:00), using a +/- 10-second tolerance window per reading and printing gap details and duration to the console.

## 4. ENVIRONMENT AND PREREQUISITES

* **Interpreter:** Python version 3.8 or higher.
* **Third-Party Dependencies:** `pandas` (data manipulation and structuring), `openpyxl` (Excel writing and formatting engine), and `tkinter` (native GUI framework).
* **Dependency installation command:** `pip install pandas openpyxl`

## 5. INPUT FILE STRUCTURE (.TXT)
=======
TECHNICAL DOCUMENTATION: METEOROLOGICAL DATA PROCESSOR
================================================================================

SYSTEM OVERVIEW
--------------------------------------------------------------------------------
This Python script automates the ingestion, structural auditing, sensor error 
flagging, and consolidation of raw weather station telemetry files (.txt format) 
into a standardized Microsoft Excel workbook (.xlsx).

The pipeline features a native GUI for path selection, automatic missing-file 
detection based on calendar length (including leap years), timezone calculation 
(UTC to UTC-3), automated null-value casting, data type enforcement, and post-export 
spreadsheet integrity auditing.


MANDATORY DATA ORGANIZATION REQUIREMENT
--------------------------------------------------------------------------------
To ensure precise monthly gap analysis and consolidated reporting:

1. Directory Isolation: Raw .txt files must be pre-grouped into dedicated monthly 
   directories (e.g., /Data_2026/01_January/).
2. Execution Scope: The script MUST be executed individually for each monthly 
   directory.
3. Consolidator Scope: The output Excel workbook compiles records exclusively for 
   the selected directory.


TECHNICAL FEATURES
--------------------------------------------------------------------------------
• Directory Selection: Interactive Tkinter-based system dialogs for input/output pathing.
• Missing File Detection (Pre-processing):
  - Extracts timestamp signatures from filenames (expected: 15mYYYYMMDD_HHMM).
  - Dynamically computes expected 15-minute file counts based on month length 
    (28, 29, 30, or 31 days -> 2,688 to 2,976 expected files).
  - Pinpoints missing timestamps and groups missing records by day.
• Structural File Verification:
  - Validates delimiter counts (flags files deviating from 59 commas).
  - Scans raw text files for explicit sensor failure flags ("////").
• Time Normalization & Adjustment:
  - Combines UTC date and time into standard ISO format.
  - Automatically derives UTC-3 local time via timedelta shifts.
• Data Cleansing & Casting:
  - Replaces sensor failure flags ("////") and empty strings with null values (None).
  - Forces numeric conversion across all sensor columns for mathematical readiness in Excel.
• Output Spreadsheet Audit (Post-processing):
  - Verifies target column structure and identifies 100% empty columns.
  - Checks time interval continuity in UTC-3 (15 minutes ± 5-second tolerance).
• Dynamic Formatting: Auto-adjusts column widths in OpenPyXL upon export.


ENVIRONMENT AND DEPENDENCIES
--------------------------------------------------------------------------------
• Interpreter: Python 3.8+
• Required Libraries:
  - pandas (Data manipulation and temporal analysis)
  - openpyxl (Excel layout rendering engine)
  - tkinter (GUI folder dialogs - bundled with standard Python installations)

Installation Command:
pip install pandas openpyxl

>>>>>>> 3b26aab501d3d1cbf6ea19ef3e52405d1c3ab616

INPUT FILE STRUCTURE (.TXT)
--------------------------------------------------------------------------------
• Naming Convention: EMA_SER_01_15mYYYYMMDD_HHMM.txt
• Delimiter: Comma (,)
• Sequence Mapping:
  [0] Station Identifier (Place)
  [1] Sampling Frequency (freq)
  [2] UTC Date (DD/MM/YYYY)
  [3] UTC Time (HH:MM:SS)
  [4..60] Sequential meteorological sensor readings (57 readings)

<<<<<<< HEAD
* `[0]` Station Identifier (Place)
* `[1]` Sampling Frequency (freq)
* `[2]` Local Date in UTC-3 (DD/MM/YYYY)
* `[3]` Local Time in UTC-3 (HH:MM:SS)
* `[4 onwards]` Sequential weather sensor readings.

## 6. EXECUTION PROCEDURE

1. Verify that the .txt files for the target month are isolated in their respective directory.
2. Run the routine via command line: `python script_name.py`
3. In the first popup window, select the INPUT directory for the target month.
4. In the second popup window, select the DESTINATION directory for the output spreadsheet.
5. Monitor structural audit warnings and gap analysis detailed in the console.
6. Upon completion, the `METEOROLOGICAL_PROCESSED.xlsx` file will be available in the chosen destination directory.

## 7. CONSOLIDATED COLUMN MAPPING

The generated spreadsheet contains 61 standardized columns in the "Meteorological Data" sheet, arranged in the following order:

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
=======

EXECUTION PROCEDURE
--------------------------------------------------------------------------------
1. Ensure all .txt files for the target month reside in a single directory.
2. Launch the script via terminal: python script_name.py
3. In the input dialog, select the month folder containing .txt files.
4. In the output dialog, select the target folder for spreadsheet export.
5. Review real-time console reports for:
   - Missing monthly files / missing days
   - Files with incorrect comma counts
   - Sensor error flags ("////") detected
   - Spreadsheet interval anomalies
6. Access the generated file "METEOROLOGICAL_PROCESSED.xlsx" in the destination directory.


CONSOLIDATED COLUMN MAPPING (61 COLUMNS)
--------------------------------------------------------------------------------
• Time Metadata: Place, freq, UTC, UTC-3
• Internal Environment: Int temp
• Atmospheric Pressure: Inst press, Avg press, Max press, Min press
• Air Temperature: Inst temp, Avg temp, Max temp, Min temp
• Relative Humidity: Inst RH, Avg RH, Max RH, Min RH
• Pyranometer Radiation (LPPYRA02): Inst, Avg, Max, Min Solar Rad
• Net Radiation (LPNET14): Inst, Avg, Max, Min Solar Rad
• Reflected Solar Rad: Inst, Radiação solar refletida med, Avg, Min
• Infrared Radiation: Inst, Avg, Max, Min IR Rad
• Surface Radiation: Inst, Avg, Max, Min Surf Rad
• Net Solar Radiation: Inst, Avg, Max, Min Net Solar Rad
• Sensor Body Temperature: Inst, Avg, Max, Min LPNET14 NTC Temp
• Wind Direction: Avg, Max, Min Wind Dir
• Wind Speed: Avg, Max, Min Wind Spd
• Soil Parameters: Inst/Avg/Max/Min Soil Temp, Inst/Avg/Max/Min Soil Moist
• Precipitation: Precipitation
>>>>>>> 3b26aab501d3d1cbf6ea19ef3e52405d1c3ab616
