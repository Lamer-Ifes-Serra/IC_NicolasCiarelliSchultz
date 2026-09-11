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
