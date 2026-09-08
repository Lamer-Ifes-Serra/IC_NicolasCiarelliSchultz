TECHNICAL DOCUMENTATION: METEOROLOGICAL DATA PROCESSOR

1. SYSTEM OVERVIEW

This Python script automates the processing, structural validation, and consolidation of raw weather station data (in .txt format) into standardized spreadsheets in Microsoft Excel format (.xlsx).

The solution features a graphical user interface for directory selection, continuous record processing, time zone standardization, and data type formatting.

2. MANDATORY DATA ORGANIZATION REQUIREMENT (MONTH BY MONTH)

To ensure the integrity of monthly data consolidation, files must strictly follow this preliminary organization structure:

* Pre-processing: The .txt files must be grouped in advance into separate directories (folders) corresponding to their respective reference month (e.g., /Data_2026/01_January/).
* Batch Execution: Processing must be executed by selecting the specific month folder as the input directory.
* Storage: The generated spreadsheet will consolidate exclusively the records contained within the selected directory.

3. TECHNICAL FEATURES

* Operational Interface: Input and output directory selection via system dialog boxes (Tkinter).
* Structural Audit: Preliminary file integrity check through delimiter counting (expecting 59 commas per file), outputting warnings to the console upon discrepancies.
* Time Normalization: Merging date and time fields into UTC format and automatically calculating local time (UTC-3).
* Data Cleaning: Automatic detection and conversion of reading error flags (such as "////") into null values (blank cells).
* Data Typing: Enforced conversion of numeric sensor series to prevent text-formatting warnings in Excel.
* Layout Auto-Adjustment: Dynamic column width adjustment in the final spreadsheet based on content length.

4. ENVIRONMENT AND PREREQUISITES

* Interpreter: Python version 3.8 or higher.
* Third-Party Dependencies:
* pandas (Data manipulation and structuring)
* openpyxl (Excel writing and formatting engine)
* tkinter (Native GUI framework)



Dependency installation command:
pip install pandas openpyxl

5. INPUT FILE STRUCTURE (.TXT)

Input files must use commas as delimiters and adhere to the following initial field sequence:

[0] Station Identifier (Place)
[1] Sampling Frequency (freq)
[2] UTC Date (YYYY-MM-DD)
[3] UTC Time (HH:MM:SS)
[4 onwards] Sequential weather sensor readings.

6. EXECUTION PROCEDURE
7. Verify that the .txt files for the target month are isolated in their respective directory.
8. Run the routine via command line:
python script_name.py
9. In the first popup window, select the INPUT directory for the target month.
10. In the second popup window, select the DESTINATION directory for the output spreadsheet.
11. Monitor audit warnings displayed in the console.
12. Upon completion, the "METEOROLOGICAL_PROCESSED.xlsx" file will be available in the chosen destination directory.
13. CONSOLIDATED COLUMN MAPPING

The generated spreadsheet contains 61 standardized columns in the following order:

* Time Metadata: Place, freq, UTC, UTC-3
* Atmospheric Pressure: Int temp, Inst press, Avg press, Max press, Min press
* Air Temperature: Inst temp, Avg temp, Max temp, Min temp
* Relative Humidity: Inst RH, Avg RH, Max RH, Min RH
* Solar & Infrared Radiation: LPPYRA02, LPNET14, Reflected Radiation, IR, Surface, and Net Radiation sensors
* Wind Data: Direction (Avg, Max, Min) and Speed (Avg, Max, Min)
* Soil & Rainfall: Soil Temperature, Soil Moisture, Precipitation
