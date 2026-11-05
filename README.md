TECHNICAL DOCUMENTATION: METEOROLOGICAL DATA PROCESSOR

1 - SYSTEM OVERVIEW

This Python script processes and consolidates raw meteorological station data stored in .txt files into a standardized Microsoft Excel spreadsheet.

The script performs structural validation, sensor failure detection, UTC and UTC-3 timestamp processing, numeric data conversion, monthly time-series auditing, and automatic generation of a PDF validation report.

The processing is performed in batches, with one month of data processed at a time.

2 - DATA ORGANIZATION

The .txt files must be organized into separate directories according to their reference month.

Example:

Data_2026/01_January/

Each execution should process only one month. The temporal audit determines the expected month from the earliest valid UTC timestamp found in the processed data.

Files from different months must not be mixed in the same input directory. This is an operational requirement and is not enforced by an automatic blocking validation. If files from different months are processed together, the script will still use the month associated with the earliest valid UTC timestamp as the reference month, and records belonging to other months may be reported as outside the expected temporal tolerance.

3 - MAIN FEATURES

Input and output folder selection using Tkinter dialogs.

Processing of all .txt files located directly in the selected input folder.

Verification of the expected 59 commas per TXT file. Each TXT file is expected to represent a single meteorological record, and the comma-count verification is performed on the complete content of each file.

Detection of sensor failure flags beginning with "//".

Conversion of failure flags and empty fields to null values.

Interpretation of the original date and time as UTC.

Automatic calculation of UTC-3 by subtracting three hours. This calculation uses a fixed three-hour offset and does not apply historical time-zone or daylight-saving-time rules.

Conversion of meteorological measurements to numeric values.

Standardization of the output column structure.

Automatic Excel column width adjustment.

Validation of missing, unexpected, and completely empty columns.

Validation of UTC timestamps.

Analysis of expected 15-minute sampling points.

Timestamp tolerance of +/- 10 seconds.

Detection of missing timestamps and temporal gaps.

Detection of records outside the timestamp tolerance.

Identification of possible temporal duplicates.

Automatic PDF validation report generation.

4 - REQUIREMENTS

Python 3.8 or later is recommended.

Required packages:

pandas

openpyxl

reportlab

Install them using:

pip install pandas openpyxl reportlab

Tkinter is also required for the graphical folder-selection dialogs and is normally included with standard Python installations.

5 - INPUT FILE STRUCTURE

Expected/recommended filename format:

EMA_SER_01_15mYYYYMMDD_HHMM.txt

The script does not enforce this filename pattern. All .txt files directly inside the selected input folder are processed.

Each .txt file must contain a single meteorological record. The script treats the complete content of each file as one record during structural processing and comma-count verification.

Expected delimiter:

Comma (,)

Expected number of commas:

59

Basic field structure:

[0] Place / Station Identifier

[1] Sampling Frequency

[2] UTC Date

[3] UTC Time

[4 onwards] Meteorological measurements

The UTC date and time are combined into a single timestamp. A second timestamp, UTC-3, is generated automatically by applying a fixed offset of three hours to the UTC timestamp. This operation does not account for historical daylight-saving-time or other time-zone rule changes.

6 - DATA PROCESSING

Sensor failure values beginning with "//" and empty fields are converted to null values.

Meteorological measurement columns are converted to numeric values. Values that cannot be converted are stored as missing values.

The following columns are not converted to numeric values:

Place

freq

UTC

UTC-3

If a processed record contains fewer fields than required, the missing fields are filled with null values.

If it contains more fields than supported by the standardized structure, the excess fields are truncated.

Structural anomalies are reported but do not automatically prevent the file from being processed.

7 - TEMPORAL AUDIT

After the Excel file is generated, the script performs a temporal audit.

The expected sampling frequency is:

15 minutes

The default timestamp tolerance is:

+/- 10 seconds

The expected sequence covers the complete reference month, from the first day at 00:00:00 to the last day at 23:45:00.

The expected period start and end dates are included in the PDF report metadata and are automatically determined from the month associated with the earliest valid UTC timestamp found in the dataset.

The reference month determined by the temporal audit does not prevent records from other months from being processed. Therefore, input files must be organized so that each execution contains data from only one reference month.

The audit evaluates:

Valid and invalid UTC timestamps.

Expected sampling points.

Covered sampling points.

Missing sampling points.

Missing-data percentage.

Consecutive temporal gaps.

Records outside the tolerance window.

Possible temporal duplicates.

A possible temporal duplicate occurs when more than one reading falls within the tolerance window of the same expected 15-minute timestamp.

8 - OUTPUT FILES

The script generates two files in the selected output directory:

METEOROLOGICAL_PROCESSED.xlsx

Contains the consolidated meteorological data in the "Meteorological Data" worksheet.

METEOROLOGICAL_PROCESSING_REPORT.pdf

Contains the structural and temporal validation results, including:

• Report generation date;

• Expected period start and end dates;

• TXT structure verification;

• Sensor failure flag detection;

• Spreadsheet validation;

• Temporal coverage analysis;

• Missing-data gap analysis;

• Records outside tolerance;

• Possible temporal duplicates.

9 - VALIDATION LIMITATIONS

The script performs structural and temporal validation only.

It does not verify:

Physical plausibility of meteorological measurements.

Sensor calibration.

Instrument accuracy.

Measurement uncertainty.

Scientific consistency between meteorological variables.

The original TXT timestamps are assumed to represent UTC. The UTC-3 timestamp is obtained using a fixed three-hour offset and does not account for historical daylight-saving-time or other time-zone rule changes.

The script does not automatically reject or stop processing when files from different reference months are present. Input data organization by month is therefore the responsibility of the user.

Possible duplicates and records outside tolerance are reported for review but are not automatically removed from the dataset.

10 - EXECUTION

1 - Place the .txt files for a single month in the same input folder. Each .txt file must represent a single meteorological record. Do not mix files from different reference months in the same processing batch.

2 - Run:

python script_name.py

3 - Select the input folder.

4 - Select the output folder.

5 - Monitor the validation information displayed in the console.

6 - After processing, check the generated files:

METEOROLOGICAL_PROCESSED.xlsx

METEOROLOGICAL_PROCESSING_REPORT.pdf

The Excel file contains the processed dataset, while the PDF contains the corresponding automated validation report.