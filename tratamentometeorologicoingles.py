import os
import glob
import tkinter as tk
from tkinter import filedialog
from datetime import datetime

import pandas as pd

# PDF
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    PageBreak,
    KeepTogether,
)

# ============================================================
# CODE SUMMARY
# ============================================================
#
# 1. CONFIGURATION
#    Defines the fixed parameters used throughout the processing,
#    including the expected comma count, timestamp tolerance,
#    expected sampling frequency, and output filenames.
#
# 2. FOLDER SELECTION
#    Opens the folder selection dialogs used to choose the directory
#    containing the original TXT files and the directory where the
#    generated files will be saved.
#
# 3. TXT COMMA COUNT VALIDATION
#    Checks the number of commas in each TXT file and identifies
#    files containing fewer or more fields than expected.
#
# 4. SENSOR ERROR FLAGS
#    Searches the original TXT files for values beginning with "//",
#    which indicate possible sensor failure flags.
#
# 5. AUXILIARY FUNCTION: DURATION
#    Converts durations expressed in minutes into a readable format
#    using days, hours, and minutes.
#
# 6. GENERATED SPREADSHEET AUDIT
#    Audits the structure and temporal consistency of the generated
#    Excel spreadsheet.
#
#    A. COLUMN VALIDATION
#       Checks whether the spreadsheet columns match the expected
#       names, number, and order.
#
#    B. COMPLETELY EMPTY COLUMNS
#       Identifies spreadsheet columns containing no valid data.
#
#    C. UTC / TEMPORAL AUDIT
#       Reads and validates the timestamps contained in the UTC
#       column and separates valid and invalid timestamps.
#
#    D. EXPECTED MONTH RANGE
#       Defines the complete expected monthly period based on the
#       month identified in the processed data, using 15-minute
#       intervals.
#
#    E. MATCH EXPECTED POINTS TO REAL READINGS
#       Compares each expected 15-minute timestamp with the actual
#       readings using the configured timestamp tolerance.
#
#    F. OUTSIDE-TOLERANCE RECORDS
#       Identifies valid timestamped records that do not correspond
#       to any expected point within the configured tolerance.
#
#    G. POSSIBLE TEMPORAL DUPLICATES
#       Identifies additional readings that fall within the same
#       expected timestamp tolerance window.
#
#    H. SUMMARY
#       Displays the main results of the temporal audit, including
#       expected points, covered points, missing records, and
#       possible temporal anomalies.
#
#    I. GAP ANALYSIS
#       Groups consecutive missing timestamps into gaps and
#       calculates the number of missing records and the duration
#       of each gap.
#
# 7. PDF AUXILIARY FUNCTIONS
#    Provides supporting functions used during PDF generation,
#    including page numbering, footer creation, and safe text
#    formatting for ReportLab paragraphs.
#
# 8. PDF GENERATION
#    Generates the technical PDF report containing the processing
#    and validation results.
#
#    TITLE
#       Creates the report title and general metadata, including
#       generation date, expected period, sampling interval, and
#       timestamp tolerance.
#
#    DETERMINE FINAL STATUS
#       Evaluates the validation results and determines whether the
#       report receives PASS or ATTENTION REQUIRED status.
#
#    1. PROCESSING SUMMARY
#       Summarizes the number of TXT files examined, Excel rows,
#       valid UTC timestamps, and invalid UTC timestamps.
#
#    2. TXT STRUCTURE
#       Presents the results of the comma-count validation and lists
#       files with an abnormal number of commas when applicable.
#
#    3. SENSOR FAILURE FLAGS
#       Presents the sensor failure flags detected in the original
#       TXT files, including file, column, and detected value.
#
#    4. SPREADSHEET VALIDATION
#       Presents the results of the spreadsheet structure validation,
#       including column mismatches, missing columns, unexpected
#       columns, and completely empty columns.
#
#    5. TEMPORAL COVERAGE
#       Summarizes the expected temporal range, expected and covered
#       points, missing records, missing percentage, records outside
#       tolerance, and possible temporal duplicates.
#
#    6. GAP ANALYSIS
#       Lists groups of consecutive missing measurements and reports
#       their first and last missing timestamps, number of missing
#       records, and missing duration.
#
#    7. FINAL NOTES
#       Describes the criteria used by the automated validation and
#       clarifies the interpretation and limitations of the results.
#
#    BUILD PDF
#       Builds and saves the final PDF validation report, including
#       the footer and page numbers.
#
# 9. STANDARD PDF TABLE STYLE
#    Defines the standard visual formatting applied to tables in the
#    PDF report, including colors, fonts, borders, alternating row
#    backgrounds, alignment, and spacing.
#
# 10. MAIN PROCESSING
#     Coordinates the complete meteorological data processing
#     workflow from TXT file selection to final output generation.
#
#     PRELIMINARY TXT VALIDATION
#        Runs the comma-count validation and sensor failure flag
#        detection before processing the meteorological data.
#
#     FINAL EXCEL COLUMNS
#        Defines the names and order of the columns used in the
#        final Excel spreadsheet.
#
#     READ AND PROCESS TXT FILES
#        Reads each TXT file, separates its fields, extracts the
#        identification and timestamp information, and prepares the
#        meteorological measurements for consolidation.
#
#        UTC DATE/TIME
#           Combines the original date and time, formats the UTC
#           timestamp, and calculates the corresponding UTC-3 time.
#
#        REPLACE FAILURE FLAGS / BLANKS
#           Replaces sensor failure flags and blank values with
#           missing values before creating the spreadsheet.
#
#        NORMALIZE NUMBER OF COLUMNS
#           Ensures that every processed row contains exactly the
#           number of fields defined by the final Excel structure.
#
#     CHECK EXTRACTION RESULT
#        Verifies whether any data were successfully extracted before
#        continuing with spreadsheet generation.
#
#     CREATE DATAFRAME
#        Creates the consolidated pandas DataFrame and converts the
#        meteorological measurement columns to numeric values.
#
#     SAVE EXCEL
#        Generates the final Excel spreadsheet and automatically
#        adjusts the worksheet column widths.
#
#     AUDIT GENERATED EXCEL
#        Runs the structural and temporal audit on the generated
#        Excel spreadsheet.
#
#     GENERATE PDF REPORT
#        Generates the final PDF validation report using the results
#        collected during TXT validation and spreadsheet auditing.
#
#     FINAL OUTPUT
#        Displays the locations of the generated Excel spreadsheet
#        and PDF validation report.
#
# 11. EXECUTION
#     Starts the complete processing workflow when the Python script
#     is executed directly.
#
# ============================================================


# ============================================================
# CONFIGURATION
# ============================================================

EXPECTED_COMMA_COUNT = 59
DEFAULT_TOLERANCE_SECONDS = 10
EXPECTED_FREQUENCY_MINUTES = 15

EXCEL_FILENAME = "METEOROLOGICAL_PROCESSED.xlsx"
PDF_FILENAME = "METEOROLOGICAL_PROCESSING_REPORT.pdf"


# ============================================================
# FOLDER SELECTION
# ============================================================

def select_folders():
    """Opens dialogs to select input and output directories."""
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    print("Select input folder containing .txt files...")
    input_folder = filedialog.askdirectory(
        title="Select Input Folder"
    )

    if not input_folder:
        print("Operation cancelled.")
        root.destroy()
        return None, None

    print("Select output folder...")
    output_folder = filedialog.askdirectory(
        title="Select Output Folder"
    )

    root.destroy()

    if not output_folder:
        print("Operation cancelled.")
        return None, None

    return input_folder, output_folder


# ============================================================
# 1. TXT COMMA COUNT VALIDATION
# ============================================================

def verify_comma_count(files):
    """
    Checks comma count in each TXT file.

    Returns a dictionary containing the results so they can
    also be included in the PDF report.
    """

    print("\n--- 1. VERIFYING COMMA COUNT IN TXT FILES ---")

    results = {
        "total_files": len(files),
        "correct": [],
        "fewer": [],
        "more": [],
    }

    for file_path in files:
        file_name = os.path.basename(file_path)

        with open(
            file_path,
            "r",
            encoding="utf-8",
            errors="ignore"
        ) as f:
            content = "".join(line.strip() for line in f)

        comma_count = content.count(",")

        if comma_count < EXPECTED_COMMA_COUNT:

            print(
                f"ATTENTION: '{file_name}' has FEWER THAN "
                f"{EXPECTED_COMMA_COUNT} commas! "
                f"(Total: {comma_count})"
            )

            results["fewer"].append({
                "file": file_name,
                "count": comma_count,
            })

        elif comma_count > EXPECTED_COMMA_COUNT:

            print(
                f"NOTICE: '{file_name}' has MORE THAN "
                f"{EXPECTED_COMMA_COUNT} commas! "
                f"(Total: {comma_count})"
            )

            results["more"].append({
                "file": file_name,
                "count": comma_count,
            })

        else:
            results["correct"].append({
                "file": file_name,
                "count": comma_count,
            })

    print(
        f"Correct: {len(results['correct'])} | "
        f"Fewer: {len(results['fewer'])} | "
        f"More: {len(results['more'])}"
    )

    print("---------------------------------------------------\n")

    return results


# ============================================================
# 2. SENSOR ERROR FLAGS
# ============================================================

def check_sensor_errors(files):
    """
    Checks for sensor error flags beginning with '//'.

    Returns detailed information for the PDF report.
    """

    print("--- 2. CHECKING FOR SENSOR FAILURE FLAGS ('////') ---")

    errors = []

    for file_path in files:
        file_name = os.path.basename(file_path)

        with open(
            file_path,
            "r",
            encoding="utf-8",
            errors="ignore"
        ) as f:

            content = f.read().replace("\n", "").replace("\r", "")
            parts = [p.strip() for p in content.split(",")]

            for idx, value in enumerate(parts, start=1):

                if value.startswith("//"):

                    print(
                        f"Error flag detected! "
                        f"File: '{file_name}' | "
                        f"Column: {idx} | "
                        f"Value: '{value}'"
                    )

                    errors.append({
                        "file": file_name,
                        "column": idx,
                        "value": value,
                    })

    if not errors:
        print("No '////' error flags were found.")
    else:
        print(
            f"Total failure flags detected: {len(errors)}"
        )

    print("----------------------------------------------------\n")

    return {
        "total_errors": len(errors),
        "errors": errors,
    }


# ============================================================
# AUXILIARY FUNCTION: DURATION
# ============================================================

def format_duration(total_minutes):
    """Formats minutes as days, hours and minutes."""

    total_minutes = int(total_minutes)

    days = total_minutes // (24 * 60)
    remaining = total_minutes % (24 * 60)

    hours = remaining // 60
    minutes = remaining % 60

    parts = []

    if days:
        parts.append(
            f"{days} day{'s' if days != 1 else ''}"
        )

    if hours:
        parts.append(
            f"{hours} hour{'s' if hours != 1 else ''}"
        )

    if minutes or not parts:
        parts.append(f"{minutes} min")

    if len(parts) > 1:
        return ", ".join(parts[:-1]) + " and " + parts[-1]

    return parts[0]


# ============================================================
# 3. GENERATED SPREADSHEET AUDIT
# ============================================================

def audit_generated_spreadsheet(
    excel_path,
    expected_columns,
    tolerance_seconds=DEFAULT_TOLERANCE_SECONDS
):
    """
    Audits the generated spreadsheet.

    Checks:
    1. Column structure.
    2. Completely empty columns.
    3. Valid timestamps.
    4. Expected 15-minute points.
    5. Missing timestamps.
    6. Gaps.
    7. Records outside tolerance.
    8. Possible temporal duplicates.

    Returns all audit information for the PDF report.
    """

    print("\n--- 3. AUDITING GENERATED EXCEL SPREADSHEET ---")

    audit = {
        "file_exists": os.path.exists(excel_path),
        "column_structure_correct": False,
        "missing_columns": [],
        "unexpected_columns": [],
        "empty_columns": [],
        "total_excel_rows": 0,
        "valid_timestamp_rows": 0,
        "invalid_timestamp_rows": 0,
        "start_expected": None,
        "end_expected": None,
        "total_expected": 0,
        "expected_points_covered": 0,
        "total_missing": 0,
        "missing_percentage": 0.0,
        "records_outside_tolerance": 0,
        "possible_duplicate_records": 0,
        "gaps": [],
        "utc_found": False,
    }

    if not os.path.exists(excel_path):
        print(f"Error: File '{excel_path}' was not found.")
        return audit

    df = pd.read_excel(
        excel_path,
        sheet_name="Meteorological Data"
    )

    audit["total_excel_rows"] = len(df)

    # --------------------------------------------------------
    # A. COLUMN VALIDATION
    # --------------------------------------------------------

    current_columns = list(df.columns)

    audit["column_structure_correct"] = (
        current_columns == expected_columns
    )

    if audit["column_structure_correct"]:
        print("Column structure and names: CORRECT.")

    else:
        print("COLUMN MISMATCH DETECTED.")

        audit["missing_columns"] = sorted(
            set(expected_columns) - set(current_columns)
        )

        audit["unexpected_columns"] = sorted(
            set(current_columns) - set(expected_columns)
        )

        if audit["missing_columns"]:
            print(
                f"Missing columns: "
                f"{audit['missing_columns']}"
            )

        if audit["unexpected_columns"]:
            print(
                f"Unexpected columns: "
                f"{audit['unexpected_columns']}"
            )

    # --------------------------------------------------------
    # B. COMPLETELY EMPTY COLUMNS
    # --------------------------------------------------------

    empty_columns = [
        col
        for col in df.columns
        if df[col].isnull().all()
    ]

    audit["empty_columns"] = empty_columns

    if empty_columns:

        print(
            f"COMPLETELY EMPTY COLUMNS FOUND "
            f"({len(empty_columns)}):"
        )

        for col in empty_columns:
            print(f"   -> {col}")

    else:
        print("No column is 100% empty.")

    # --------------------------------------------------------
    # C. UTC / TEMPORAL AUDIT
    # --------------------------------------------------------

    if "UTC" not in df.columns:

        print("Column 'UTC' not found for time auditing.")
        print("-----------------------------------------------------\n")

        return audit

    audit["utc_found"] = True

    # Parse every UTC value
    dt_all = pd.to_datetime(
        df["UTC"],
        format="%d/%m/%Y %H:%M:%S",
        errors="coerce"
    )

    valid_mask = dt_all.notna()

    audit["valid_timestamp_rows"] = int(valid_mask.sum())
    audit["invalid_timestamp_rows"] = int((~valid_mask).sum())

    dt_raw = dt_all[valid_mask].sort_values()

    if dt_raw.empty:

        print("No valid date records found.")

        print("-----------------------------------------------------\n")

        return audit

    # --------------------------------------------------------
    # D. EXPECTED MONTH RANGE
    # --------------------------------------------------------

    min_date = dt_raw.min()

    # First day of the corresponding month at 00:00
    start_expected = min_date.to_period("M").start_time

    # Last day of month at 23:45
    end_expected = (
        min_date.to_period("M").end_time.normalize()
        + pd.Timedelta(hours=23, minutes=45)
    )

    audit["start_expected"] = start_expected
    audit["end_expected"] = end_expected

    expected_range = pd.date_range(
        start=start_expected,
        end=end_expected,
        freq=f"{EXPECTED_FREQUENCY_MINUTES}min"
    )

    total_expected = len(expected_range)

    audit["total_expected"] = total_expected

    tolerance = pd.Timedelta(
        seconds=tolerance_seconds
    )

    actual_times = pd.DatetimeIndex(dt_raw)

    # --------------------------------------------------------
    # E. MATCH EXPECTED POINTS TO REAL READINGS
    # --------------------------------------------------------

    missing_timestamps = []
    covered_points = 0

    # This set stores row positions that satisfy at least one
    # expected 15-minute timestamp.
    matched_actual_positions = set()

    # Store how many readings matched each nominal point.
    matches_per_expected = []

    for expected_time in expected_range:

        lower = expected_time - tolerance
        upper = expected_time + tolerance

        left = actual_times.searchsorted(
            lower,
            side="left"
        )

        right = actual_times.searchsorted(
            upper,
            side="right"
        )

        number_matches = right - left

        matches_per_expected.append(number_matches)

        if number_matches == 0:

            missing_timestamps.append(expected_time)

        else:

            covered_points += 1

            for position in range(left, right):
                matched_actual_positions.add(position)

    total_missing = len(missing_timestamps)

    audit["expected_points_covered"] = covered_points
    audit["total_missing"] = total_missing

    if total_expected > 0:

        audit["missing_percentage"] = (
            total_missing / total_expected
        ) * 100

    # --------------------------------------------------------
    # F. OUTSIDE-TOLERANCE RECORDS
    # --------------------------------------------------------

    audit["records_outside_tolerance"] = (
        len(actual_times) - len(matched_actual_positions)
    )

    # --------------------------------------------------------
    # G. POSSIBLE TEMPORAL DUPLICATES
    # --------------------------------------------------------

    # If more than one real reading occurs within the same
    # nominal timestamp window, the extra readings are flagged
    # as possible duplicates.

    audit["possible_duplicate_records"] = sum(
        max(0, n - 1)
        for n in matches_per_expected
    )

    # --------------------------------------------------------
    # H. SUMMARY
    # --------------------------------------------------------

    print("\nSUMMARY OF EXAMINED PERIOD:")

    print(
        "   - Series start: "
        f"{start_expected.strftime('%d/%m/%Y %H:%M:%S')}"
    )

    print(
        "   - Series end:   "
        f"{end_expected.strftime('%d/%m/%Y %H:%M:%S')}"
    )

    print(
        f"   - Rows in Excel: {len(df)}"
    )

    print(
        f"   - Rows with valid UTC timestamp: "
        f"{audit['valid_timestamp_rows']}"
    )

    print(
        f"   - Rows with invalid UTC timestamp: "
        f"{audit['invalid_timestamp_rows']}"
    )

    print(
        f"   - Expected 15-minute points: "
        f"{total_expected}"
    )

    print(
        f"   - Expected points covered "
        f"(+/- {tolerance_seconds}s): "
        f"{covered_points}"
    )

    print(
        f"   - Missing expected points: "
        f"{total_missing} "
        f"({audit['missing_percentage']:.2f}%)"
    )

    print(
        f"   - Records outside tolerance: "
        f"{audit['records_outside_tolerance']}"
    )

    print(
        f"   - Possible duplicate records: "
        f"{audit['possible_duplicate_records']}"
    )

    # --------------------------------------------------------
    # I. GAP ANALYSIS
    # --------------------------------------------------------

    if total_missing > 0:

        print(
            f"\nGAP DETAILS "
            f"(Tolerance: +/- {tolerance_seconds}s):"
        )

        missing_series = pd.Series(
            missing_timestamps,
            dtype="datetime64[ns]"
        )

        gap_groups = (
            missing_series.diff()
            != pd.Timedelta(
                minutes=EXPECTED_FREQUENCY_MINUTES
            )
        ).cumsum()

        for _, group in missing_series.groupby(gap_groups):

            first_missing = group.iloc[0]
            last_missing = group.iloc[-1]
            record_count = len(group)

            is_start_edge = (
                first_missing == start_expected
            )

            is_end_edge = (
                last_missing == end_expected
            )

            if is_start_edge:

                gap_start = start_expected

            else:

                gap_start = (
                    first_missing
                    - pd.Timedelta(
                        minutes=EXPECTED_FREQUENCY_MINUTES
                    )
                )

            if is_end_edge:

                gap_end = end_expected

            else:

                gap_end = (
                    last_missing
                    + pd.Timedelta(
                        minutes=EXPECTED_FREQUENCY_MINUTES
                    )
                )

            # Missing-data duration itself.
            missing_duration_minutes = (
                record_count * EXPECTED_FREQUENCY_MINUTES
            )

            duration_string = format_duration(
                missing_duration_minutes
            )

            gap_info = {
                "first_missing": first_missing,
                "last_missing": last_missing,
                "gap_start": gap_start,
                "gap_end": gap_end,
                "missing_records": record_count,
                "missing_duration_minutes":
                    missing_duration_minutes,
                "duration": duration_string,
            }

            audit["gaps"].append(gap_info)

            print(
                f"   -> GAP: "
                f"{first_missing.strftime('%d/%m/%Y %H:%M')} "
                f"to "
                f"{last_missing.strftime('%d/%m/%Y %H:%M')} "
                f"| Missing duration: {duration_string} "
                f"| Missing records: {record_count}"
            )

    else:

        print(
            "Perfect coverage! "
            "No 15-minute gaps found."
        )

    print("-----------------------------------------------------\n")

    return audit


# ============================================================
# PDF AUXILIARY FUNCTIONS
# ============================================================

def add_page_number(canvas, doc):
    """Adds a page number and footer to every PDF page."""

    canvas.saveState()

    width, _ = A4

    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.HexColor("#666666"))

    canvas.drawString(
        1.5 * cm,
        1.0 * cm,
        "Meteorological Data Processing and Validation Report"
    )

    canvas.drawRightString(
        width - 1.5 * cm,
        1.0 * cm,
        f"Page {doc.page}"
    )

    canvas.restoreState()


def pdf_safe(value):
    """
    Converts text to a safer representation for ReportLab
    Paragraphs.
    """

    if value is None:
        return ""

    text = str(value)

    text = text.replace("&", "&amp;")
    text = text.replace("<", "&lt;")
    text = text.replace(">", "&gt;")

    return text


# ============================================================
# PDF GENERATION
# ============================================================

def generate_pdf_report(
    pdf_path,
    input_folder,
    output_folder,
    comma_results,
    sensor_results,
    audit,
    tolerance_seconds
):
    """
    Generates a technical PDF containing all processing and
    validation results.
    """

    print("\nGenerating PDF validation report...")

    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=A4,
        rightMargin=1.6 * cm,
        leftMargin=1.6 * cm,
        topMargin=1.6 * cm,
        bottomMargin=1.8 * cm,
        title="Meteorological Data Processing and Validation Report",
        author="Meteorological Data Processing Script",
    )

    styles = getSampleStyleSheet()

    styles.add(
        ParagraphStyle(
            name="ReportTitle",
            parent=styles["Title"],
            fontName="Helvetica-Bold",
            fontSize=20,
            leading=24,
            textColor=colors.HexColor("#17365D"),
            alignment=TA_CENTER,
            spaceAfter=14,
        )
    )

    styles.add(
        ParagraphStyle(
            name="SectionTitle",
            parent=styles["Heading2"],
            fontName="Helvetica-Bold",
            fontSize=13,
            leading=16,
            textColor=colors.HexColor("#17365D"),
            spaceBefore=12,
            spaceAfter=8,
        )
    )

    styles.add(
        ParagraphStyle(
            name="SmallText",
            parent=styles["BodyText"],
            fontSize=8,
            leading=10,
        )
    )

    styles.add(
        ParagraphStyle(
            name="StatusOK",
            parent=styles["BodyText"],
            fontName="Helvetica-Bold",
            fontSize=11,
            textColor=colors.HexColor("#218838"),
            spaceAfter=6,
        )
    )

    styles.add(
        ParagraphStyle(
            name="StatusWarning",
            parent=styles["BodyText"],
            fontName="Helvetica-Bold",
            fontSize=11,
            textColor=colors.HexColor("#C65911"),
            spaceAfter=6,
        )
    )

    elements = []

    # --------------------------------------------------------
    # TITLE
    # --------------------------------------------------------

    elements.append(
        Spacer(1, 0.5 * cm)
    )

    elements.append(
        Paragraph(
            "METEOROLOGICAL DATA<br/>"
            "PROCESSING AND VALIDATION REPORT",
            styles["ReportTitle"]
        )
    )

    elements.append(
        Spacer(1, 0.4 * cm)
    )

    metadata = [
    [
        "Report generated",
        datetime.now().strftime(
            "%d/%m/%Y %H:%M:%S"
        )
    ],
    [
        "Expected period start",
        audit["start_expected"].strftime(
            "%d/%m/%Y %H:%M:%S"
        ) if audit["start_expected"] else "N/A"
    ],
    [
        "Expected period end",
        audit["end_expected"].strftime(
            "%d/%m/%Y %H:%M:%S"
        ) if audit["end_expected"] else "N/A"
    ],
    [
        "Expected sampling interval",
        f"{EXPECTED_FREQUENCY_MINUTES} minutes"
    ],
    [
        "Timestamp tolerance",
        f"+/- {tolerance_seconds} seconds"
    ],
]
    metadata_table = Table(
        metadata,
        colWidths=[5.0 * cm, 11.0 * cm]
    )

    metadata_table.setStyle(
        TableStyle([
            (
                "BACKGROUND",
                (0, 0),
                (0, -1),
                colors.HexColor("#D9EAF7")
            ),
            (
                "FONTNAME",
                (0, 0),
                (0, -1),
                "Helvetica-Bold"
            ),
            (
                "VALIGN",
                (0, 0),
                (-1, -1),
                "MIDDLE"
            ),
            (
                "GRID",
                (0, 0),
                (-1, -1),
                0.4,
                colors.HexColor("#A6A6A6")
            ),
            (
                "LEFTPADDING",
                (0, 0),
                (-1, -1),
                7
            ),
            (
                "RIGHTPADDING",
                (0, 0),
                (-1, -1),
                7
            ),
            (
                "TOPPADDING",
                (0, 0),
                (-1, -1),
                6
            ),
            (
                "BOTTOMPADDING",
                (0, 0),
                (-1, -1),
                6
            ),
        ])
    )

    elements.append(metadata_table)

    elements.append(Spacer(1, 0.5 * cm))

    # --------------------------------------------------------
    # DETERMINE FINAL STATUS
    # --------------------------------------------------------

    issues = []

    if comma_results["fewer"]:
        issues.append(
            f"{len(comma_results['fewer'])} TXT file(s) "
            "with fewer commas than expected"
        )

    if comma_results["more"]:
        issues.append(
            f"{len(comma_results['more'])} TXT file(s) "
            "with more commas than expected"
        )

    if sensor_results["total_errors"] > 0:
        issues.append(
            f"{sensor_results['total_errors']} "
            "sensor failure flag(s)"
        )

    if not audit["column_structure_correct"]:
        issues.append("spreadsheet column mismatch")

    if audit["empty_columns"]:
        issues.append(
            f"{len(audit['empty_columns'])} "
            "completely empty column(s)"
        )

    if audit["total_missing"] > 0:
        issues.append(
            f"{audit['total_missing']} "
            "missing expected reading(s)"
        )

    if audit["invalid_timestamp_rows"] > 0:
        issues.append(
            f"{audit['invalid_timestamp_rows']} "
            "invalid timestamp(s)"
        )

    if audit["records_outside_tolerance"] > 0:
        issues.append(
            f"{audit['records_outside_tolerance']} "
            "record(s) outside timestamp tolerance"
        )

    if audit["possible_duplicate_records"] > 0:
        issues.append(
            f"{audit['possible_duplicate_records']} "
            "possible duplicate temporal record(s)"
        )

    elements.append(
        Paragraph(
            "OVERALL VALIDATION STATUS",
            styles["SectionTitle"]
        )
    )

    if not issues:

        elements.append(
            Paragraph(
                "PASS - No anomalies were detected by the "
                "automated validation procedures.",
                styles["StatusOK"]
            )
        )

    else:

        elements.append(
            Paragraph(
                "ATTENTION REQUIRED - The data were processed, "
                "but one or more validation issues were detected.",
                styles["StatusWarning"]
            )
        )

        for issue in issues:

            elements.append(
                Paragraph(
                    f"- {pdf_safe(issue)}",
                    styles["BodyText"]
                )
            )

    # --------------------------------------------------------
    # 1. PROCESSING SUMMARY
    # --------------------------------------------------------

    elements.append(
        Paragraph(
            "1. Processing Summary",
            styles["SectionTitle"]
        )
    )

    summary_data = [
        ["Metric", "Result"],
        [
            "TXT files examined",
            str(comma_results["total_files"])
        ],
        [
            "Rows written to Excel",
            str(audit["total_excel_rows"])
        ],
        [
            "Valid UTC timestamps",
            str(audit["valid_timestamp_rows"])
        ],
        [
            "Invalid UTC timestamps",
            str(audit["invalid_timestamp_rows"])
        ],
    ]

    summary_table = Table(
        summary_data,
        colWidths=[9.5 * cm, 6.5 * cm],
        repeatRows=1
    )

    summary_table.setStyle(
        standard_table_style()
    )

    elements.append(summary_table)

    # --------------------------------------------------------
    # 2. TXT STRUCTURE
    # --------------------------------------------------------

    elements.append(
        Paragraph(
            "2. TXT File Structure",
            styles["SectionTitle"]
        )
    )

    comma_summary = [
        ["Condition", "Files"],
        [
            f"Exactly {EXPECTED_COMMA_COUNT} commas",
            str(len(comma_results["correct"]))
        ],
        [
            f"Fewer than {EXPECTED_COMMA_COUNT}",
            str(len(comma_results["fewer"]))
        ],
        [
            f"More than {EXPECTED_COMMA_COUNT}",
            str(len(comma_results["more"]))
        ],
    ]

    comma_table = Table(
        comma_summary,
        colWidths=[11 * cm, 5 * cm],
        repeatRows=1
    )

    comma_table.setStyle(
        standard_table_style()
    )

    elements.append(comma_table)

    abnormal_comma_files = (
        comma_results["fewer"]
        + comma_results["more"]
    )

    if abnormal_comma_files:

        elements.append(Spacer(1, 0.3 * cm))

        data = [["File", "Comma count"]]

        for item in abnormal_comma_files:

            data.append([
                Paragraph(
                    pdf_safe(item["file"]),
                    styles["SmallText"]
                ),
                str(item["count"])
            ])

        table = Table(
            data,
            colWidths=[12.5 * cm, 3.5 * cm],
            repeatRows=1
        )

        table.setStyle(
            standard_table_style()
        )

        elements.append(table)

    # --------------------------------------------------------
    # 3. SENSOR FAILURE FLAGS
    # --------------------------------------------------------

    elements.append(
        Paragraph(
            "3. Sensor Failure Flags",
            styles["SectionTitle"]
        )
    )

    if sensor_results["total_errors"] == 0:

        elements.append(
            Paragraph(
                "No sensor failure flags beginning with "
                "'//' were detected.",
                styles["StatusOK"]
            )
        )

    else:

        elements.append(
            Paragraph(
                f"{sensor_results['total_errors']} sensor "
                "failure flag(s) were detected.",
                styles["StatusWarning"]
            )
        )

        sensor_data = [
            ["File", "Column", "Value"]
        ]

        for error in sensor_results["errors"]:

            sensor_data.append([
                Paragraph(
                    pdf_safe(error["file"]),
                    styles["SmallText"]
                ),
                str(error["column"]),
                Paragraph(
                    pdf_safe(error["value"]),
                    styles["SmallText"]
                ),
            ])

        sensor_table = Table(
            sensor_data,
            colWidths=[
                10.5 * cm,
                2.0 * cm,
                3.5 * cm
            ],
            repeatRows=1
        )

        sensor_table.setStyle(
            standard_table_style()
        )

        elements.append(sensor_table)

    # --------------------------------------------------------
    # 4. SPREADSHEET VALIDATION
    # --------------------------------------------------------

    elements.append(
        Paragraph(
            "4. Spreadsheet Validation",
            styles["SectionTitle"]
        )
    )

    spreadsheet_data = [
        ["Validation", "Result"],
        [
            "Column structure",
            (
                "CORRECT"
                if audit["column_structure_correct"]
                else "MISMATCH"
            )
        ],
        [
            "Completely empty columns",
            str(len(audit["empty_columns"]))
        ],
        [
            "Missing columns",
            (
                ", ".join(audit["missing_columns"])
                if audit["missing_columns"]
                else "None"
            )
        ],
        [
            "Unexpected columns",
            (
                ", ".join(audit["unexpected_columns"])
                if audit["unexpected_columns"]
                else "None"
            )
        ],
    ]

    converted = []

    for row_number, row in enumerate(spreadsheet_data):

        if row_number == 0:
            converted.append(row)

        else:
            converted.append([
                row[0],
                Paragraph(
                    pdf_safe(row[1]),
                    styles["SmallText"]
                )
            ])

    spreadsheet_table = Table(
        converted,
        colWidths=[6 * cm, 10 * cm],
        repeatRows=1
    )

    spreadsheet_table.setStyle(
        standard_table_style()
    )

    elements.append(spreadsheet_table)

    if audit["empty_columns"]:

        elements.append(Spacer(1, 0.25 * cm))

        elements.append(
            Paragraph(
                "<b>Completely empty columns:</b> "
                + pdf_safe(
                    ", ".join(audit["empty_columns"])
                ),
                styles["SmallText"]
            )
        )

    # --------------------------------------------------------
    # 5. TEMPORAL COVERAGE
    # --------------------------------------------------------

    elements.append(
        Paragraph(
            "5. Temporal Coverage",
            styles["SectionTitle"]
        )
    )

    start_text = (
        audit["start_expected"].strftime(
            "%d/%m/%Y %H:%M:%S"
        )
        if audit["start_expected"] is not None
        else "N/A"
    )

    end_text = (
        audit["end_expected"].strftime(
            "%d/%m/%Y %H:%M:%S"
        )
        if audit["end_expected"] is not None
        else "N/A"
    )

    temporal_data = [
        ["Metric", "Result"],
        ["Expected series start", start_text],
        ["Expected series end", end_text],
        [
            "Expected 15-minute points",
            str(audit["total_expected"])
        ],
        [
            "Expected points covered",
            str(audit["expected_points_covered"])
        ],
        [
            "Missing expected points",
            str(audit["total_missing"])
        ],
        [
            "Missing percentage",
            f"{audit['missing_percentage']:.2f}%"
        ],
        [
            "Records outside tolerance",
            str(audit["records_outside_tolerance"])
        ],
        [
            "Possible temporal duplicates",
            str(audit["possible_duplicate_records"])
        ],
    ]

    temporal_table = Table(
        temporal_data,
        colWidths=[10 * cm, 6 * cm],
        repeatRows=1
    )

    temporal_table.setStyle(
        standard_table_style()
    )

    elements.append(temporal_table)

    # --------------------------------------------------------
    # 6. GAP ANALYSIS
    # --------------------------------------------------------

    elements.append(
        Paragraph(
            "6. Gap Analysis",
            styles["SectionTitle"]
        )
    )

    if not audit["gaps"]:

        elements.append(
            Paragraph(
                "No missing 15-minute points were detected "
                f"within the +/- {tolerance_seconds}-second "
                "tolerance criterion.",
                styles["StatusOK"]
            )
        )

    else:

        elements.append(
            Paragraph(
                f"Total gap groups detected: "
                f"<b>{len(audit['gaps'])}</b>",
                styles["BodyText"]
            )
        )

        elements.append(
            Spacer(1, 0.2 * cm)
        )

        gap_data = [
            [
                "First missing",
                "Last missing",
                "Missing records",
                "Missing duration",
            ]
        ]

        for gap in audit["gaps"]:

            gap_data.append([
                gap["first_missing"].strftime(
                    "%d/%m/%Y %H:%M"
                ),
                gap["last_missing"].strftime(
                    "%d/%m/%Y %H:%M"
                ),
                str(gap["missing_records"]),
                gap["duration"],
            ])

        gap_table = Table(
            gap_data,
            colWidths=[
                5.0 * cm,
                5.0 * cm,
                2.8 * cm,
                3.2 * cm,
            ],
            repeatRows=1
        )

        gap_table.setStyle(
            standard_table_style(font_size=7.5)
        )

        elements.append(gap_table)

    # --------------------------------------------------------
    # 7. FINAL NOTES
    # --------------------------------------------------------

    elements.append(
        Paragraph(
            "7. Validation Notes",
            styles["SectionTitle"]
        )
    )

    notes = [
        (
            "The expected temporal sequence is based on a "
            f"{EXPECTED_FREQUENCY_MINUTES}-minute sampling "
            "interval."
        ),
        (
            "A reading is considered to satisfy an expected "
            f"timestamp when it occurs within +/- "
            f"{tolerance_seconds} seconds of the nominal time."
        ),
        (
            "A 'possible duplicate' means that more than one "
            "reading fell inside the same nominal timestamp "
            "tolerance window. It should be reviewed before "
            "being treated as a confirmed duplicate."
        ),
        (
            "Records outside tolerance are valid timestamped "
            "rows that did not match any expected nominal "
            "15-minute timestamp within the configured "
            "tolerance."
        ),
        (
            "This report describes automated structural and "
            "temporal validation. It does not by itself confirm "
            "the physical plausibility or calibration accuracy "
            "of individual meteorological measurements."
        ),
    ]

    for note in notes:

        elements.append(
            Paragraph(
                f"- {pdf_safe(note)}",
                styles["BodyText"]
            )
        )

        elements.append(
            Spacer(1, 0.08 * cm)
        )

    # --------------------------------------------------------
    # BUILD PDF
    # --------------------------------------------------------

    doc.build(
        elements,
        onFirstPage=add_page_number,
        onLaterPages=add_page_number
    )

    print(
        f"PDF report generated successfully:\n"
        f"-> {pdf_path}"
    )


# ============================================================
# STANDARD PDF TABLE STYLE
# ============================================================

def standard_table_style(font_size=8.5):
    """Returns a reusable professional table style."""

    return TableStyle([
        (
            "BACKGROUND",
            (0, 0),
            (-1, 0),
            colors.HexColor("#17365D")
        ),
        (
            "TEXTCOLOR",
            (0, 0),
            (-1, 0),
            colors.white
        ),
        (
            "FONTNAME",
            (0, 0),
            (-1, 0),
            "Helvetica-Bold"
        ),
        (
            "FONTNAME",
            (0, 1),
            (-1, -1),
            "Helvetica"
        ),
        (
            "FONTSIZE",
            (0, 0),
            (-1, -1),
            font_size
        ),
        (
            "VALIGN",
            (0, 0),
            (-1, -1),
            "MIDDLE"
        ),
        (
            "GRID",
            (0, 0),
            (-1, -1),
            0.35,
            colors.HexColor("#BFBFBF")
        ),
        (
            "ROWBACKGROUNDS",
            (0, 1),
            (-1, -1),
            [
                colors.white,
                colors.HexColor("#F5F8FA")
            ]
        ),
        (
            "LEFTPADDING",
            (0, 0),
            (-1, -1),
            6
        ),
        (
            "RIGHTPADDING",
            (0, 0),
            (-1, -1),
            6
        ),
        (
            "TOPPADDING",
            (0, 0),
            (-1, -1),
            5
        ),
        (
            "BOTTOMPADDING",
            (0, 0),
            (-1, -1),
            5
        ),
    ])


# ============================================================
# MAIN PROCESSING
# ============================================================

def process_weather_files():

    input_folder, output_folder = select_folders()

    if not input_folder or not output_folder:
        return

    files = glob.glob(
        os.path.join(input_folder, "*.txt")
    )

    # Keep processing deterministic
    files = sorted(files)

    if not files:
        print("No .txt files found in the input folder.")
        return

    print(
        f"\n{len(files)} TXT file(s) found."
    )

    # --------------------------------------------------------
    # PRELIMINARY TXT VALIDATION
    # --------------------------------------------------------

    comma_results = verify_comma_count(files)

    sensor_results = check_sensor_errors(files)

    # --------------------------------------------------------
    # FINAL EXCEL COLUMNS
    # --------------------------------------------------------

    final_columns = [
        "Place",
        "freq",
        "UTC",
        "UTC-3",
        "Int temp",
        "Inst press",
        "Avg press",
        "Max press",
        "Min press",
        "Inst temp",
        "Avg temp",
        "Max temp",
        "Min temp",
        "Inst RH",
        "Avg RH",
        "Max RH",
        "Min RH",
        "Inst Solar Rad LPPYRA02",
        "Avg Solar Rad LPPYRA02",
        "Max Solar Rad LPPYRA02",
        "Min Solar Rad LPPYRA02",
        "Inst Solar Rad LPNET14",
        "Avg Solar Rad LPNET14",
        "Max Solar Rad LPNET14",
        "Min Solar Rad LPNET14",
        "Inst Refl Solar Rad",
        "Radiação solar refletida med",
        "Avg Refl Solar Rad",
        "Min Refl Solar Rad",
        "Inst IR Rad",
        "Avg IR Rad",
        "Max IR Rad",
        "Min IR Rad",
        "Inst Surf Rad",
        "Avg Surf Rad",
        "Max Surf Rad",
        "Min Surf Rad",
        "Inst Net Solar Rad",
        "Avg Net Solar Rad",
        "Max Net Solar Rad.",
        "Min Net Solar Rad.",
        "Inst LPNET14 NTC Temp",
        "Avg LPNET14 NTC Temp",
        "Max. LPNET14 NTC Temp",
        "Min LPNET14 NTC Temp",
        "Avg Wind Dir",
        "Max Wind Dir",
        "Min Wind Dir",
        "Avg Wind Spd",
        "Max Wind Spd",
        "Min Wind Spd",
        "Inst Soil Temp",
        "Avg Soil Temp",
        "Max Soil Temp",
        "Min Soil Temp",
        "Inst Soil Moist",
        "Avg Soil Moist",
        "Max Soil Moist",
        "Min Soil Moist",
        "Precipitation",
    ]

    spreadsheet_rows = []

    # --------------------------------------------------------
    # READ AND PROCESS TXT FILES
    # --------------------------------------------------------

    print("\nProcessing TXT files...")

    for file_path in files:

        with open(
            file_path,
            "r",
            encoding="utf-8",
            errors="ignore"
        ) as f:

            full_content = (
                f.read()
                .replace("\n", "")
                .replace("\r", "")
            )

        parts = [
            p.strip()
            for p in full_content.split(",")
        ]

        if len(parts) < 4:

            print(
                f"Skipping file with insufficient fields: "
                f"{os.path.basename(file_path)}"
            )

            continue

        place = parts[0]
        freq = parts[1]
        original_date = parts[2]
        original_time = parts[3]

        # ----------------------------------------------------
        # UTC DATE/TIME
        # ----------------------------------------------------

        utc_combined = (
            f"{original_date} {original_time}"
        )

        try:

            dt_utc = pd.to_datetime(
                utc_combined,
                errors="coerce"
            )

            if pd.notnull(dt_utc):

                # Original TXT timestamp is treated as UTC.
                # UTC-3 is calculated by subtracting three hours.
                dt_utc_3 = (
                    dt_utc
                    - pd.Timedelta(hours=3)
                )

                utc_combined_str = (
                    dt_utc.strftime(
                        "%d/%m/%Y %H:%M:%S"
                    )
                )

                utc3_combined_str = (
                    dt_utc_3.strftime(
                        "%d/%m/%Y %H:%M:%S"
                    )
                )

            else:

                utc_combined_str = ""
                utc3_combined_str = ""

        except Exception:

            utc_combined_str = ""
            utc3_combined_str = ""

        remaining_data = parts[4:]

        processed_line = [
            place,
            freq,
            utc_combined_str,
            utc3_combined_str,
        ] + remaining_data

        # ----------------------------------------------------
        # REPLACE FAILURE FLAGS / BLANKS
        # ----------------------------------------------------

        processed_line = [
            None
            if (
                str(item).startswith("//")
                or item == ""
            )
            else item
            for item in processed_line
        ]

        # ----------------------------------------------------
        # NORMALIZE NUMBER OF COLUMNS
        # ----------------------------------------------------

        if len(processed_line) < len(final_columns):

            processed_line += (
                [None]
                * (
                    len(final_columns)
                    - len(processed_line)
                )
            )

        else:

            processed_line = (
                processed_line[
                    :len(final_columns)
                ]
            )

        spreadsheet_rows.append(
            processed_line
        )

    # --------------------------------------------------------
    # CHECK EXTRACTION RESULT
    # --------------------------------------------------------

    if not spreadsheet_rows:

        print("No data could be extracted.")
        return

    # --------------------------------------------------------
    # CREATE DATAFRAME
    # --------------------------------------------------------

    df_consolidated = pd.DataFrame(
        spreadsheet_rows,
        columns=final_columns
    )

    ignored_columns = [
        "Place",
        "freq",
        "UTC",
        "UTC-3",
    ]

    for col in df_consolidated.columns:

        if col not in ignored_columns:

            df_consolidated[col] = (
                pd.to_numeric(
                    df_consolidated[col],
                    errors="coerce"
                )
            )

    # --------------------------------------------------------
    # SAVE EXCEL
    # --------------------------------------------------------

    save_path = os.path.join(
        output_folder,
        EXCEL_FILENAME
    )

    print("\nSaving final Excel file...")

    with pd.ExcelWriter(
        save_path,
        engine="openpyxl"
    ) as writer:

        df_consolidated.to_excel(
            writer,
            sheet_name="Meteorological Data",
            index=False
        )

        worksheet = writer.sheets[
            "Meteorological Data"
        ]

        for col in worksheet.columns:

            max_len = max(
                len(str(cell.value or ""))
                for cell in col
            )

            col_letter = (
                col[0].column_letter
            )

            worksheet.column_dimensions[
                col_letter
            ].width = max(
                max_len + 3,
                11
            )

    print(
        "\nCompleted successfully! "
        "Spreadsheet generated at:"
    )

    print(
        f"-> {save_path}"
    )

    # --------------------------------------------------------
    # AUDIT GENERATED EXCEL
    # --------------------------------------------------------

    audit = audit_generated_spreadsheet(
        save_path,
        final_columns,
        tolerance_seconds=DEFAULT_TOLERANCE_SECONDS
    )

    # --------------------------------------------------------
    # GENERATE PDF REPORT
    # --------------------------------------------------------

    pdf_path = os.path.join(
        output_folder,
        PDF_FILENAME
    )

    generate_pdf_report(
        pdf_path=pdf_path,
        input_folder=input_folder,
        output_folder=output_folder,
        comma_results=comma_results,
        sensor_results=sensor_results,
        audit=audit,
        tolerance_seconds=DEFAULT_TOLERANCE_SECONDS
    )

    # --------------------------------------------------------
    # FINAL OUTPUT
    # --------------------------------------------------------

    print("\n" + "=" * 60)
    print("PROCESS COMPLETED")
    print("=" * 60)

    print(
        f"\nExcel spreadsheet:\n"
        f"-> {save_path}"
    )

    print(
        f"\nPDF validation report:\n"
        f"-> {pdf_path}"
    )

    print("\nFinished.")


# ============================================================
# EXECUTION
# ============================================================

if __name__ == "__main__":
    process_weather_files()