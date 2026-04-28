"""
============================================================
  ATTENDANCE GAP DETECTOR
  Automatically flags students with low attendance
  and generates a formatted Excel warning report.
============================================================

HOW TO USE:
  python attendance_gap_detector.py

REQUIREMENTS:
  pip install pandas openpyxl

INPUT FILE:
  - CSV or Excel (.xlsx) file
  - Required columns:
      Student Name | Roll Number | Total Classes Held | Classes Attended

OUTPUT:
  - attendance_report.xlsx  — formatted Excel report with warnings
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
import os
import math


# ─────────────────────────────────────────────
#  CONFIGURATION  (change these freely)
# ─────────────────────────────────────────────
INPUT_FILE   = "students.csv"        # CSV or .xlsx
OUTPUT_FILE  = "attendance_report.xlsx"
THRESHOLD    = 75.0                  # Attendance % cutoff


# ─────────────────────────────────────────────
#  STEP 1 – LOAD THE INPUT FILE
# ─────────────────────────────────────────────
def load_file(filepath: str) -> pd.DataFrame:
    """
    Read a CSV or Excel file into a pandas DataFrame.
    Raises a clear error if the file is missing or has wrong columns.
    """
    if not os.path.exists(filepath):
        raise FileNotFoundError(
            f"❌  Input file '{filepath}' not found.\n"
            f"    Place it in the same folder as this script."
        )

    ext = os.path.splitext(filepath)[1].lower()

    if ext == ".csv":
        df = pd.read_csv(filepath)
    elif ext in (".xlsx", ".xls"):
        df = pd.read_excel(filepath)
    else:
        raise ValueError(
            f"❌  Unsupported file type '{ext}'. Use .csv or .xlsx"
        )

    # Normalise column names: strip spaces, fix capitalisation
    df.columns = df.columns.str.strip()

    required_cols = [
        "Student Name",
        "Roll Number",
        "Total Classes Held",
        "Classes Attended",
    ]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(
            f"❌  Missing columns in your file: {missing}\n"
            f"    Found columns: {list(df.columns)}"
        )

    print(f"✅  Loaded '{filepath}'  →  {len(df)} student records found.")
    return df


# ─────────────────────────────────────────────
#  STEP 2 – CALCULATE ATTENDANCE & DEFICIT
# ─────────────────────────────────────────────
def calculate_attendance(df: pd.DataFrame, threshold: float) -> pd.DataFrame:
    """
    Add computed columns:
      - Attendance %
      - Below Threshold flag
      - Deficit Days  (classes needed to reach threshold)
    """
    df = df.copy()

    # Guard against divide-by-zero
    df["Total Classes Held"] = pd.to_numeric(
        df["Total Classes Held"], errors="coerce"
    ).fillna(0)
    df["Classes Attended"] = pd.to_numeric(
        df["Classes Attended"], errors="coerce"
    ).fillna(0)

    # Core formula: attendance percentage
    df["Attendance %"] = df.apply(
        lambda row: round((row["Classes Attended"] / row["Total Classes Held"]) * 100, 2)
        if row["Total Classes Held"] > 0
        else 0.0,
        axis=1,
    )

    # Flag who is below threshold
    df["Below Threshold"] = df["Attendance %"] < threshold

    # Deficit = how many MORE classes the student needs to attend
    # to cross the threshold, assuming total classes stay the same.
    # Formula: ceil( (threshold/100 * total - attended) / (1 - threshold/100) )
    def deficit(row):
        if not row["Below Threshold"]:
            return 0
        total     = row["Total Classes Held"]
        attended  = row["Classes Attended"]
        t         = threshold / 100.0
        # Minimum extra classes x such that (attended + x)/(total + x) >= t
        # Solving: attended + x >= t*(total + x)
        #          x*(1-t) >= t*total - attended
        #          x >= (t*total - attended) / (1-t)
        if t >= 1.0:
            return 0   # 100% threshold → impossible to fix, return 0
        raw = (t * total - attended) / (1.0 - t)
        return max(0, math.ceil(raw))

    df["Deficit Days"] = df.apply(deficit, axis=1)

    print(
        f"📊  Attendance calculated. "
        f"{df['Below Threshold'].sum()} student(s) are below {threshold}%."
    )
    return df


# ─────────────────────────────────────────────
#  STEP 3 – GENERATE WARNING MESSAGE  (AI-style)
# ─────────────────────────────────────────────
def generate_warning(name: str, attendance: float, deficit: int, threshold: float) -> str:
    """
    Simulate an AI-generated personalised warning message.
    No real API key needed — this is a smart template function.
    """
    name = str(name).strip()

    # Severity buckets for different tones
    if attendance < 40:
        urgency = "⚠️ CRITICAL"
        tone    = "immediate action is required"
    elif attendance < 60:
        urgency = "🔴 HIGH RISK"
        tone    = "urgent attention is needed"
    else:
        urgency = "🟡 WARNING"
        tone    = "please improve your regularity"

    msg = (
        f"[{urgency}] Dear {name}, your current attendance is {attendance:.1f}%, "
        f"which is below the required {threshold:.0f}%. "
        f"You must attend at least {deficit} more class(es) to meet the minimum. "
        f"Please note that {tone}. Contact your teacher if you need support."
    )
    return msg


# ─────────────────────────────────────────────
#  STEP 4 – BUILD THE EXCEL REPORT
# ─────────────────────────────────────────────
def build_report(df: pd.DataFrame, threshold: float, output_path: str):
    """
    Write a polished, colour-coded Excel report with:
      - Summary sheet  (all students)
      - At-Risk sheet  (only those below threshold)
    """
    wb = Workbook()

    # ── Colour palette ──────────────────────────────────────────
    RED_BG     = "FFCCCC"   # light red  – at-risk rows
    GREEN_BG   = "CCFFCC"   # light green – safe rows
    HEADER_BG  = "1F3864"   # dark navy  – header
    HEADER_FG  = "FFFFFF"   # white text
    TITLE_BG   = "2E75B6"   # medium blue – title bar
    WARN_COL   = "FF0000"   # red text for critical
    OK_COL     = "006400"   # dark green for safe

    thin = Side(style="thin", color="AAAAAA")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def style_header(cell, bg=HEADER_BG, fg=HEADER_FG, size=11):
        cell.font      = Font(bold=True, color=fg, name="Arial", size=size)
        cell.fill      = PatternFill("solid", start_color=bg)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = border

    def style_cell(cell, bold=False, color="000000", bg=None, wrap=False):
        cell.font      = Font(bold=bold, color=color, name="Arial", size=10)
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=wrap)
        cell.border    = border
        if bg:
            cell.fill  = PatternFill("solid", start_color=bg)

    # ── Helper: write a sheet ────────────────────────────────────
    def write_sheet(ws, rows_df, sheet_title):
        ws.title = sheet_title

        # Title banner (merged across all columns)
        col_count = 6
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=col_count)
        title_cell = ws.cell(row=1, column=1,
            value=f"📋  Attendance Report — Threshold: {threshold:.0f}%  |  {sheet_title}")
        title_cell.font      = Font(bold=True, color="FFFFFF", name="Arial", size=13)
        title_cell.fill      = PatternFill("solid", start_color=TITLE_BG)
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        # Column headers
        headers = [
            "Student Name", "Roll Number",
            "Attendance %", "Deficit Days",
            "Status", "Warning Message"
        ]
        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=2, column=col_idx, value=header)
            style_header(cell)
        ws.row_dimensions[2].height = 22

        # Data rows
        for row_idx, (_, student) in enumerate(rows_df.iterrows(), start=3):
            at_risk  = student["Below Threshold"]
            row_bg   = RED_BG if at_risk else GREEN_BG
            att_pct  = student["Attendance %"]
            deficit  = int(student["Deficit Days"])
            status   = "⚠️ At Risk" if at_risk else "✅ Safe"
            warn_msg = (
                generate_warning(
                    student["Student Name"], att_pct, deficit, threshold
                )
                if at_risk else "Good standing. Keep it up!"
            )

            row_data = [
                student["Student Name"],
                str(student["Roll Number"]),
                att_pct,
                deficit,
                status,
                warn_msg,
            ]

            for col_idx, value in enumerate(row_data, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                is_warn_col = (col_idx == 6)  # Warning message wraps
                style_cell(cell, bg=row_bg, wrap=is_warn_col)

                # Colour the attendance % cell individually
                if col_idx == 3:
                    if att_pct < 40:
                        cell.font = Font(bold=True, color=WARN_COL, name="Arial", size=10)
                    elif att_pct < threshold:
                        cell.font = Font(bold=True, color="CC5500", name="Arial", size=10)
                    else:
                        cell.font = Font(bold=True, color=OK_COL, name="Arial", size=10)

                    # Format percentage nicely
                    cell.number_format = '0.00"%"'

            ws.row_dimensions[row_idx].height = 55 if at_risk else 18

        # Column widths
        col_widths = [25, 15, 16, 14, 14, 70]
        for i, w in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

        # Freeze panes below header
        ws.freeze_panes = "A3"

        # Summary footer
        footer_row = len(rows_df) + 4
        ws.cell(row=footer_row, column=1,
            value=f"Total Students: {len(rows_df)}   |   "
                  f"At Risk: {rows_df['Below Threshold'].sum()}   |   "
                  f"Safe: {(~rows_df['Below Threshold']).sum()}"
        ).font = Font(bold=True, italic=True, name="Arial", size=10, color="1F3864")

    # ── Sheet 1: All students ────────────────────────────────────
    ws_all = wb.active
    write_sheet(ws_all, df, "All Students")

    # ── Sheet 2: At-risk only ────────────────────────────────────
    at_risk_df = df[df["Below Threshold"]].reset_index(drop=True)
    if not at_risk_df.empty:
        ws_risk = wb.create_sheet("⚠️ At-Risk Students")
        write_sheet(ws_risk, at_risk_df, "⚠️ At-Risk Students")

    wb.save(output_path)
    print(f"✅  Report saved  →  '{output_path}'")


# ─────────────────────────────────────────────
#  MAIN – Tie everything together
# ─────────────────────────────────────────────
def main():
    print("=" * 55)
    print("   ATTENDANCE GAP DETECTOR")
    print(f"   Threshold: {THRESHOLD}%   |   Input: {INPUT_FILE}")
    print("=" * 55)

    try:
        # 1. Load
        df = load_file(INPUT_FILE)

        # 2. Process
        df = calculate_attendance(df, THRESHOLD)

        # 3. Report
        build_report(df, THRESHOLD, OUTPUT_FILE)

        # 4. Console summary
        at_risk = df[df["Below Threshold"]]
        print()
        print("─" * 55)
        print(f"  STUDENTS BELOW {THRESHOLD}% THRESHOLD")
        print("─" * 55)
        if at_risk.empty:
            print("  🎉  All students meet the attendance requirement!")
        else:
            for _, row in at_risk.iterrows():
                print(
                    f"  • {row['Student Name']:<22}  "
                    f"{row['Attendance %']:>6.1f}%  "
                    f"(needs {int(row['Deficit Days'])} more class(es))"
                )
        print("─" * 55)
        print(f"\n🏁  Done! Open '{OUTPUT_FILE}' to view the full report.\n")

    except (FileNotFoundError, ValueError) as e:
        print(f"\n{e}\n")
    except Exception as e:
        print(f"\n❌  Unexpected error: {e}\n")
        raise


if __name__ == "__main__":
    main()
