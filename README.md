# Attendance Gap Detector

A Python script that reads student attendance data from a CSV or Excel file, flags students below a configurable attendance threshold, and generates a colour-coded Excel report with personalised warning messages.

## Features

- Accepts CSV or Excel (`.xlsx`) input files
- Calculates attendance percentage for each student
- Flags students below the configured threshold (default: 75%)
- Computes how many additional classes each at-risk student must attend to meet the threshold
- Generates severity-tiered warning messages (Critical / High Risk / Warning)
- Outputs a formatted Excel report with two sheets:
  - **All Students** — complete list with colour-coded rows
  - **At-Risk Students** — filtered view of students below the threshold
- Prints a console summary after each run

## Requirements

- Python 3.7+
- pandas
- openpyxl

Install dependencies:

```bash
pip install pandas openpyxl
```

## Input File Format

The input file must contain these exact column names:

| Column              | Description                          |
|---------------------|--------------------------------------|
| Student Name        | Full name of the student             |
| Roll Number         | Unique student identifier            |
| Total Classes Held  | Total number of classes conducted    |
| Classes Attended    | Number of classes the student attended |

A sample `students.csv` is included in the project.

## Usage

```bash
python attendance_gap_detector.py
```

The script reads `students.csv` from the same directory and writes `attendance_report.xlsx`.

## Configuration

Open `attendance_gap_detector.py` and edit the constants at the top:

```python
INPUT_FILE  = "students.csv"          # Path to your input file (.csv or .xlsx)
OUTPUT_FILE = "attendance_report.xlsx" # Path for the generated report
THRESHOLD   = 75.0                     # Minimum attendance percentage required
```

## Output

`attendance_report.xlsx` contains:

- A title banner showing the threshold and sheet name
- Colour-coded rows — green for students in good standing, red for at-risk students
- An **Attendance %** column with colour-coded values (red below 40%, orange below threshold, green otherwise)
- A **Deficit Days** column showing how many extra classes are needed
- A **Warning Message** column with a personalised, severity-based message for each at-risk student
- A summary footer with total, at-risk, and safe student counts

### Warning Severity Levels

| Attendance % | Severity    |
|--------------|-------------|
| Below 40%    | CRITICAL    |
| 40% – 59%    | HIGH RISK   |
| 60% – threshold | WARNING  |

## Project Structure

```
Sait Project/
├── attendance_gap_detector.py   # Main script
├── students.csv                 # Sample input data
└── attendance_report.xlsx       # Generated output (created on first run)
```
