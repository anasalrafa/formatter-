# Attendance Formatter

A desktop application built with Python and Tkinter to convert raw attendance data into formatted monthly Excel reports.

## Features

- **Load Excel Files**: Import raw attendance data with Employee ID, Name, Department, Date, Time, and Punch State
- **Intelligent Processing**:
  - Converts row-based punch records into column-based daily format
  - Handles same-day check-in/check-out pairs (e.g., `08:20 - 08:33`)
  - Handles next-day punches (e.g., `13:59 - 08:05`)
  - Removes duplicate punches (keeps earliest check-in and latest check-out)
  - Shows single punches when employee forgets to punch
- **Monthly View**: Displays attendance for each day of the month (1-31 columns)
- **Excel Export**: Saves formatted report to a new Excel file

## Requirements

- Python 3.7+
- openpyxl
- pandas
- python-dateutil

## Installation

1. Clone the repository:
```bash
git clone https://github.com/muktanine7/attendance-formatter.git
cd attendance-formatter
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

## Usage

1. Run the application:
```bash
python main.py
```

2. Click "Load Excel File" and select your raw attendance data
3. Preview the formatted data in the application
4. Click "Save Formatted Excel" to export the result

## Input Format

Expected columns in input Excel file:
- Employee ID
- First Name
- Department
- Date (YYYY-MM-DD)
- Time (HH:MM)
- Punch State (Check In / Check Out)

## Output Format

Output Excel file with columns:
- Employee ID
- First Name
- Department
- Day 1-31 (formatted attendance data)

## Author

muktanine7

## License

MIT