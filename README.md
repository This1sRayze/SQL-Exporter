# SQL Exporter

## Overview

SQL Exporter is a Python GUI application for exporting SCADA alarm signals from tagged Excel files to CSV format. It processes multiple area tabs and a central SCADA_SIGNAL sheet to extract, filter, and generate alarm configuration data.

## Features

- **File Selection**: Browse and select tagged Excel files (.xlsx, .xls)
- **Smart Analysis**: View detailed analysis logs showing detected alarms and processing details
- **Flexible Column Matching**: Accommodates various column naming conventions:
  - Data Block (DB, Block)
  - Tag Name (Tag, TagName)
  - Is Alarm (Alarm)
  - Signal Type, UDT Type, Description, Origin
- **Array UDT Support**: Intelligently handles both array and non-array signal types
- **Alarm Filtering**: Automatically identifies and processes rows marked as `Is Alarm = TRUE`
- **Signal Type Mapping**: Preserves Signal Type and UDT Type metadata
- **Configuration Export**: Generates CSV with complete alarm settings and thresholds
- **User-Friendly UI**: Clean interface with real-time logs and workflow guidance

## Installation

### Option 1: Use the Executable (Easiest)

A compiled `.exe` file is available for Windows users who want to run the application without installing Python:

1. Download `SQLExporter.exe`
2. Double-click to run the application

No additional setup required!

### Option 2: Run from Python

#### Prerequisites
- Python 3.7 or higher
- pip (Python package manager)

#### Setup

1. Clone or download this repository
2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

### Prerequisites: Create a Tagged Excel File

**Important**: Before using SQL Exporter, you must first create a tagged Excel file using the **Excel Tag Converter** tool.

The Excel Tag Converter will:
- Take your raw Excel data
- Format it with the required sheets and columns
- Add the SCADA_SIGNAL sheet
- Create area tabs with proper structure

Once you have the tagged file from Excel Tag Converter, proceed with SQL Exporter.

### Prepare Your Excel File

Your tagged Excel workbook (created by Excel Tag Converter) should have:
- **SCADA_SIGNAL sheet**: Contains the signal definitions
- **Area tabs** (any sheet other than SCADA_SIGNAL): Contains alarm definitions with columns:
  - Data Block / DB / Block
  - Tag Name / Tag / TagName
  - Is Alarm / Alarm (TRUE for alarms to export)
  - Optional: Signal Type, UDT Type, Description, Origin

### Running the Application

**If using the .exe file:** Simply double-click `SQLExporter.exe`

**If using Python:**
```bash
python SQLExporter.py
```

### Export Workflow

1. Click **"Select Input Excel"** to choose your tagged Excel file
2. The application analyzes the file and displays results in the log
3. Review the detected alarms and alarm counts
4. Click **"Export to CSV"** to generate the output file
5. Choose the save location and filename
6. The exported file opens automatically in your file explorer

## Workflow Steps (In-App Guidance)

1. Open your tagged Excel file
2. Fill in "Signal Type" in each area tab
3. Mark `Is Alarm = TRUE` for rows to export
4. Load the file → review the analysis log
5. Click "Export to CSV"

## Output CSV Format

The exported CSV file includes:

| Column | Description |
|--------|-------------|
| ID | Sequential alarm identifier |
| Description | Alarm description |
| Status | Current status (default: NORMAL) |
| State | State value (default: 0) |
| Inhibit | Inhibit flag |
| Delay | Delay value |
| HiHiLimit, HiLimit, LoLimit, LoLoLimit | Threshold limits |
| HiHiAlarm, HiAlarm, LoAlarm, LoLoAlarm | Alarm enable flags |
| MinVal, MaxVal | Min/Max values |
| Unit | Measurement unit |
| Group | Area/group name from source sheet |
| TagName | Signal tag name |
| DBName | Data block name |
| SignalType | Signal type from area tab |
| DrawingSignal | Origin/drawing reference |
| Interlock | Interlock configuration |
| LastUpdated | Export timestamp (ISO format) |

## Configuration

### Array Signal Handling

- **Array UDTs**: Preserves all array elements from SCADA_SIGNAL (maintains original order)
- **Non-array UDTs**: Creates a single row per alarm
- Output maintains array order from SCADA_SIGNAL, non-arrays sorted by Group/DB/Description

## Technical Details

### Processing Logic

1. **Scan area tabs** for rows with `Is Alarm = TRUE`
2. **Build alarm set** of unique base-tags (DB.TagName)
3. **Classify signals** as array or non-array based on UDT Type
4. **Filter SCADA_SIGNAL** to matching array UDTs
5. **Process array elements** maintaining SCADA_SIGNAL order
6. **Create direct rows** for non-array alarms
7. **Apply configurations** based on signal type
8. **Sort output** with arrays first (SCADA order), non-arrays sorted
9. **Export to CSV**

## Dependencies

- **pandas**: Data manipulation and CSV export
- **openpyxl**: Reading Excel files with sheet ordering
- **tkinter**: GUI framework (included with Python)

## Troubleshooting

### "SCADA_SIGNAL sheet not found"
- Ensure your Excel file has a sheet named exactly "SCADA_SIGNAL" (case-sensitive)
- Check for extra spaces or typos in sheet name

### No alarms detected
- Verify that area tabs contain all required columns (Data Block, Tag Name, Is Alarm)
- Check that at least one row has `Is Alarm = TRUE`
- Confirm column names match the supported variations

### File permission error during export
- Ensure the output CSV file is not open in another application
- Try saving to a different location
- Check write permissions in the target directory

### Missing columns warning
- The application lists missing columns in the log
- Add or rename columns to match the supported names
