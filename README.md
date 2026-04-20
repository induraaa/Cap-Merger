# CapMerger 📊

A desktop application for merging voltage-capacitance Excel datasets into a single aligned output file.  
Built with **Python**, **Tkinter**, and **pandas**, CapMerger helps organise multiple measurement files, sort and reorder them, extract the required columns, and export a clean merged spreadsheet.

---

## Overview

CapMerger is designed for combining multiple Excel files containing voltage-capacitance data into one structured workbook. The tool automatically searches each file for the first valid worksheet, extracts the required columns, aligns data by voltage, and exports the merged results to a new Excel file.

It is especially useful for lab or engineering workflows where multiple capacitor or CV measurement files need to be consolidated for comparison and analysis.

---

## Features ✨

- Import multiple Excel files (`.xls` and `.xlsx`)
- Drag-and-drop file support when `tkinterdnd2` is installed
- Automatic detection of the first valid worksheet
- Extracts:
  - first column → measurement data
  - third column → voltage key
- Merges all files on common voltage values
- Intelligent column renaming based on source filenames
- Sort file list by:
  - name
  - natural name
  - modified date
  - folder + name
- Manual file reordering with move up / move down
- Export merged data to Excel
- Saves last export path in local settings
- Status log for file processing and merge results

---

## How It Works

1. Add one or more Excel files
2. The tool scans each workbook for the first sheet with at least 3 useful columns
3. It extracts:
   - column A as measurement values
   - column C as voltage values
4. Each file is converted into a small two-column table
5. All tables are merged using voltage as the common key
6. The final output is renamed with clean, readable column names
7. The merged dataset is exported as a new Excel workbook

---

## Interface Summary 🖥️

### File Input
You can add files by:
- clicking **Add Files**
- dragging files into the drop zone

### File List
The file list determines output column order.  
You can:
- sort automatically
- remove files
- clear the list
- move items up or down manually

### Export Path
Choose where the merged Excel file will be saved.

### Status Panel
Displays:
- files added
- sorting actions
- sheet selection
- extraction results
- export summary
- errors

---

## Data Processing Logic

For each Excel file, the application:

- finds the first sheet with at least 3 non-empty columns
- removes unnamed columns
- extracts:
  - column 1 → capacitance / measurement values
  - column 3 → voltage values
- stores the result as a two-column DataFrame
- merges all extracted tables on voltage using an outer join

This ensures no voltage rows are lost when files differ slightly.

---

## Column Naming

CapMerger cleans filenames before using them as output column names. It removes:

- file extensions
- common prefixes such as:
  - `cv-capacitor_`
  - `cv_capacitor_`
  - `capacitor_`
  - `cv-`

It also shortens long names intelligently to keep the output spreadsheet readable.

---

## Output

The exported workbook contains:

- one sheet named **merged**
- first column: **Voltage (V)**
- following columns: cleaned measurement names with `(F)` suffix

Example output columns:

- `Voltage (V)`
- `sample_01 (F)`
- `sample_02 (F)`
- `deviceA (F)`

---

## Tech Stack

- Python
- Tkinter
- pandas
- openpyxl
- xlrd
- pathlib
- JSON settings storage

Optional:
- `tkinterdnd2` for drag-and-drop support

---

## Running the Application

```bash
python capmerger.py
