# Abbott Item Mismatch Checker

## Overview
The **Abbott Item Mismatch Checker** is a Python-based desktop application (built with `tkinter` and `pandas`) designed to automate the reconciliation of customs and invoice data for Nagarkot Forwarders Pvt. Ltd. 

It takes three inputs:
1. **Master Sheet**: The source of truth for Models, CTH, and Duty Rates.
2. **Item Report**: The internal system report containing Job numbers and currently assigned values.
3. **Extracted Invoice**: The structured CSV output containing invoice data.

It normalizes data (Countries, Quantities, Prices, Descriptions, Dates) and merges these files to detect mismatched fields, missing records, and duplicate occurrences. 

## Key Features
- **Advanced Normalization**: Intelligent parsing of date formats (e.g., `25/May/2026` or `2026-04-28 00:00:00`), country codes (e.g., `DE` to `GERMANY`), and stripping generic models/descriptions to map against the invoice.
- **Smart Duty Equivalence**: Automatically recognizes `0` and empty values (`nan`) as equivalent for `Basic Duty Rate` and `Customs Health Cess Rate`.
- **Robust Error Handling**: Silent logging to `mismatch_checker.log` without crashing the GUI.
- **Interactive UI**: Nagarkot-branded Tkinter interface with a double-click-to-edit Treeview for manual override of detected mismatches.
- **Excel Export**: Generates a clean, styled Excel `.xlsx` report of all discrepancies.

## Technical Stack
- **Python 3.10+**
- **Pandas**: Core engine for dataframe merging and conflict detection.
- **OpenPyXL**: For styling and saving the exported Excel reports.
- **Tkinter**: GUI framework.

## Project Structure
- `abbott_mismatch_checker.py`: The main application code containing business logic, GUI implementation, and data normalization loops.
- `USER_GUIDE.md`: The end-user instruction manual.
- `logo.png`: Branded logo used in the application header.
- `mismatch_checker.log`: Auto-generated log file tracking execution history and tracebacks.

## Python Setup (MANDATORY)

⚠️ **IMPORTANT:** You must use a virtual environment.

1. Create virtual environment
```bash
python -m venv venv
```

2. Activate (REQUIRED)

Windows:
```cmd
venv\Scripts\activate
```

Mac/Linux:
```bash
source venv/bin/activate
```

3. Install dependencies
```bash
pip install -r requirements.txt
```

4. Run application
```bash
python abbott_mismatch_checker.py
```
