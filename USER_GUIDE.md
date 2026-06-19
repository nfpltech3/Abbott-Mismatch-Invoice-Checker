# Abbott Item Mismatch Checker User Guide

## Introduction
The **Abbott Item Mismatch Checker** is an automated desktop audit application developed for Nagarkot Forwarders Pvt. Ltd. It conducts a comprehensive three-way reconciliation between your **Master Sheet**, internal **Item Report**, and **Extracted Invoice** data. The tool automatically normalizes regional differences (such as country names, numeric formats, and date layouts) and cross-references them to instantly flag and highlight discrepancies in CTH codes, quantities, descriptions, duty rates, and values.

---

## What is Compared? (The Logic Engine)

The comparison engine executes a strict set of checks across all three files using the `Model` (or `PART_NUMBER` in the Invoice) as the primary unique key.

### 1. Structural Alignment
The tool groups all items by their Model/Part Number and ensures the exact number of rows align 1-to-1 between the Item Report and the Extracted Invoice.
- If a part appears more times in one file than the other, it flags a **Duplicate Occurrence**.
- If a part is entirely absent from one file, it is flagged as missing.
- If a part is not found in the Master Sheet, it is flagged under **Master Reference**.

### 2. Master Sheet vs. Item Report
For every matched part, the tool validates customs reference data between the Master Sheet and the Item Report:
- **CTH Code**
- **Basic Duty Rate** *(Note: `0` and empty values are considered equivalent)*
- **Customs Health Cess Rate** *(Note: `0` and empty values are considered equivalent)*
- **SWS Rate**
- **IGST Rate**

### 3. Extracted Invoice vs. Item Report
The tool normalizes formats before comparing the Invoice directly to the Item Report:
- **Invoice Number:** Invoice `INVOICE_NUMBER` vs. Item `Invoice No`
- **Invoice Date:** Invoice `INVOICE_DATE` vs. Item `Invoice Date`. *(Dates are unified automatically regardless of formatting, e.g., `25/May/2026` = `2026-04-28 00:00:00` internally mapped to `DD-MM-YYYY`)*
- **Country of Origin:** Invoice `COO` vs. Item `Country of Origin`. *(Full names like `GERMANY` are normalized to match codes like `DE`)*
- **Quantity:** Invoice `QTY_SHIPPED` vs. Item `Quantity`
- **Amount:** Invoice `UNIT_PRICE_USD` vs. Item `Amount`

### 4. 3-Way Match (Description)
- **Part Description:** The tool compares the invoice's `DESCRIPTION` field against the Item Report's `Product Desc`. To prevent false mismatches, the `Generic Description` and `Model` strings are stripped out of the logic before comparison.

---

## How to Use

### 1. Launching the App
1. Locate the application script `abbott_mismatch_checker.py`.
2. Ensure you have the virtual environment activated, then run `python abbott_mismatch_checker.py`.

### 2. The Workflow (Step-by-Step)
1. **Load Master Sheet**: Click the **📂 Master Sheet** button and select your Master database file.
   - *Expected Columns: `Model`, `Product Desc`, `Generic Description`, `CTH`, `Basic Duty Rate`, `Customs Health Cess Rate`, `SWS Rate`, `IGST Rate`.*
2. **Load Item Report**: Click the **📂 Item Report** button and select your internal Item Report file.
   - *Expected Columns: `Model`, `Product Desc`, `Generic Description`, `CTH`, `Basic Duty Rate`, `Customs Health Cess Rate`, `SWS Rate`, `IGST Rate`, `Invoice No`, `Invoice Date`, `Country of Origin`, `Quantity`, `Amount`.*
3. **Load Extracted Invoice**: Click the **📂 Extracted Invoice** button and select the CSV invoice file.
   - *Expected Columns: `PART_NUMBER`, `DESCRIPTION`, `HTS_SCHB`, `INVOICE_NUMBER`, `INVOICE_DATE`, `COO`, `QTY_SHIPPED`, `UNIT_PRICE_USD`.*
4. **Execute Reconciliation**: Click the bright red **▶ Run** button. The button will shift to a dark red **⌛ Processing...** state while compiling your audit.
5. **Review Results**: Scroll through the Data Preview table to audit the discrepancies.
   - **Light Red (`#FFEBEE`) rows** denote active `MISMATCH` errors.
   - **White (`#FFFFFF`) rows** denote `INFO` items. When zero mismatches are found, the table will populate with white rows listing the successfully verified jobs.
   - *Tip: The table columns are sized dynamically according to text length, allowing you to read all Remarks in full. You can also double-click on any cell to edit its value directly within the table before exporting!*
6. **Export Findings**: Click the **💾 Export Excel** button to download a formatted spreadsheet of the results. 
   - *Note: This button will be automatically disabled if there are zero mismatches to export.*
7. **Reset Application**: Click the gray **🔄 Clear All** button to safely clear the active memory, reset all file paths, and prepare the interface for the next audit.

---

## Interface Reference

| Control / Input | Description | Expected Format |
| :--- | :--- | :--- |
| **📂 Master Sheet** | Opens selection window for the Master database. | `.xlsx`, `.xls`, or `.csv` |
| **📂 Item Report** | Opens selection window for the internal customs report. | `.xlsx`, `.xls`, or `.csv` |
| **📂 Extracted Invoice** | Opens selection window for the parser-extracted invoice. | `.csv` or `.xlsx` |
| **▶ Run** | Begins the comparison engine. | Enabled only after all 3 files are successfully loaded |
| **💾 Export Excel** | Saves the modified mismatch list to an styled Excel spreadsheet. | Generates formatted `.xlsx` |
| **🔄 Clear All** | Wipes the current session data, file paths, and clears the table. | Resets the GUI |
