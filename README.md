# SISMA CSV Merge Automation

This project is a Python-based automation tool designed to process and merge **SISMA PF (Public Finance)** data exported in CSV format.

It combines two datasets, cleans and filters relevant columns, translates column headers from Portuguese to English using a mapping model, and exports the final result into a formatted Excel file (.xlsx).

---

## 🚀 Features

- Merge two SISMA CSV files using a common key (`organisationunitid`)
- Automatically filters relevant columns after `perioddescription`
- Translates column names from Portuguese to English using a mapping Excel model
- Converts final dataset into `.xlsx`
- Applies formatting (colors) from a template Excel file
- Freezes header row and enables filters in Excel output
- Fully automated workflow (single script execution)

---

## 📂 Project Structure
├── SISMA-PF.csv
├── SISMA-PFI.csv
├── modelo.xlsx
├── merge_csv.py
└── data.xlsx (generated output)


---

## ⚙️ Requirements

Install dependencies:

```bash
pip install pandas openpyxl