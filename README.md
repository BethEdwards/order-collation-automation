# Order Collation Automation Script

## Overview
This Python script demonstrates automating the collation of order numbers from a set of order files within a specific date range, categorizing them into two types and exporting the results into a formatted Excel sheet. It also includes logic to keep only the 3 most recent Excel outputs.

> **Note:** Input/output paths are placeholders, and actual order files are not included due to confidentiality. This script is intended to showcase Python automation skills.

---

## Skills Demonstrated
- File handling and iteration (`os`, `glob`, `pathlib`)  
- Date filtering and calculations (`datetime`, `timedelta`)  
- Excel file creation and formatting (`openpyxl`)  
- Data categorization and processing  
- Automated file retention (delete oldest file if more than 3 exist)  

---

## How it Works
1. Reads text files from a folder (filenames include a placeholder order type and timestamp).  
2. Filters files by order type and date range (last 3–7 days).  
3. Extracts order numbers from the files.  
4. Splits orders into two categories based on a numeric rule.  
5. Writes results to an Excel file and adjusts column widths automatically.  
6. Keeps only the 3 most recent output files, deleting older ones.  

---

## Notes
- The script uses **placeholder filenames** for demonstration.  
- No sensitive data is included; actual order files should **not** be uploaded.  
- Designed to showcase practical automation skills relevant to IT operations and Python scripting.  