# Data Cleaner: Fix Messy Excel and CSV Files (Python)

A command-line tool that turns a messy spreadsheet into a clean one in a single command, and writes a report of every change. I built it for the kind of job clients post on freelance sites: "clean my Excel file", "remove duplicates", "fix the formatting".

## Before → After
| Before | After |
|---|---|
| `  ali   YILMAZ ` | `Ali Yilmaz` |
| `Ali.Yilmaz@Gmail.com` | `ali.yilmaz@gmail.com` |
| `+90 (532) 111-22-33` | `+905321112233` |
| `03/04/2024`, `17.06.2024`, `June 5 2024` | `2024-04-03`, `2024-06-17`, `2024-06-05` |
| `"1,250.50"`, `$300`, `₺1500` | `1250.5`, `300`, `1500` |
| duplicate rows, empty rows | removed |

## Features
- Standard column names (`Total Spent ` → `total_spent`)
- Trims spaces and fixes name capitalization
- Removes empty rows/columns and duplicates (or duplicates by a chosen column)
- Lowercases emails and flags invalid ones in a new `_valid` column
- Normalizes phone numbers
- Reads many date formats and writes them as `YYYY-MM-DD`
- Converts number-like text (with commas or currency signs) into real numbers
- Reads `.csv`, `.xlsx`; handles UTF-8 and Turkish (`cp1254`) encodings; detects `,` or `;` separators

## Install and run
```bash
pip install pandas openpyxl
python data_cleaner.py sample/messy_customers.csv -o sample/clean_customers.xlsx
python data_cleaner.py customers.xlsx --dedupe-on email
```

## Ideas to extend
- A simple drag-and-drop web version with Streamlit
- Merge several files into one
- Config file for custom rules per client
