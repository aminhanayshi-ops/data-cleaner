"""
Data Cleaner: clean messy Excel / CSV files in one command
Author: Amin Hanayshi

The kind of job clients pay for on Fiverr and Upwork ("clean my Excel sheet",
"remove duplicates", "fix the formatting"). It:
  - standardizes column names (lowercase_with_underscores)
  - trims extra spaces and fixes Name Capitalization in text columns
  - removes fully empty rows/columns and exact duplicate rows
  - normalizes emails (lowercase) and flags invalid ones
  - normalizes phone numbers to digits only (keeps a leading +)
  - parses date columns into one format (YYYY-MM-DD)
  - converts number-like text ("1,250.50", "$300") into real numbers
  - writes a cleaned file plus a short report of every change

Usage:
    python data_cleaner.py input.xlsx                 # -> input_cleaned.xlsx
    python data_cleaner.py input.csv -o out.xlsx
    python data_cleaner.py input.csv --dedupe-on email
"""
import argparse
import re
import sys
from pathlib import Path

import pandas as pd

EMAIL_RE = re.compile(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$")


def clean_col_name(name: str) -> str:
    name = str(name).strip().lower()
    name = re.sub(r"[^\w]+", "_", name)
    return name.strip("_") or "column"


def looks_like(col: str, *keys: str) -> bool:
    return any(k in col for k in keys)


def to_number(value):
    if pd.isna(value):
        return value
    s = str(value).strip().replace(",", "")
    s = re.sub(r"^[£$€₺]|[£$€₺]$|\s?(TL|USD|EUR)$", "", s, flags=re.I).strip()
    try:
        return float(s)
    except ValueError:
        return value


def clean_phone(value):
    if pd.isna(value):
        return value
    s = str(value).strip()
    if s.endswith(".0"):
        s = s[:-2]
    plus = s.startswith("+")
    digits = re.sub(r"\D", "", s)
    return ("+" if plus else "") + digits if digits else pd.NA


def clean(df: pd.DataFrame, dedupe_on: str | None = None):
    report = []
    rows0, cols0 = df.shape

    # 1. Column names
    new_cols, seen = [], {}
    for c in df.columns:
        n = clean_col_name(c)
        if n in seen:
            seen[n] += 1
            n = f"{n}_{seen[n]}"
        else:
            seen[n] = 0
        new_cols.append(n)
    if list(df.columns) != new_cols:
        report.append("Renamed columns: " + ", ".join(
            f"'{a}' -> '{b}'" for a, b in zip(df.columns, new_cols) if str(a) != b))
    df.columns = new_cols

    # 2. Empty rows / columns
    df = df.replace(r"^\s*$", pd.NA, regex=True)
    df = df.dropna(how="all").dropna(axis=1, how="all")
    if df.shape != (rows0, cols0):
        report.append(f"Removed {rows0 - df.shape[0]} empty rows and "
                      f"{cols0 - df.shape[1]} empty columns")

    # 3. Column-by-column cleaning
    for col in df.columns:
        s = df[col]
        if s.dtype == object or pd.api.types.is_string_dtype(s):
            s = s.map(lambda v: re.sub(r"\s+", " ", v).strip() if isinstance(v, str) else v)

        if looks_like(col, "email", "e_mail", "mail"):
            s = s.map(lambda v: v.lower() if isinstance(v, str) else v)
            bad = s.dropna().map(lambda v: not EMAIL_RE.match(str(v))).sum()
            if bad:
                report.append(f"'{col}': {bad} invalid email(s) flagged in column '{col}_valid'")
            df[f"{col}_valid"] = s.map(lambda v: bool(EMAIL_RE.match(str(v))) if pd.notna(v) else False)
        elif looks_like(col, "phone", "tel", "mobile", "gsm"):
            s = s.map(clean_phone)
            report.append(f"'{col}': phone numbers normalized")
        elif looks_like(col, "date", "tarih", "dob", "birth", "joined", "created"):
            parsed = pd.to_datetime(s, errors="coerce", dayfirst=True, format="mixed")
            failed = int(s.notna().sum() - parsed.notna().sum())
            s = parsed.dt.strftime("%Y-%m-%d")
            report.append(f"'{col}': dates converted to YYYY-MM-DD"
                          + (f" ({failed} could not be read, left empty)" if failed else ""))
        elif looks_like(col, "name", "city", "country", "isim", "sehir"):
            s = s.map(lambda v: v.title() if isinstance(v, str) else v)
        else:
            converted = s.map(to_number)
            numeric_share = pd.to_numeric(converted, errors="coerce").notna().mean()
            if s.notna().any() and numeric_share >= 0.8 and not pd.api.types.is_numeric_dtype(s):
                s = pd.to_numeric(converted, errors="coerce")
                report.append(f"'{col}': converted text to numbers")
        df[col] = s

    # 4. Duplicates
    before = len(df)
    if dedupe_on and dedupe_on in df.columns:
        df = df.drop_duplicates(subset=[dedupe_on], keep="first")
        label = f"duplicate '{dedupe_on}' values"
    else:
        df = df.drop_duplicates()
        label = "exact duplicate rows"
    if before - len(df):
        report.append(f"Removed {before - len(df)} {label}")

    df = df.reset_index(drop=True)
    report.append(f"Result: {len(df)} rows x {df.shape[1]} columns (was {rows0} x {cols0})")
    return df, report


def read_any(path: Path) -> pd.DataFrame:
    if path.suffix.lower() in (".xlsx", ".xls"):
        return pd.read_excel(path, dtype=object)
    for enc in ("utf-8", "utf-8-sig", "cp1254", "latin-1"):
        try:
            return pd.read_csv(path, dtype=object, encoding=enc, sep=None, engine="python")
        except UnicodeDecodeError:
            continue
    raise ValueError("Could not read the file encoding")


def main():
    ap = argparse.ArgumentParser(description="Clean messy Excel/CSV files")
    ap.add_argument("input")
    ap.add_argument("-o", "--output", help="output file (.xlsx or .csv)")
    ap.add_argument("--dedupe-on", help="remove rows with the same value in this column")
    args = ap.parse_args()

    src = Path(args.input)
    if not src.exists():
        sys.exit(f"File not found: {src}")
    out = Path(args.output) if args.output else src.with_name(src.stem + "_cleaned.xlsx")

    df, report = clean(read_any(src), args.dedupe_on)
    if out.suffix.lower() == ".csv":
        df.to_csv(out, index=False, encoding="utf-8-sig")
    else:
        df.to_excel(out, index=False)

    report_path = out.with_name(out.stem + "_report.txt")
    report_path.write_text("\n".join(report) + "\n", encoding="utf-8")
    print("\n".join(f"- {line}" for line in report))
    print(f"\nSaved: {out}\nReport: {report_path}")


if __name__ == "__main__":
    main()
