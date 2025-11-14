# -*- coding: utf-8 -*-
"""
c419e_diff_tool.py
------------------
Compare three Geo-Diversity/Multi-Source Excel files and list parts that only
appear in the first file (e.g., C419E) but NOT in the other two.

Usage:
    python c419e_diff_tool.py \
        --file1 "/path/to/C419E_Geo_Diversity_Template_1030.xlsm" \
        --file2 "/path/to/C219B MP_Multi-source_Geo_Diversity_Template_01202025 2.xlsx" \
        --file3 "/path/to/Confidential_C41A8 Multi-source_Geo_Diversity_Wiwynn 250424 3.xlsx" \
        --out   "/path/to/C419E_unique_parts_vs_C219B_C41A8.xlsx"

Requires:
    - Python 3.8+
    - pandas, openpyxl (for .xlsx export; xlrd not required for modern Excel)
"""

import re
import pandas as pd
from pathlib import Path

PART_PATTERNS   = [r'part\s*number', r'part\s*no', r'\\bp/?n\\b', r'料[號号]', r'wiwynn\\s*pn', r'pn#', r'item']
DESC_PATTERNS   = [r'description', r'\\bdesc\\b', r'品名', r'說明', r'说明', r'part\\s*description']
VENDOR_PATTERNS = [r'vendor', r'manufacturer', r'\\bmfr\\b', r'廠商', r'厂商', r'供應商', r'supplier']
MPN_PATTERNS    = [r'\\bmpn\\b', r'mfr\\s*pn', r'manufacturer\\s*pn', r'原廠料[號号]']
QTY_PATTERNS    = [r'\\bqty\\b', r'quantity', r'數量', r'数量']

def _match_colnames(values, patterns):
    """Return indexes whose stringified values match any of the regex patterns."""
    found = []
    for i, c in enumerate(values):
        s = str(c).strip().lower()
        for p in patterns:
            if re.search(p, s):
                found.append(i)
                break
    return found

def _load_sheet_with_header_detection(path, sheet_name):
    """
    Try to detect the header row by scanning first ~40 rows for likely column names.
    Return (DataFrame, detected_columns_dict). If no header found, return (None, {}).
    """
    raw = pd.read_excel(path, sheet_name=sheet_name, dtype=str, header=None, engine=None)
    if raw is None or raw.empty:
        return None, {}

    header_row_idx = None
    scan_rows = min(40, len(raw))
    for i in range(scan_rows):
        row_vals = raw.iloc[i].astype(str).tolist()
        if _match_colnames(row_vals, PART_PATTERNS):
            header_row_idx = i
            break
    if header_row_idx is None:
        return None, {}

    df = pd.read_excel(path, sheet_name=sheet_name, dtype=str, header=header_row_idx, engine=None)
    if df is None or df.empty:
        return None, {}

    df.columns = [str(c).strip() for c in df.columns]
    lower_cols = [c.lower() for c in df.columns]

    def pick(cols, pats):
        idxs = _match_colnames(lower_cols, pats)
        return [cols[i] for i in idxs] if idxs else []

    part_cols   = pick(df.columns, PART_PATTERNS)
    desc_cols   = pick(df.columns, DESC_PATTERNS)
    vendor_cols = pick(df.columns, VENDOR_PATTERNS)
    mpn_cols    = pick(df.columns, MPN_PATTERNS)
    qty_cols    = pick(df.columns, QTY_PATTERNS)

    detected = {
        "part_cols": part_cols, "desc_cols": desc_cols,
        "vendor_cols": vendor_cols, "mpn_cols": mpn_cols, "qty_cols": qty_cols
    }
    if not part_cols:
        return None, detected

    return df, detected

def load_parts_with_header_detection(path: str) -> pd.DataFrame:
    """
    Load all sheets from an Excel file, detect header rows, and normalize rows to:
    ['source_file','sheet','row_index','part_number','description','vendor','mpn','qty']
    """
    xl = pd.ExcelFile(path, engine=None)
    rows = []
    for sheet in xl.sheet_names:
        df, det = _load_sheet_with_header_detection(path, sheet)
        if df is None:
            continue
        for idx, row in df.iterrows():
            # part number
            pn = None
            for c in det.get("part_cols", []):
                v = row.get(c, None)
                if pd.notna(v) and str(v).strip():
                    pn = str(v).strip()
                    break
            if not pn:
                continue
            pn_norm = re.sub(r'\\s+', '', pn).upper()
            # aux fields
            def first_nonempty(cols):
                for c in cols or []:
                    v = row.get(c, None)
                    if pd.notna(v) and str(v).strip():
                        return str(v).strip()
                return None

            rows.append({
                "source_file": Path(path).name,
                "sheet": sheet,
                "row_index": idx,
                "part_number": pn_norm,
                "description": first_nonempty(det.get("desc_cols")),
                "vendor":      first_nonempty(det.get("vendor_cols")),
                "mpn":         first_nonempty(det.get("mpn_cols")),
                "qty":         first_nonempty(det.get("qty_cols")),
            })

    if not rows:
        return pd.DataFrame(columns=["source_file","sheet","row_index","part_number","description","vendor","mpn","qty"])

    out = pd.DataFrame(rows).sort_values(["source_file","part_number","sheet","row_index"]) \
                            .drop_duplicates(subset=["source_file","part_number"])
    return out

def main(file1: str, file2: str, file3: str, out_xlsx: str):
    df1 = load_parts_with_header_detection(file1)
    df2 = load_parts_with_header_detection(file2)
    df3 = load_parts_with_header_detection(file3)

    # Unique counts summary
    summary = pd.DataFrame([
        {"file": Path(file1).name, "unique_parts_detected": int(df1["part_number"].nunique()), "rows": len(df1)},
        {"file": Path(file2).name, "unique_parts_detected": int(df2["part_number"].nunique()), "rows": len(df2)},
        {"file": Path(file3).name, "unique_parts_detected": int(df3["part_number"].nunique()), "rows": len(df3)},
    ])

    parts1 = set(df1["part_number"])
    parts2 = set(df2["part_number"])
    parts3 = set(df3["part_number"])

    only_in_1 = sorted(list(parts1 - (parts2 | parts3)))
    only_df = df1[df1["part_number"].isin(only_in_1)][["part_number","description","vendor","mpn","sheet","row_index"]] \
                .sort_values(["part_number","sheet","row_index"])

    # Write to Excel
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        df1.to_excel(writer, sheet_name=Path(file1).stem[:31], index=False)
        df2.to_excel(writer, sheet_name=Path(file2).stem[:31], index=False)
        df3.to_excel(writer, sheet_name=Path(file3).stem[:31], index=False)
        only_df.to_excel(writer, sheet_name="Only_in_File1", index=False)

    print(f"Saved: {out_xlsx}")
    print(f"Only-in-File1 count: {only_df['part_number'].nunique()}")

if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="List parts that appear only in File1 vs File2&File3.")
    ap.add_argument("--file1", required=True, help="Baseline file (e.g., C419E)")
    ap.add_argument("--file2", required=True, help="Comparison file 2 (e.g., C219B)")
    ap.add_argument("--file3", required=True, help="Comparison file 3 (e.g., C41A8)")
    ap.add_argument("--out",   required=True, help="Output Excel path")
    args = ap.parse_args()
    main(args.file1, args.file2, args.file3, args.out)
