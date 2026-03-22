"""
CompositeColumnCheck.py
=======================
Extracts Composite Column design results from ETABS (AISC 360-10) and
exports them to a formatted Excel file.

Table used: "Composite Column Filled Summary - AISC 360-10"
Columns exported: Story, Label, UniqueName, Design Type, Design Section,
                  Status, PMM Ratio, P Ratio, M Major Ratio, M Minor Ratio,
                  V Major Ratio, V Minor Ratio

Styling: blue header, green data rows, 4-decimal format for design ratios.

Output: ChequeoColumnasCompuestas.xlsx  (saved next to this script)

REQUIREMENTS
------------
  pip install comtypes pandas openpyxl

USAGE
-----
1. Open ETABS, run the analysis and perform the composite column design.
2. Run:  python CompositeColumnCheck.py
"""

import comtypes.client
import pandas as pd
from pathlib import Path

from openpyxl.styles import Alignment, PatternFill, Font
from openpyxl.utils import get_column_letter

# ========= CONFIG =========
# Folder where the Excel output will be saved.
OUTPUT_DIR  = Path(__file__).parent   # same folder as this script

OUTPUT_XLSX = "ChequeoColumnasCompuestas.xlsx"
SHEET_NAME  = "Composite Col Summary"
# ==========================

TABLE_KEY = "Composite Column Filled Summary - AISC 360-10"

# Output column names (as they will appear in the Excel header)
WANTED_OUT = [
    "Story",
    "Label",
    "UniqueName",
    "Design Type",
    "Design Section",
    "Status",
    "PMM Ratio",
    "P Ratio",
    "M Major Ratio",
    "M Minor Ratio",
    "V Major Ratio",
    "V Minor Ratio",
]

# Mapping: output column name → actual column name in ETABS table.
# If any name doesn't match, the script will print the available columns
# so you can update this dictionary.
ETABS_COL_MAP = {
    "Story":          "Story",
    "Label":          "Label",
    "UniqueName":     "UniqueName",
    "Design Type":    "DesignType",
    "Design Section": "DesignSect",
    "Status":         "Status",
    "PMM Ratio":      "PMMRatio",
    "P Ratio":        "PRatio",
    "M Major Ratio":  "MMajRatio",
    "M Minor Ratio":  "MMinRatio",
    "V Major Ratio":  "VMajRatio",
    "V Minor Ratio":  "VMinRatio",
}


def normalize_gettable_return(ret):
    if not isinstance(ret, (list, tuple)):
        raise RuntimeError("Unexpected return from GetTableForDisplayArray.")
    # [GroupName, TableVersion, Fields, NumRec, Data, ...]
    if len(ret) >= 5 and isinstance(ret[2], (list, tuple)) and isinstance(ret[3], int):
        return list(ret[2]), int(ret[3]), list(ret[4])
    # [Fields, NumRec, Data, ...]
    if len(ret) >= 3 and isinstance(ret[0], (list, tuple)) and isinstance(ret[1], int):
        return list(ret[0]), int(ret[1]), list(ret[2])
    raise RuntimeError(f"Unrecognized return format (len={len(ret)}).")


def to_dataframe(fields, nrec, data):
    ncol = len(fields)
    rows = [data[i * ncol : (i + 1) * ncol] for i in range(nrec)]
    return pd.DataFrame(rows, columns=fields)


def autosize_columns(ws, df):
    for idx, col in enumerate(df.columns, 1):
        max_len = max(
            [len(str(col))]
            + [len(str(v)) if v is not None else 0 for v in df[col].head(2000)]
        )
        ws.column_dimensions[get_column_letter(idx)].width = min(max(10, max_len + 2), 35)


def style_table(ws, df):
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")  # light blue
    header_font = Font(bold=True)
    center      = Alignment(horizontal="center", vertical="center", wrap_text=False)
    data_fill   = PatternFill(fill_type="solid", fgColor="E6F4EA")  # light green

    n_rows = len(df) + 1
    n_cols = len(df.columns)

    ws.freeze_panes = "A2"

    for j in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=j)
        cell.fill  = header_fill
        cell.font  = header_font
        cell.alignment = center

    for i in range(2, n_rows + 1):
        for j in range(1, n_cols + 1):
            cell = ws.cell(row=i, column=j)
            cell.fill      = data_fill
            cell.alignment = center

    # 4-decimal format for ratio columns
    ratio_cols = {
        "PMM Ratio", "P Ratio",
        "M Major Ratio", "M Minor Ratio",
        "V Major Ratio", "V Minor Ratio",
    }
    num_fmt = "0.0000"
    for j, col in enumerate(df.columns, 1):
        if col in ratio_cols:
            for i in range(2, n_rows + 1):
                ws.cell(row=i, column=j).number_format = num_fmt

    autosize_columns(ws, df)


def main():
    print("=" * 80)
    print("  EXTRACTION: Composite Column Filled Summary - AISC 360-10")
    print("=" * 80)

    ETABSObject = comtypes.client.GetActiveObject("CSI.ETABS.API.ETABSObject")
    SapModel    = ETABSObject.SapModel

    ret = SapModel.DatabaseTables.GetTableForDisplayArray(TABLE_KEY, [], "")
    fields, nrec, data = normalize_gettable_return(ret)

    print(f"✓ Table found: {TABLE_KEY}")
    print(f"  Records: {nrec} | Columns: {len(fields)}")
    print(f"  Available columns: {fields}")

    if nrec == 0:
        raise RuntimeError(
            "Table is empty. Run composite column design in ETABS and retry."
        )

    df_raw = to_dataframe(fields, nrec, data)

    # Validate mapping
    missing = [out for out, src in ETABS_COL_MAP.items() if src not in df_raw.columns]
    if missing:
        raise RuntimeError(
            f"\nThe following output fields could not be mapped to ETABS columns:\n"
            f"  {missing}\n\n"
            f"Actual columns available in ETABS:\n"
            f"  {list(df_raw.columns)}\n\n"
            "Update the ETABS_COL_MAP dictionary with the exact names shown above."
        )

    df_out = df_raw[[ETABS_COL_MAP[c] for c in WANTED_OUT]].copy()
    df_out.columns = WANTED_OUT

    # Convert ratio columns to numeric
    for c in ["PMM Ratio", "P Ratio", "M Major Ratio", "M Minor Ratio", "V Major Ratio", "V Minor Ratio"]:
        df_out[c] = pd.to_numeric(df_out[c], errors="coerce")

    out_dir  = Path(OUTPUT_DIR)
    out_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = out_dir / OUTPUT_XLSX

    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df_out.to_excel(writer, sheet_name=SHEET_NAME, index=False)
        ws = writer.sheets[SHEET_NAME]
        style_table(ws, df_out)

    print(f"✓ Excel saved to: {xlsx_path}")
    print("✓ Process complete.")


if __name__ == "__main__":
    main()
