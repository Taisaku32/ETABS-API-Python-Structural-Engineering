"""
masa_modal.py
=============
Extracts Modal Participating Mass Ratios from an open ETABS model and
exports them to a formatted Excel file.

Columns exported: Case, Mode, Period, UX, UY, SumUX, SumUY
Styling: blue header row, green data rows, 4-decimal numeric format.

Output: Modal_Participating_Mass_YYYYMMDD_HHMMSS.xlsx  (saved next to this script)

REQUIREMENTS
------------
  pip install comtypes pandas openpyxl

USAGE
-----
1. Open ETABS and run the modal analysis.
2. Run:  python masa_modal.py
"""

import comtypes.client
import pandas as pd
from pathlib import Path
from datetime import datetime

from openpyxl.styles import Alignment, PatternFill, Font
from openpyxl.utils import get_column_letter

# ========= CONFIG =========
# Folder where the Excel output will be saved.
OUTPUT_DIR = Path(__file__).parent   # same folder as this script

SHEET_NAME = "Modal Mass Ratios"
# ==========================


def normalize_gettable_return(ret):
    if not isinstance(ret, (list, tuple)):
        raise RuntimeError("Unexpected return from GetTableForDisplayArray.")
    # Common format: [GroupName, TableVersion, Fields, NumRec, Data, ...]
    if len(ret) >= 5 and isinstance(ret[2], (list, tuple)) and isinstance(ret[3], int):
        return list(ret[2]), int(ret[3]), list(ret[4])
    # Alternate: [Fields, NumRec, Data]
    if len(ret) >= 3 and isinstance(ret[0], (list, tuple)) and isinstance(ret[1], int):
        return list(ret[0]), int(ret[1]), list(ret[2])
    raise RuntimeError(f"Unrecognized return format (len={len(ret)}).")


def to_dataframe(fields, nrec, data):
    ncol = len(fields)
    rows = [data[i*ncol:(i+1)*ncol] for i in range(nrec)]
    return pd.DataFrame(rows, columns=fields)


def select_columns(df):
    wanted = ["Case", "Mode", "Period", "UX", "UY", "SumUX", "SumUY"]
    if all(c in df.columns for c in wanted):
        out = df[wanted].copy()
    else:
        # Fallback: case/space-insensitive match
        cols = {c.lower().replace(" ", ""): c for c in df.columns}
        mapped = []
        for w in wanted:
            key = w.lower()
            if key in cols:
                mapped.append(cols[key])
            elif key.replace(" ", "") in cols:
                mapped.append(cols[key.replace(" ", "")])
            else:
                raise RuntimeError(
                    f"Column '{w}' not found. Available: {list(df.columns)}"
                )
        out = df[mapped].copy()
        out.columns = wanted

    out["Mode"] = pd.to_numeric(out["Mode"], errors="coerce").astype("Int64")
    for c in ["Period", "UX", "UY", "SumUX", "SumUY"]:
        out[c] = pd.to_numeric(out[c], errors="coerce")
    return out.sort_values(["Case", "Mode"], kind="stable")


def autosize_columns(ws, df):
    for idx, col in enumerate(df.columns, 1):
        max_len = max(
            [len(str(col))] + [len(str(v)) if v is not None else 0 for v in df[col].head(1000)]
        )
        ws.column_dimensions[get_column_letter(idx)].width = min(max(10, max_len + 2), 30)


def style_table(ws, df):
    # Header: light blue, bold, centered
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    header_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center", wrap_text=False)

    # Data: light green, centered
    data_fill = PatternFill(fill_type="solid", fgColor="E6F4EA")

    n_rows = len(df) + 1
    n_cols = len(df.columns)

    ws.freeze_panes = "A2"

    for j in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=j)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center

    for i in range(2, n_rows + 1):
        for j in range(1, n_cols + 1):
            cell = ws.cell(row=i, column=j)
            cell.fill = data_fill
            cell.alignment = center

    # 4-decimal format for numeric columns
    num_fmt_4 = "0.0000"
    for j, col in enumerate(df.columns, 1):
        if col in ("Period", "UX", "UY", "SumUX", "SumUY"):
            for i in range(2, n_rows + 1):
                ws.cell(row=i, column=j).number_format = num_fmt_4

    autosize_columns(ws, df)


def main():
    ETABSObject = comtypes.client.GetActiveObject("CSI.ETABS.API.ETABSObject")
    SapModel = ETABSObject.SapModel

    print("="*80)
    print("  EXTRACTION: Modal Participating Mass Ratios (UX, UY, SumUX, SumUY)")
    print("="*80)

    ret = SapModel.DatabaseTables.GetTableForDisplayArray(
        "Modal Participating Mass Ratios", [], ""
    )
    fields, nrec, data = normalize_gettable_return(ret)
    print(f"✓ Table: Modal Participating Mass Ratios | Records: {nrec} | Columns: {len(fields)}")
    if nrec == 0:
        print("⚠️  Table is empty. Run the modal analysis first.")
        return

    df_raw = to_dataframe(fields, nrec, data)
    df_out = select_columns(df_raw)

    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    xlsx_path = Path(OUTPUT_DIR) / f"Modal_Participating_Mass_{ts}.xlsx"

    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df_out.to_excel(writer, sheet_name=SHEET_NAME, index=False)
        ws = writer.sheets[SHEET_NAME]
        style_table(ws, df_out)

    print(f"✓ Excel saved to: {xlsx_path}")
    print("✓ Process complete.")


if __name__ == "__main__":
    main()
