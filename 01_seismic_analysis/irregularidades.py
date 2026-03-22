"""
irregularidades.py
==================
Extracts the "Story Max Over Avg Drifts" table from ETABS and writes
the results to specific rows in an existing Excel workbook.

Useful for checking plan irregularity (torsional irregularity) per
seismic design codes (e.g. NSR-10, ASCE 7).

Output: values written directly into EXCEL_PATH (columns A–F, starting at START_ROW).

REQUIREMENTS
------------
  pip install comtypes pandas openpyxl

USAGE
-----
1. Open ETABS with a fully analyzed model.
2. Open the target Excel file and note the sheet name and start row.
3. Edit the CONFIG block below.
4. Run:  python irregularidades.py
"""

import comtypes.client
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font
import time, shutil

# ========= CONFIG =========
# Path to the Excel file where results will be written.
# Default: file named "CHEQUEO_DE_IRREGULARIDADES.xlsx" next to this script.
EXCEL_PATH = Path(__file__).parent / "CHEQUEO_DE_IRREGULARIDADES.xlsx"

# Name of the sheet in that Excel where data will be written.
DEST_SHEET = "CHEQUEO DE IRREGULARIDADES"

TABLE_KEY = "Story Max Over Avg Drifts"

# Define the seismic cases and directions to extract.
# Each block: {"output_case": <case name in ETABS>, "direction": "X" or "Y"}
BLOCKS = [
    {"output_case": "sismox", "direction": "X"},
    {"output_case": "sismoy", "direction": "Y"},
]

START_ROW = 4          # First block starts at this Excel row
START_COL = 1          # Column A = 1
FONT_NAME = "Calibri"
FONT_SIZE = 9

DRIFT_SCALE = 1000.0   # Convert Max/Avg Drift from m to mm (set to 1.0 to keep m)
# ==========================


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
    rows = [data[i*ncol:(i+1)*ncol] for i in range(nrec)]
    return pd.DataFrame(rows, columns=fields)


def _norm_key(s: str) -> str:
    return str(s).lower().replace(" ", "").replace("_", "").strip()


def pick_column(cols, *candidates):
    norm = {_norm_key(c): c for c in cols}
    for cand in candidates:
        key = _norm_key(cand)
        if key in norm:
            return norm[key]
    return None


def get_table_df(SapModel, table_key):
    ret = SapModel.DatabaseTables.GetTableForDisplayArray(table_key, [], "")
    fields, nrec, data = normalize_gettable_return(ret)
    if nrec == 0:
        raise RuntimeError(
            f"Table '{table_key}' is empty. Make sure the model has been analyzed."
        )
    return to_dataframe(fields, nrec, data)


def filter_and_select(df_raw, output_case, direction, drift_scale=1000.0):
    col_story = pick_column(df_raw.columns, "Story")
    col_case  = pick_column(df_raw.columns, "OutputCase", "Output Case", "Case")
    col_dir   = pick_column(df_raw.columns, "Direction", "Dir")
    col_max   = pick_column(df_raw.columns, "Max Drift", "MaxDrift", "MaxDrifts", "Max")
    col_avg   = pick_column(df_raw.columns, "Avg Drift", "AvgDrift", "AvgDrifts", "Avg")
    col_ratio = pick_column(df_raw.columns, "Ratio", "Max/Avg Ratio", "MaxAvgRatio", "MaxOverAvg")

    missing = [n for n,v in {
        "Story": col_story,
        "OutputCase": col_case,
        "Direction": col_dir,
        "Max Drift": col_max,
        "Avg Drift": col_avg,
        "Ratio": col_ratio
    }.items() if v is None]
    if missing:
        raise RuntimeError(
            f"Missing columns in '{TABLE_KEY}': {missing}.\n"
            f"Available: {list(df_raw.columns)}"
        )

    tmp = df_raw.copy()
    tmp[col_case] = tmp[col_case].astype(str).str.strip()
    tmp[col_dir]  = tmp[col_dir].astype(str).str.strip()

    m = (tmp[col_case].str.lower() == str(output_case).lower().strip()) & \
        (tmp[col_dir].str.upper() == str(direction).upper().strip())

    df_f = tmp.loc[m, [col_story, col_case, col_dir, col_max, col_avg, col_ratio]].copy()
    df_f.rename(columns={
        col_story: "Story",
        col_case: "Output Case",
        col_dir: "Direction",
        col_max: "Max Drift",
        col_avg: "Avg Drift",
        col_ratio: "Ratio"
    }, inplace=True)

    # Convert to numeric and scale to mm (only Max/Avg)
    df_f["Max Drift"] = pd.to_numeric(df_f["Max Drift"], errors="coerce") * float(drift_scale)
    df_f["Avg Drift"] = pd.to_numeric(df_f["Avg Drift"], errors="coerce") * float(drift_scale)
    df_f["Ratio"]     = pd.to_numeric(df_f["Ratio"], errors="coerce")

    df_f = df_f.where(pd.notnull(df_f), None)
    return df_f


def write_blocks_to_excel_with_retry(path, sheet_name, blocks, start_row=4, start_col=1,
                                     font_name="Calibri", font_size=9,
                                     max_retries=5, wait_sec=2):
    """
    Write consecutive blocks to Excel:
    - Block 1 starts at start_row
    - Block 2 starts immediately after Block 1
    - etc.
    No headers are written. Calibri 9 font applied to all written cells.
    Retries if the file is locked (e.g. open in Excel or syncing via OneDrive).
    """
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")

    cols_needed = ["Story", "Output Case", "Direction", "Max Drift", "Avg Drift", "Ratio"]
    font = Font(name=font_name, size=font_size)

    def _do_write(wb_path):
        wb = load_workbook(wb_path)
        ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.create_sheet(sheet_name)

        r0 = start_row
        for b in blocks:
            dfb = b["df"]
            for c in cols_needed:
                if c not in dfb.columns:
                    raise RuntimeError(f"Block '{b['label']}' missing column '{c}'.")
            dfw = dfb[cols_needed].copy()

            for i, row in enumerate(dfw.itertuples(index=False), start=0):
                r = r0 + i
                for j, val in enumerate(row, start=0):
                    c = start_col + j
                    cell = ws.cell(row=r, column=c, value=val)
                    cell.font = font

            r0 += len(dfw)

        wb.save(wb_path)
        return r0

    last_err = None
    for attempt in range(1, max_retries + 1):
        try:
            next_free = _do_write(path)
            print(f"✓ Written to sheet '{sheet_name}'. Next free row: {next_free}.")
            return
        except PermissionError as e:
            last_err = e
            if attempt == 1:
                print("⚠️  File is locked (Excel/OneDrive). Retrying…")
            time.sleep(wait_sec)

    out_copy = path.with_name(path.stem + "_OUTPUT.xlsx")
    print(f"❌ Could not write directly. Saving to copy: {out_copy.name}")
    shutil.copy2(path, out_copy)
    try:
        next_free = _do_write(out_copy)
        print(f"✓ Written to copy. Close the original and replace it manually.")
    except Exception as ex:
        raise RuntimeError(f"Could not write to copy either: {ex}") from last_err


def main():
    print("=" * 80)
    print(f"  ETABS → '{TABLE_KEY}' → sismox/X + sismoy/Y → Excel (mm)")
    print("=" * 80)

    ETABSObject = comtypes.client.GetActiveObject("CSI.ETABS.API.ETABSObject")
    SapModel = ETABSObject.SapModel

    df_raw = get_table_df(SapModel, TABLE_KEY)

    blocks_to_write = []
    for cfg in BLOCKS:
        oc = cfg["output_case"]
        dr = cfg["direction"]
        df_out = filter_and_select(df_raw, output_case=oc, direction=dr, drift_scale=DRIFT_SCALE)

        if df_out.empty:
            print(f"⚠️  No rows for OutputCase='{oc}' and Direction='{dr}'.")
        else:
            print(f"✓ {oc}/{dr}: {len(df_out)} rows (Max/Avg in mm)")
            blocks_to_write.append({"label": f"{oc}/{dr}", "df": df_out})

    if not blocks_to_write:
        print("❌ No data to write (both blocks empty).")
        return

    print(f"\n→ File : {EXCEL_PATH}")
    print(f"→ Sheet: {DEST_SHEET} | Start: A{START_ROW} | Font: {FONT_NAME} {FONT_SIZE}")

    write_blocks_to_excel_with_retry(
        EXCEL_PATH, DEST_SHEET, blocks_to_write,
        start_row=START_ROW, start_col=START_COL,
        font_name=FONT_NAME, font_size=FONT_SIZE
    )

    print("✓ Process complete.")


if __name__ == "__main__":
    main()
