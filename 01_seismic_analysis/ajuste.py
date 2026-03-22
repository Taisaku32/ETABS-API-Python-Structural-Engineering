"""
ajuste.py
=========
Two-part workflow for seismic base shear verification and Response Spectrum
scale factor update in ETABS.

PART 1 — Base Reactions → Excel
    Reads the "Base Reactions" table, aggregates FX, FY, FZ by load case,
    and writes the summed values to specific cells in your seismic analysis
    Excel workbook (columns I, J, K at user-defined rows).

PART 2 — Response Spectrum Scale Factor Update
    Reads scaling factors from specific Excel cells (computed by your
    spreadsheet formulas) and applies them to Response Spectrum load cases
    in ETABS by multiplying the existing Scale Factors.

TYPICAL WORKFLOW
----------------
1. Run the ETABS analysis.
2. Run Part 1  →  base reactions are written to Excel.
3. Excel spreadsheet recalculates the required scale factors.
4. Run Part 2  →  ETABS RS scale factors are updated.
5. Re-run the ETABS analysis with the corrected scale factors.

REQUIREMENTS
------------
  pip install comtypes pandas openpyxl pywin32

USAGE
-----
1. Edit the CONFIG blocks in Part 1 and Part 2.
2. Run:  python ajuste.py
   (Run Part 1 and Part 2 separately by commenting out the other __main__ block,
    or call main_part1() / main_part2() individually from a notebook.)
"""

# ============================================================
#  PART 1 — Base Reactions → Excel
# ============================================================

import comtypes.client
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
import time, shutil

# ========= CONFIG — PART 1 =========
# Full path to your seismic analysis Excel file.
EXCEL_PATH = Path(__file__).parent / "Analisis_Sismico.xlsx"

# None = use the active sheet; or e.g. "Analisis Sismico"
SHEET_NAME = None

# Map each load case name (lowercase) → Excel row where FX/FY/FZ will be written (columns I, J, K).
# Adjust case names and row numbers to match your spreadsheet layout.
# Note: for warehouse/industrial projects the gravity case is often called "masa" instead of "dead".
CASE_ROW_MAP = {
    "dead":   23,   # gravity (use "masa" for warehouse/industrial projects)
    "sismox": 24,
    "sismoy": 25,
    "sx":     26,
    "sy":     27,
}
# ===================================


def normalize_gettable_return(ret):
    """Normalize GetTableForDisplayArray return to (fields, nrec, data)."""
    if not isinstance(ret, (list, tuple)):
        raise RuntimeError("Unexpected return from GetTableForDisplayArray.")

    # Most common: [GroupName, TableVersion, Fields, NumRec, Data, ...]
    if len(ret) >= 5 and isinstance(ret[2], (list, tuple)) and isinstance(ret[3], int):
        return list(ret[2]), int(ret[3]), list(ret[4])

    # Alternate: [Fields, NumRec, Data, ...]
    if len(ret) >= 3 and isinstance(ret[0], (list, tuple)) and isinstance(ret[1], int):
        return list(ret[0]), int(ret[1]), list(ret[2])

    raise RuntimeError(f"Unrecognized return format (len={len(ret)}).")


def to_dataframe(fields, nrec, data):
    ncol = len(fields)
    rows = [data[i*ncol:(i+1)*ncol] for i in range(nrec)]
    return pd.DataFrame(rows, columns=fields)


def pick_column(cols, *candidates):
    """Return the real column name for the first matching candidate (case/space-insensitive)."""
    norm = {c.lower().replace(" ", ""): c for c in cols}
    for cand in candidates:
        key = cand.lower().replace(" ", "")
        if key in norm:
            return norm[key]
    return None


def get_base_reactions_agg(SapModel):
    """Get aggregated DataFrame (FX, FY, FZ) summed per load case."""
    key = "Base Reactions"
    ret = SapModel.DatabaseTables.GetTableForDisplayArray(key, [], "")
    fields, nrec, data = normalize_gettable_return(ret)
    if nrec == 0:
        raise RuntimeError("'Base Reactions' table is empty. Run the analysis first.")

    df = to_dataframe(fields, nrec, data)

    col_case = pick_column(df.columns, "OutputCase", "Output Case", "Case")
    col_fx   = pick_column(df.columns, "FX", "Fx")
    col_fy   = pick_column(df.columns, "FY", "Fy")
    col_fz   = pick_column(df.columns, "FZ", "Fz")

    missing = [n for n,v in {"OutputCase":col_case, "FX":col_fx, "FY":col_fy, "FZ":col_fz}.items() if v is None]
    if missing:
        raise RuntimeError(f"Missing columns in 'Base Reactions': {missing}. Available: {list(df.columns)}")

    for c in (col_fx, col_fy, col_fz):
        df[c] = pd.to_numeric(df[c], errors="coerce")

    agg = df.groupby(col_case, as_index=False)[[col_fx, col_fy, col_fz]].sum()
    agg.rename(columns={col_case:"Case", col_fx:"FX", col_fy:"FY", col_fz:"FZ"}, inplace=True)

    return agg


def write_cells_with_retry(path, row, fx, fy, fz, sheet_name=None, max_retries=5, wait_sec=2):
    """
    Write (FX, FY, FZ) to columns I, J, K at the given Excel row.
    Retries on PermissionError (file locked by Excel or OneDrive).
    Falls back to writing a copy if all retries fail.
    """
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")

    last_err = None
    for attempt in range(1, max_retries+1):
        try:
            wb = load_workbook(path)
            ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
            ws[f"I{row}"] = fx
            ws[f"J{row}"] = fy
            ws[f"K{row}"] = fz
            wb.save(path)
            print(f"  ✓ Written row {row} → (I,J,K)=({fx:.4f}, {fy:.4f}, {fz:.4f})")
            return
        except PermissionError as e:
            last_err = e
            if attempt == 1:
                print("  ⚠️  File locked (Excel/OneDrive). Retrying…")
            time.sleep(wait_sec)

    out_copy = path.with_name(path.stem + "_OUTPUT.xlsx")
    print(f"  ❌ Could not write directly. Saving to copy: {out_copy.name}")
    try:
        shutil.copy2(path, out_copy)
        wb = load_workbook(out_copy)
        ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
        ws[f"I{row}"] = fx
        ws[f"J{row}"] = fy
        ws[f"K{row}"] = fz
        wb.save(out_copy)
        print("  ✓ Written to copy. Close the original and replace it manually with the copy.")
    except Exception as ex:
        raise RuntimeError(f"Could not write to copy either: {ex}") from last_err


def main_part1():
    print("="*80)
    print("  PART 1: ETABS → Base Reactions → (FX, FY, FZ) → Excel")
    print("="*80)

    ETABSObject = comtypes.client.GetActiveObject("CSI.ETABS.API.ETABSObject")
    SapModel = ETABSObject.SapModel

    agg = get_base_reactions_agg(SapModel)

    case_vals = {
        str(r["Case"]).strip().lower(): (float(r["FX"]), float(r["FY"]), float(r["FZ"]))
        for _, r in agg.iterrows()
    }

    print("\nCases found (summed):")
    for k, (fx, fy, fz) in case_vals.items():
        print(f"  - {k}: FX={fx:.4f}, FY={fy:.4f}, FZ={fz:.4f}")

    print(f"\nWriting to: {EXCEL_PATH}")
    for case_key, row in CASE_ROW_MAP.items():
        if case_key in case_vals:
            fx, fy, fz = case_vals[case_key]
            write_cells_with_retry(EXCEL_PATH, row, fx, fy, fz, sheet_name=SHEET_NAME)
        else:
            print(f"  ⚠️  Case '{case_key}' not found in table; skipping row {row}.")

    print("\n✓ Part 1 complete.")


# ============================================================
#  PART 2 — Response Spectrum Scale Factor Update
# ============================================================

# ========= CONFIG — PART 2 =========
# Map each Response Spectrum case name → Excel cell containing the scale factor.
# Adjust case names and cell addresses to match your spreadsheet.
CASE_TO_CELL = {
    "sismox": "F25",
    "sismoy": "F26",
    "sx":     "F27",
    "sy":     "F28",
}

# If a Scale Factor in ETABS is 0 or None, it is set to this value before multiplying.
DEFAULT_SCALE = 1000.0
# ===================================


def read_cell_value_win32(path, cell_addr, sheet_name=None):
    """
    Read a computed cell value (even from formulas) via Excel COM (win32com).
    This forces Excel to fully recalculate before reading the value.
    """
    import pythoncom
    import win32com.client as win32

    pythoncom.CoInitialize()
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"Excel file not found: {path}")

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(path), ReadOnly=True)
        ws = wb.ActiveSheet if (sheet_name is None) else wb.Worksheets(sheet_name)
        try:
            excel.Calculation = -4105  # xlCalculationAutomatic
        except Exception:
            pass
        try:
            excel.CalculateFullRebuild()
        except Exception:
            try:
                excel.CalculateFull()
            except Exception:
                pass
        rng = ws.Range(cell_addr)
        val = rng.Value2
        if val is None:
            val = rng.Value
        if isinstance(val, (tuple, list)):
            val = val[0] if val else None
        if val is None:
            raise RuntimeError(f"Cell {cell_addr} is empty or could not be evaluated.")
        try:
            return float(val)
        except Exception:
            return float(str(val).strip())
    finally:
        try:
            wb.Close(SaveChanges=False)
        except Exception:
            pass
        excel.Quit()


def get_exact_case_name(SapModel, target_name_ci):
    """Return the exact case name in ETABS (case-insensitive lookup), or None."""
    ret = SapModel.LoadCases.GetNameList()
    names = None
    for item in ret:
        if isinstance(item, (list, tuple)) and item and isinstance(item[0], str):
            names = list(item)
            break
    if not names:
        return None
    for nm in names:
        if nm.lower().strip() == target_name_ci.lower().strip():
            return nm
    return None


def parse_getloads_response_spectrum(ret_full):
    """
    Parse ResponseSpectrum.GetLoads(name) return value.

    Typical ETABS structure (7 elements):
      [0] NumberLoads (int)
      [1] LoadNames[]         (str)   e.g. 'U1','U2','U3','Accel'
      [2] Functions[]         (str)   e.g. 'ASCE7 Sds'
      [3] ScaleFactors[]      (float)
      [4] CoordinateSystems[] (str)   e.g. 'Global'
      [5] Angles[]            (float)
      [6] retCode             (int)

    Returns: (loadNames, functions, scaleFactors, coordSys, angles)
    """
    if not isinstance(ret_full, (list, tuple)) or len(ret_full) < 6:
        raise RuntimeError("GetLoads(Response Spectrum): unexpected return.")

    try:
        number    = ret_full[0]
        loadNames = list(ret_full[1])
        functions = list(ret_full[2])
        scales    = list(ret_full[3])
        coordSys  = list(ret_full[4])
        angles    = list(ret_full[5])
    except Exception as e:
        raise RuntimeError(f"Could not unpack GetLoads(Response Spectrum): {e}")

    n = int(number)
    if not (len(loadNames) == len(functions) == len(scales) == len(coordSys) == len(angles) == n):
        raise RuntimeError(
            f"Inconsistent lengths in GetLoads: "
            f"n={n}, len(Name)={len(loadNames)}, len(Func)={len(functions)}, "
            f"len(Scale)={len(scales)}, len(CS)={len(coordSys)}, len(Ang)={len(angles)}"
        )

    loadNames = [str(x) for x in loadNames]
    functions = [str(x) for x in functions]
    coordSys  = [str(x) for x in coordSys]

    def to_float(v):
        try: return float(v)
        except Exception: return 0.0

    scales = [to_float(x) for x in scales]
    angles = [to_float(x) for x in angles]

    return loadNames, functions, scales, coordSys, angles


def update_response_spectrum_case(SapModel, case_name_exact, factor, default_scale=1000.0):
    """
    Update Scale Factors for a Response Spectrum case:
      - If Scale = 0 / None → set to `default_scale` first
      - Then multiply all Scale values by `factor`
      - Uses the full SetLoads signature: (n, Names, Functions, Scales, CoordSys, Angles)
    """
    RS = SapModel.LoadCases.ResponseSpectrum

    ret = RS.GetLoads(case_name_exact)
    loadNames, functions, scaleFactors, coordSys, angles = parse_getloads_response_spectrum(ret)
    n = len(scaleFactors)
    if n == 0:
        raise RuntimeError("GetLoads(Response Spectrum): no rows in Loads Applied.")

    print("\n" + "="*90)
    print(f"CURRENT LOADS APPLIED for '{case_name_exact}':")
    print("="*90)
    print(f"{'#':<5} {'Name':<10} {'Function':<28} {'CoordSys':<10} {'Angle':<8} {'Scale':<12}")
    print("-"*90)
    for i in range(n):
        print(f"{i:<5} {loadNames[i]:<10} {functions[i]:<28} {coordSys[i]:<10} {angles[i]:<8.2f} {scaleFactors[i]:<12.6f}")

    # New Scale Factors
    new_scales = []
    for sc in scaleFactors:
        val = float(sc) if sc not in (None, "") else 0.0
        if val == 0.0:
            val = float(default_scale)
        new_scales.append(val * float(factor))

    print(f"\n→ Applying SetLoads with factor={factor} and default_scale={default_scale} …")
    RS.SetLoads(
        case_name_exact,
        int(n),
        tuple(loadNames),
        tuple(functions),
        tuple(new_scales),
        tuple(coordSys),
        tuple(angles)
    )

    # Verify
    ret2 = RS.GetLoads(case_name_exact)
    ln2, fn2, sc2, cs2, ang2 = parse_getloads_response_spectrum(ret2)

    print("\n" + "="*110)
    print(f"UPDATED LOADS APPLIED for '{case_name_exact}':")
    print("="*110)
    print(f"{'#':<5} {'Name':<10} {'Function':<28} {'Scale(Old)':<15} {'Scale(New)':<15} {'Δ':<12}")
    print("-"*110)
    for i in range(n):
        delta = float(sc2[i]) - float(new_scales[i])
        ok = "✓" if abs(delta) < 1e-6 else "⚠️"
        print(f"{i:<5} {ln2[i]:<10} {fn2[i]:<28} {scaleFactors[i]:<15.6f} {sc2[i]:<15.6f} {ok} {delta:<12.6f}")


def main_part2():
    print("=" * 80)
    print("  PART 2: Response Spectrum Scale Factor Update")
    print("=" * 80)

    ETABSObject = comtypes.client.GetActiveObject("CSI.ETABS.API.ETABSObject")
    SapModel = ETABSObject.SapModel
    try:
        if SapModel.GetModelIsLocked():
            SapModel.SetModelIsLocked(False)
        print("✓ Model unlocked.")
    except Exception as e:
        print(f"⚠️  Could not unlock model: {e}")

    for case_name, cell in CASE_TO_CELL.items():
        print("\n" + "-"*80)
        print(f"→ Case: '{case_name}'  |  Scale factor cell: {cell}")

        try:
            factor = read_cell_value_win32(EXCEL_PATH, cell, sheet_name=SHEET_NAME)
            print(f"  ✓ Factor read from {cell}: {factor}")
        except Exception as e:
            print(f"  ✗ Could not read factor from {cell}: {e}")
            continue

        exact = get_exact_case_name(SapModel, case_name)
        if not exact:
            print(f"  ✗ Load case '{case_name}' not found in model. Skipping…")
            continue
        print(f"  → Updating case: {exact}")

        try:
            update_response_spectrum_case(SapModel, exact, factor, default_scale=DEFAULT_SCALE)
        except Exception as e:
            print(f"  ✗ Error updating '{exact}': {e}")
            continue

    try:
        SapModel.File.Save()
        print("\n✓ Model saved with new Scale Factors.")
    except Exception:
        print("\n⚠️  Could not save model (check permissions).")

    print("\n" + "=" * 80)
    print("✓ PART 2 COMPLETE")
    print("=" * 80)


if __name__ == "__main__":
    # Run both parts sequentially.
    # To run only one part, comment out the other call.
    main_part1()
    main_part2()
