"""
derivas.py
==========
Extracts Maximum Story Drifts from an open ETABS model.

Filters for seismic cases (sismox / sismoy) in both global directions (X, Y),
computes the maximum drift per floor level, asks whether to include the roof
story, and exports a clean Excel file: MaxStoryDrifts_YYYYMMDD_HHMMSS.xlsx

REQUIREMENTS
------------
  pip install comtypes pandas openpyxl

USAGE
-----
1. Open ETABS and load your model (analysis must be run or will be triggered).
2. Adjust SEISMIC_CASES below if your load case names differ.
3. Run:  python derivas.py
"""

import re
import comtypes.client
import pandas as pd
from datetime import datetime

# ========= CONFIG =========
# Names of your seismic load cases (case-insensitive substring match).
# The script looks for cases whose name contains any of these strings.
SEISMIC_CASE_X = ["sismox", "eqx"]   # cases for X-direction earthquake
SEISMIC_CASE_Y = ["sismoy", "eqy"]   # cases for Y-direction earthquake
# ==========================


def parse_elev(label):
    """Extract first numeric value from a story label (e.g. 'N+2.75' → 2.75)."""
    s = str(label).replace(",", ".")
    m = re.search(r'([+-]?\d+(?:\.\d+)?)', s)
    return float(m.group(1)) if m else None


def obtener_story_drifts():
    """
    Extract Story Drifts from DatabaseTables, filter by seismic cases,
    compute maximum per floor (SX_X, SX_Y, SY_X, SY_Y),
    print summary, ask whether to include the roof story,
    and export a single clean Excel: MaxStoryDrifts_{ts}.xlsx
    """
    try:
        ETABSObject = comtypes.client.GetActiveObject("CSI.ETABS.API.ETABSObject")
        SapModel = ETABSObject.SapModel

        print("=" * 80)
        print("     EXTRACTING STORY DRIFTS (sismox and sismoy — both global axes)")
        print("=" * 80)

        # 1) Check analysis
        print("\n1. CHECKING ANALYSIS...")
        if not SapModel.GetModelIsLocked():
            print("   Running analysis...")
            SapModel.File.Save()
            ret = SapModel.Analyze.RunAnalysis()
            if ret == 0:
                print("   ✓ Analysis complete")
        else:
            print("   ✓ Model already analyzed")

        # 2) Read "Story Drifts" table
        print("\n2. READING STORY DRIFTS TABLE...")
        table_key = 'Story Drifts'
        drift_db = SapModel.DatabaseTables.GetTableForDisplayArray(table_key, [], GroupName='')

        GroupName      = drift_db[0]
        TableVersion   = drift_db[1]
        FieldsKeysIncl = drift_db[2]
        NumberRecords  = drift_db[3]
        TableData      = drift_db[4]

        NosFields = len(FieldsKeysIncl)
        print(f"   ✓ Records: {NumberRecords} | Fields: {NosFields}")
        if NosFields == 0 or NumberRecords == 0:
            print("   ⚠️  Table has no fields or records")
            return False

        # 3) Column indices
        print("\n3. COLUMNS FOUND:")
        for i, f in enumerate(FieldsKeysIncl):
            print(f"   [{i}] {f}")

        def idx(name, *alts):
            for i, f in enumerate(FieldsKeysIncl):
                fs = str(f)
                if fs == name or fs in alts:
                    return i
            return -1

        idx_story      = idx("Story")
        idx_outputcase = idx("OutputCase", "Output Case")
        idx_casetype   = idx("CaseType", "Case Type")
        idx_steptype   = idx("StepType", "Step Type")
        idx_direction  = idx("Direction")
        idx_drift      = idx("Drift")

        if idx_story == -1 or idx_outputcase == -1 or idx_direction == -1 or idx_drift == -1:
            print("   ⚠️  Minimum required columns not found (Story/OutputCase/Direction/Drift).")
            return False

        # 4) Parse rows
        print("\n4. PROCESSING RECORDS...")
        res = []
        for i in range(NumberRecords):
            base = i * NosFields
            story      = TableData[base + idx_story]      if idx_story      != -1 else ""
            outputcase = TableData[base + idx_outputcase] if idx_outputcase != -1 else ""
            casetype   = TableData[base + idx_casetype]   if idx_casetype   != -1 else ""
            steptype   = TableData[base + idx_steptype]   if idx_steptype   != -1 else ""
            direction  = TableData[base + idx_direction]  if idx_direction  != -1 else ""
            drift      = TableData[base + idx_drift]      if idx_drift      != -1 else 0

            dnorm = str(direction).strip().upper()
            if len(dnorm) > 0:
                dnorm = dnorm[0]

            try:
                drift_val = float(drift)
                res.append({
                    "Story": str(story),
                    "OutputCase": str(outputcase),
                    "CaseType": str(casetype),
                    "StepType": str(steptype),
                    "Direction": str(direction),
                    "DirNorm": dnorm,
                    "Drift": drift_val
                })
            except Exception:
                pass

        print(f"   ✓ Rows parsed: {len(res)}")
        if not res:
            print("   ⚠️  No records could be parsed.")
            return False

        df = pd.DataFrame(res)

        # 5) Unique cases
        print("\n5. UNIQUE CASES (preview):")
        casos_unicos = sorted(df["OutputCase"].dropna().unique().tolist())
        for c in casos_unicos[:20]:
            print("   -", c)
        if len(casos_unicos) > 20:
            print(f"   ... and {len(casos_unicos)-20} more")

        # 6) Seismic filter
        print("\n6. FILTERING SEISMIC CASES...")
        is_sism = df["OutputCase"].str.lower().str.contains(r"sismo|seism|eqx|eqy", na=False)
        df_sism = df[is_sism].copy()
        print(f"   ✓ Seismic records: {len(df_sism)}")

        sx_pattern = "|".join(SEISMIC_CASE_X)
        sy_pattern = "|".join(SEISMIC_CASE_Y)

        mask_sx = df_sism["OutputCase"].str.lower().str.contains(sx_pattern, na=False)
        df_sx   = df_sism[mask_sx].copy()

        mask_sy = df_sism["OutputCase"].str.lower().str.contains(sy_pattern, na=False)
        df_sy   = df_sism[mask_sy].copy()

        if df_sx.empty and df_sy.empty:
            print("   ⚠️  No rows matched for sismox or sismoy. Check SEISMIC_CASE_X/Y config.")
            return False

        def max_per_story(df_case, dir_char):
            sub = df_case[df_case["DirNorm"] == dir_char]
            if sub.empty:
                return pd.DataFrame(columns=["Story", "Drift"])
            return sub.groupby("Story", as_index=False)["Drift"].max()

        # 7) Max drift per story — 4 combinations
        print("\n7. COMPUTING MAX DRIFT PER STORY (4 combinations)...")
        df_sx_x = max_per_story(df_sx, "X")
        df_sx_y = max_per_story(df_sx, "Y")
        df_sy_x = max_per_story(df_sy, "X")
        df_sy_y = max_per_story(df_sy, "Y")

        # 8) Merge 4 columns on Story
        all_stories = pd.DataFrame(
            {"Story": sorted(
                set(df_sx_x["Story"]) | set(df_sx_y["Story"]) |
                set(df_sy_x["Story"]) | set(df_sy_y["Story"])
            )}
        )
        df_merged = all_stories
        for sub_df, col in [
            (df_sx_x, "MaxDrift_SX_X"),
            (df_sx_y, "MaxDrift_SX_Y"),
            (df_sy_x, "MaxDrift_SY_X"),
            (df_sy_y, "MaxDrift_SY_Y"),
        ]:
            df_merged = df_merged.merge(
                sub_df.rename(columns={"Drift": col}), on="Story", how="left"
            )
        df_merged = df_merged.fillna(0)

        # 9) Add elevation and sort
        df_merged["Elevation"] = df_merged["Story"].apply(parse_elev)

        numeric_rows     = df_merged[df_merged["Elevation"].notna()].sort_values("Elevation")
        non_numeric_rows = df_merged[df_merged["Elevation"].isna()]   # e.g. ROOF → placed above
        df_merged = pd.concat([numeric_rows, non_numeric_rows], ignore_index=True)

        # 10) Summary table
        cols_print = ["MaxDrift_SX_X", "MaxDrift_SX_Y", "MaxDrift_SY_X", "MaxDrift_SY_Y"]
        header = f"{'Story':<20}" + "".join(f"{c:>16}" for c in cols_print)
        print("\n" + "=" * (20 + 16 * 4))
        print(header)
        print("-" * (20 + 16 * 4))
        for _, row in df_merged.iterrows():
            vals = "".join(f"{row[c]:>16.6f}" for c in cols_print)
            print(f"{row['Story']:<20}{vals}")
        print("=" * (20 + 16 * 4))

        # 11) Interactive: include last story?
        last_story = df_merged.iloc[-1]["Story"]
        ans = input(f"\nInclude last story '{last_story}' in results? [y/n]: ").strip().lower()
        if ans == "n":
            df_merged = df_merged.iloc[:-1].reset_index(drop=True)
            print(f"   → Story '{last_story}' excluded.")
        else:
            print(f"   → Story '{last_story}' included.")

        # 12) Export single clean Excel
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        fn_out = f"MaxStoryDrifts_{ts}.xlsx"
        df_export = df_merged[["Story", "Elevation"] + cols_print]
        df_export.to_excel(fn_out, index=False)
        print(f"\n   ✓ Exported: {fn_out}")

        # 13) Global summary
        print("\n" + "=" * 80)
        print("GLOBAL MAXIMUMS")
        print("=" * 80)
        for col, label in [
            ("MaxDrift_SX_X", "sismox / Global X"),
            ("MaxDrift_SX_Y", "sismox / Global Y"),
            ("MaxDrift_SY_X", "sismoy / Global X"),
            ("MaxDrift_SY_Y", "sismoy / Global Y"),
        ]:
            if col in df_merged.columns and df_merged[col].max() > 0:
                r = df_merged.loc[df_merged[col].idxmax()]
                print(f"  {label} → max drift = {r[col]:.6f} at story {r['Story']}")

        print("\n" + "=" * 80)
        print("✓ PROCESS COMPLETE")
        print("=" * 80)
        return True

    except Exception as e:
        print("\n❌ Error:")
        print("   ", str(e))
        import traceback; traceback.print_exc()
        return False


if __name__ == "__main__":
    print("\nEXTRACTING STORY DRIFTS (sismox→X, sismoy→Y)…\n")
    obtener_story_drifts()
