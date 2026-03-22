import time
import comtypes.client
import pandas as pd
from pathlib import Path
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ============================================================
#  CONFIGURA AQUÍ
# ============================================================
TARGET_STORY  = "Base"          # Nombre exacto del nivel en ETABS
TARGET_LABELS = [               # Labels de los joints que quieres extraer
    "1",
    "2",
    "3",
    "4",
]
TARGET_CASES  = ["dead", "live", "sx", "sy", "lr"]   # case-insensitive
SIGN_FACTOR   = -1              # Multiplica FX/FY/FZ/MX/MY/MZ  (-1 o 1)
OUTPUT_FILE   = "reacciones_filtradas.xlsx"
REACT_TABLE   = "Joint Reactions"
# ============================================================

try:
    SCRIPT_DIR = Path(__file__).parent
except NameError:
    SCRIPT_DIR = Path.cwd()


# ---------------------------------------------------------------------------
# Helpers (reutilizados de script1)
# ---------------------------------------------------------------------------

def normalize_gettable_return(ret):
    if not isinstance(ret, (list, tuple)):
        raise RuntimeError("Retorno inesperado de GetTableForDisplayArray.")
    if len(ret) >= 5 and isinstance(ret[2], (list, tuple)) and isinstance(ret[3], int):
        return list(ret[2]), int(ret[3]), list(ret[4])
    if len(ret) >= 3 and isinstance(ret[0], (list, tuple)) and isinstance(ret[1], int):
        return list(ret[0]), int(ret[1]), list(ret[2])
    raise RuntimeError(f"Formato de retorno no reconocido (len={len(ret)}).")


def to_dataframe(fields, nrec, data):
    ncol = len(fields)
    rows = [data[i * ncol:(i + 1) * ncol] for i in range(nrec)]
    return pd.DataFrame(rows, columns=fields)


def pick_column(cols, *candidates):
    norm = {c.lower().replace(" ", ""): c for c in cols}
    for cand in candidates:
        key = cand.lower().replace(" ", "")
        if key in norm:
            return norm[key]
    return None


# ---------------------------------------------------------------------------
# Excel writer
# ---------------------------------------------------------------------------

HEADER_FILL = PatternFill("solid", fgColor="D9D9D9")
HEADER_FONT = Font(name="Calibri", size=9, bold=True)
CELL_FONT   = Font(name="Calibri", size=9)
NUM_COLS    = {"FX", "FY", "FZ", "MX", "MY", "MZ", "X", "Y"}
NUM_FORMAT  = "0.0000"


def write_dataframe_sheet(ws, df):
    headers = list(df.columns)
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        for col_idx, (header, value) in enumerate(zip(headers, row), start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = CELL_FONT
            if header in NUM_COLS:
                cell.alignment = Alignment(horizontal="center")
                cell.number_format = NUM_FORMAT
            else:
                cell.alignment = Alignment(horizontal="left")

    col_widths = {"Label": 10, "OutputCase": 16, "X": 12, "Y": 12,
                  "FX": 14, "FY": 14, "FZ": 14, "MX": 14, "MY": 14, "MZ": 14}
    for col_idx, header in enumerate(headers, start=1):
        width = col_widths.get(header, max(len(header) + 2, 10))
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"


MAX_TITLE_FILL  = PatternFill("solid", fgColor="BDD7EE")   # azul claro
MAX_TITLE_FONT  = Font(name="Calibri", size=9, bold=True)
MAX_HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")   # azul más suave
MAX_CASE_FILL   = PatternFill("solid", fgColor="F2F2F2")


MAX_TABLE_ORDER = ["dead", "sx", "sy", "live", "lr"]   # orden fijo de filas


def write_max_abs_table(ws, df, start_col):
    """Escribe tabla de máximos absolutos por caso de carga a la derecha."""
    force_cols = ["FX", "FY", "FZ", "MX", "MY", "MZ"]
    # Mantener el case original (con su capitalización del modelo)
    case_map = {c.lower(): c for c in df["OutputCase"].unique()}
    cases_display = [case_map.get(c.lower(), c) for c in MAX_TABLE_ORDER
                     if c.lower() in case_map]

    # Título
    title_cell = ws.cell(row=1, column=start_col, value="MÁXIMOS ABSOLUTOS (todos los joints)")
    title_cell.font = MAX_TITLE_FONT
    title_cell.fill = MAX_TITLE_FILL
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(
        start_row=1, start_column=start_col,
        end_row=1, end_column=start_col + len(force_cols)
    )

    # Fila de encabezados
    header_row = 2
    ws.cell(row=header_row, column=start_col, value="Caso").font = MAX_TITLE_FONT
    ws.cell(row=header_row, column=start_col).fill = MAX_HEADER_FILL
    ws.cell(row=header_row, column=start_col).alignment = Alignment(horizontal="center")
    for j, fc in enumerate(force_cols, start=1):
        c = ws.cell(row=header_row, column=start_col + j, value=fc)
        c.font = MAX_TITLE_FONT
        c.fill = MAX_HEADER_FILL
        c.alignment = Alignment(horizontal="center")

    # Filas de datos
    for i, case_display in enumerate(cases_display, start=1):
        data_row = header_row + i
        df_case = df[df["OutputCase"].str.lower().str.strip() == case_display.lower().strip()]

        case_cell = ws.cell(row=data_row, column=start_col, value=case_display)
        case_cell.font = CELL_FONT
        case_cell.fill = MAX_CASE_FILL
        case_cell.alignment = Alignment(horizontal="left")

        for j, fc in enumerate(force_cols, start=1):
            max_val = df_case[fc].abs().max() if not df_case.empty else 0.0
            sign = -1 if fc == "FZ" else 1
            c = ws.cell(row=data_row, column=start_col + j, value=max_val * sign)
            c.font = CELL_FONT
            c.alignment = Alignment(horizontal="center")
            c.number_format = NUM_FORMAT

    # Anchos de columna para la tabla de máximos
    ws.column_dimensions[get_column_letter(start_col)].width = 14
    for j in range(1, len(force_cols) + 1):
        ws.column_dimensions[get_column_letter(start_col + j)].width = 14


def save_excel_with_retry(wb, path, max_retries=5, wait_sec=2):
    path = Path(path)
    last_err = None
    for attempt in range(1, max_retries + 1):
        try:
            wb.save(path)
            return str(path)
        except PermissionError as e:
            last_err = e
            if attempt == 1:
                print("  ⚠️ Archivo bloqueado (Excel/OneDrive). Reintentando…")
            time.sleep(wait_sec)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_copy = path.with_name(path.stem + f"_{ts}.xlsx")
    print(f"  ❌ No se pudo guardar en '{path.name}'. Guardando en: {out_copy.name}")
    wb.save(out_copy)
    return str(out_copy)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    print("=" * 80)
    print("  ETABS → Joint Reactions (Story + Labels filtrados) → Excel")
    print("=" * 80)
    print(f"\n  Story objetivo  : '{TARGET_STORY}'")
    print(f"  Labels objetivo : {TARGET_LABELS}")
    print(f"  Casos de carga  : {TARGET_CASES}")
    print(f"  Factor de signo : {SIGN_FACTOR}")

    # 1. Conectar a ETABS activo
    print("\n1. Conectando a ETABS...")
    ETABSObject = comtypes.client.GetActiveObject("CSI.ETABS.API.ETABSObject")
    SapModel = ETABSObject.SapModel
    print("   ✓ Conectado")

    # 2. Verificar análisis
    print("\n2. Verificando análisis...")
    if not SapModel.GetModelIsLocked():
        print("   Modelo no analizado. Guardando y corriendo análisis...")
        SapModel.File.Save()
        ret = SapModel.Analyze.RunAnalysis()
        if ret != 0:
            raise RuntimeError(f"RunAnalysis() retornó código de error: {ret}")
        print("   ✓ Análisis completado")
    else:
        print("   ✓ Modelo ya analizado")

    # 3. Extraer tabla Joint Reactions
    print(f"\n3. Extrayendo tabla '{REACT_TABLE}'...")
    ret_r = SapModel.DatabaseTables.GetTableForDisplayArray(REACT_TABLE, [], "")
    fields_r, nrec_r, data_r = normalize_gettable_return(ret_r)
    if nrec_r == 0:
        raise RuntimeError(
            f"La tabla '{REACT_TABLE}' está vacía. "
            "Verifica que el análisis esté corrido y que hay apoyos en el modelo."
        )
    print(f"   ✓ {nrec_r} registros | Campos: {fields_r}")

    df_react = to_dataframe(fields_r, nrec_r, data_r)

    # Identificar columnas
    col_story  = pick_column(df_react.columns, "Story")
    col_label  = pick_column(df_react.columns, "Label", "UniqueName", "Joint", "PointName")
    col_unique = pick_column(df_react.columns, "UniqueName", "Label", "Joint", "PointName")
    col_case   = pick_column(df_react.columns, "OutputCase", "Output Case", "Case", "LoadCase")
    col_fx     = pick_column(df_react.columns, "FX", "Fx", "F1")
    col_fy     = pick_column(df_react.columns, "FY", "Fy", "F2")
    col_fz     = pick_column(df_react.columns, "FZ", "Fz", "F3")
    col_mx     = pick_column(df_react.columns, "MX", "Mx", "M1")
    col_my     = pick_column(df_react.columns, "MY", "My", "M2")
    col_mz     = pick_column(df_react.columns, "MZ", "Mz", "M3")

    missing = {n: v for n, v in {
        "Story": col_story, "Label": col_label,
        "OutputCase": col_case, "FX": col_fx, "FY": col_fy, "FZ": col_fz
    }.items() if v is None}
    if missing:
        raise RuntimeError(
            f"Faltan columnas requeridas en '{REACT_TABLE}': {list(missing.keys())}. "
            f"Disponibles: {list(df_react.columns)}"
        )

    # Renombrar a nombres estándar
    rename_map = {
        col_story: "Story", col_label: "Label", col_case: "OutputCase",
        col_fx: "FX", col_fy: "FY", col_fz: "FZ"
    }
    for src, dst in [(col_mx, "MX"), (col_my, "MY"), (col_mz, "MZ")]:
        if src:
            rename_map[src] = dst
    if col_unique and col_unique != col_label:
        rename_map[col_unique] = "UniqueName"
    df_react = df_react.rename(columns=rename_map)
    if "UniqueName" not in df_react.columns:
        df_react["UniqueName"] = df_react["Label"]
    for c in ("MX", "MY", "MZ"):
        if c not in df_react.columns:
            df_react[c] = "0"

    # 4. Filtrar por story
    print(f"\n4. Filtrando story '{TARGET_STORY}'...")
    df_story = df_react[df_react["Story"] == TARGET_STORY].copy()
    if df_story.empty:
        available = sorted(df_react["Story"].unique().tolist())
        raise RuntimeError(
            f"Story '{TARGET_STORY}' no encontrado en la tabla de reacciones. "
            f"Stories disponibles: {available}"
        )
    print(f"   ✓ {len(df_story)} registros en story '{TARGET_STORY}'")

    # 5. Filtrar por labels
    print(f"\n5. Filtrando {len(TARGET_LABELS)} labels objetivo...")
    labels_norm = [str(l).strip() for l in TARGET_LABELS]
    df_story["_label_str"] = df_story["Label"].astype(str).str.strip()
    df_labels = df_story[df_story["_label_str"].isin(labels_norm)].copy()
    df_labels = df_labels.drop(columns=["_label_str"])

    found_labels  = sorted(df_labels["Label"].unique().tolist())
    missing_labels = [l for l in labels_norm if l not in [str(x) for x in found_labels]]
    print(f"   ✓ Labels encontrados: {found_labels}")
    if missing_labels:
        print(f"   ⚠️ Labels no encontrados en el modelo (se omiten): {missing_labels}")

    if df_labels.empty:
        raise RuntimeError(
            f"Ningún label de TARGET_LABELS encontrado en story '{TARGET_STORY}'. "
            f"Labels en ese story: {sorted(df_story['Label'].unique().tolist())}"
        )

    # 6. Filtrar casos de carga
    print(f"\n6. Filtrando casos de carga {TARGET_CASES}...")
    df_labels["_case_lower"] = df_labels["OutputCase"].str.lower().str.strip()
    df_filtered = df_labels[df_labels["_case_lower"].isin([c.lower() for c in TARGET_CASES])].copy()
    df_filtered = df_filtered.drop(columns=["_case_lower"])

    found_cases  = sorted(df_filtered["OutputCase"].unique().tolist())
    missing_cases = [c for c in TARGET_CASES
                     if c.lower() not in [x.lower().strip() for x in found_cases]]
    print(f"   ✓ Casos encontrados: {found_cases}")
    if missing_cases:
        print(f"   ⚠️ Casos no encontrados (se omiten): {missing_cases}")

    if df_filtered.empty:
        raise RuntimeError(
            f"Ningún caso de TARGET_CASES encontrado. "
            f"Casos en el modelo: {sorted(df_story['OutputCase'].unique().tolist())}"
        )

    # Convertir a float
    for c in ("FX", "FY", "FZ", "MX", "MY", "MZ"):
        df_filtered[c] = pd.to_numeric(df_filtered[c], errors="coerce").fillna(0.0)

    # 7. Aplicar factor de signo
    if SIGN_FACTOR != 1:
        print(f"\n7. Aplicando SIGN_FACTOR = {SIGN_FACTOR}...")
        for c in ("FX", "FY", "FZ", "MX", "MY", "MZ"):
            df_filtered[c] = df_filtered[c] * SIGN_FACTOR
        print("   ✓ Factor aplicado")
    else:
        print(f"\n7. SIGN_FACTOR = 1 → sin cambio de signo")

    # 8. Extraer coordenadas (PointObj → PointElm → Label directo)
    print(f"\n8. Extrayendo coordenadas...")
    labels_needed = df_filtered["Label"].unique().tolist()

    label_to_unique = (
        df_filtered[["Label", "UniqueName"]]
        .drop_duplicates(subset="Label")
        .set_index("Label")["UniqueName"]
        .to_dict()
    )

    def _try_coord(name, api):
        try:
            res = api.GetCoordCartesian(str(name))
            rc = int(res[-1]) if isinstance(res, (list, tuple)) else 0
            if rc == 0:
                return float(res[0]), float(res[1])
        except Exception:
            pass
        return None, None

    rows_coords = []
    n_obj, n_elm, n_fail = 0, 0, 0

    for label in labels_needed:
        raw_unique = label_to_unique.get(label, label)
        unique = label if (
            raw_unique is None
            or (isinstance(raw_unique, float) and pd.isna(raw_unique))
            or str(raw_unique).strip() in ("", "None", "nan")
        ) else str(raw_unique)

        x, y, resolved = None, None, False

        xv, yv = _try_coord(unique, SapModel.PointObj)
        if xv is not None:
            x, y, resolved = xv, yv, True
            n_obj += 1

        if not resolved:
            xv, yv = _try_coord(unique, SapModel.PointElm)
            if xv is not None:
                x, y, resolved = xv, yv, True
                n_elm += 1

        if not resolved and unique != label:
            for api in (SapModel.PointObj, SapModel.PointElm):
                xv, yv = _try_coord(label, api)
                if xv is not None:
                    x, y, resolved = xv, yv, True
                    n_elm += 1
                    break

        if not resolved:
            print(f"   ⚠️ Sin coordenadas: Label={label!r} unique={unique!r}")
            n_fail += 1
        else:
            rows_coords.append({"Label": label, "X": x, "Y": y})

    df_coord = pd.DataFrame(rows_coords, columns=["Label", "X", "Y"])
    print(f"   ✓ Coordenadas resueltas: {len(rows_coords)} "
          f"(PointObj={n_obj}, PointElm={n_elm}, sin resolver={n_fail})")

    # 9. Merge y orden final
    print("\n9. Combinando datos...")
    df_final = df_filtered.merge(df_coord, on="Label", how="left")
    df_final = df_final[["Label", "X", "Y", "OutputCase", "FX", "FY", "FZ", "MX", "MY", "MZ"]]
    df_final = df_final.sort_values(["Label", "OutputCase"]).reset_index(drop=True)

    n_joints = df_final["Label"].nunique()
    n_rows   = len(df_final)
    print(f"   ✓ {n_joints} joints | {len(found_cases)} casos | {n_rows} filas")

    # 10. Guardar Excel
    out_path = SCRIPT_DIR / OUTPUT_FILE
    print(f"\n10. Guardando Excel → {out_path.name}...")

    wb = Workbook()
    ws = wb.active
    ws.title = "Reactions"
    write_dataframe_sheet(ws, df_final)

    # Tabla de máximos absolutos: empieza 2 columnas después del final de la tabla principal
    main_table_cols = len(df_final.columns)   # = 10
    max_table_start = main_table_cols + 2      # columna L (deja una columna vacía de separación)
    write_max_abs_table(ws, df_final, start_col=max_table_start)

    saved_path = save_excel_with_retry(wb, out_path)
    print(f"    ✓ Guardado: {saved_path}")

    # Resumen
    print("\n" + "=" * 80)
    print("RESUMEN")
    print("=" * 80)
    print(f"  Story analizado    : '{TARGET_STORY}'")
    print(f"  Joints extraídos   : {found_labels}")
    print(f"  Casos de carga     : {found_cases}")
    print(f"  Factor de signo    : {SIGN_FACTOR}")
    print(f"  Filas en Excel     : {n_rows}")
    print(f"  Archivo generado   : {saved_path}")
    print("=" * 80)
    print("✓ PROCESO COMPLETADO")
    print("=" * 80)


if __name__ == "__main__":
    main()
