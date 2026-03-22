import re
import time
import comtypes.client
import pandas as pd
from pathlib import Path
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ========= CONFIGURA AQUÍ =========
TARGET_CASES = ["dead", "live", "sx", "sy", "lr","wx","wy"]   # matching case-insensitive
OUTPUT_FILE  = "reaccionesJoints.xlsx"               # se guarda junto al script
COORD_TABLE  = "Point Coordinates"                   # fallback: "Joint Coordinates"
REACT_TABLE  = "Joint Reactions"
BASE_STORY   = "N+4.00"   # Nombre exacto del nivel base en ETABS (None = auto-detectar)
# ==================================

try:
    SCRIPT_DIR = Path(__file__).parent
except NameError:
    SCRIPT_DIR = Path.cwd()  # Jupyter / IPython: usar directorio de trabajo actual


# ---------------------------------------------------------------------------
# Helpers reutilizados del proyecto
# ---------------------------------------------------------------------------

def normalize_gettable_return(ret):
    """Normaliza GetTableForDisplayArray a (fields, nrec, data)."""
    if not isinstance(ret, (list, tuple)):
        raise RuntimeError("Retorno inesperado de GetTableForDisplayArray.")
    # Formato [GroupName, TableVersion, Fields, NumRec, Data, ...]
    if len(ret) >= 5 and isinstance(ret[2], (list, tuple)) and isinstance(ret[3], int):
        return list(ret[2]), int(ret[3]), list(ret[4])
    # Formato [Fields, NumRec, Data, ...]
    if len(ret) >= 3 and isinstance(ret[0], (list, tuple)) and isinstance(ret[1], int):
        return list(ret[0]), int(ret[1]), list(ret[2])
    raise RuntimeError(f"Formato de retorno no reconocido (len={len(ret)}).")


def to_dataframe(fields, nrec, data):
    ncol = len(fields)
    rows = [data[i * ncol:(i + 1) * ncol] for i in range(nrec)]
    return pd.DataFrame(rows, columns=fields)


def pick_column(cols, *candidates):
    """Devuelve el nombre real de la primera columna candidata que exista (case/space-insensitive)."""
    norm = {c.lower().replace(" ", ""): c for c in cols}
    for cand in candidates:
        key = cand.lower().replace(" ", "")
        if key in norm:
            return norm[key]
    return None


# ---------------------------------------------------------------------------
# Base-story detection
# ---------------------------------------------------------------------------

def parse_elev(label):
    """Extrae el primer valor numérico de un nombre de story (e.g. 'N+2.75' → 2.75)."""
    s = str(label).replace(",", ".")
    m = re.search(r'([+-]?\d+(?:\.\d+)?)', s)
    return float(m.group(1)) if m else None


def get_base_story(SapModel, df_react=None):
    """
    Devuelve el nombre del story base donde están las reacciones de apoyo.

    Si BASE_STORY está definido en los parámetros, lo usa directamente
    (validando que exista en la tabla de reacciones si se pasa df_react).

    Si BASE_STORY es None, auto-detecta: ETABS no incluye 'Base' en
    GetStories_2() porque es un nivel especial; en ese caso se busca
    en los stories de la tabla de reacciones directamente.
    """
    if BASE_STORY is not None:
        # Usar el valor configurado; solo verificar que aparezca en la tabla
        if df_react is not None:
            col_story = pick_column(df_react.columns, "Story")
            if col_story and BASE_STORY not in df_react[col_story].values:
                available = sorted(df_react[col_story].unique().tolist())
                raise RuntimeError(
                    f"BASE_STORY='{BASE_STORY}' no aparece en la tabla '{REACT_TABLE}'. "
                    f"Stories disponibles: {available}"
                )
        print(f"   Story base (configurado): '{BASE_STORY}'")
        return BASE_STORY

    # Auto-detección: GetStories_2() no devuelve el nivel Base de ETABS,
    # así que buscamos en la propia tabla de reacciones.
    if df_react is not None:
        col_story = pick_column(df_react.columns, "Story")
        if col_story:
            stories_react = sorted(df_react[col_story].unique().tolist())
            print(f"   Stories en tabla reacciones: {stories_react}")
            # Buscar nombre explícito primero
            base_keywords = ("base", "cimentacion", "cimentación", "foundation")
            for s in stories_react:
                if str(s).lower().strip() in base_keywords:
                    print(f"   Story base (auto-detectado por nombre): '{s}'")
                    return s
            # Mínima elevación parseada del nombre
            pairs = [(parse_elev(s), s) for s in stories_react]
            valid = [(e, s) for e, s in pairs if e is not None]
            if valid:
                result = min(valid, key=lambda x: x[0])[1]
                print(f"   Story base (auto-detectado por elevación mínima): '{result}'")
                return result

    raise RuntimeError(
        "No se pudo determinar el story base automáticamente. "
        "Define BASE_STORY en los parámetros del script (p.ej. BASE_STORY = 'Base')."
    )


# ---------------------------------------------------------------------------
# Excel writer
# ---------------------------------------------------------------------------

HEADER_FILL  = PatternFill("solid", fgColor="D9D9D9")
HEADER_FONT  = Font(name="Calibri", size=9, bold=True)
CELL_FONT    = Font(name="Calibri", size=9)
NUM_COLS     = {"FX", "FY", "FZ", "MX", "MY", "MZ", "X", "Y"}
NUM_FORMAT   = "0.0000"


def write_dataframe_sheet(ws, df):
    """Escribe un DataFrame en la hoja activa con formato estándar del proyecto."""
    headers = list(df.columns)

    # Cabecera
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Datos
    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        for col_idx, (header, value) in enumerate(zip(headers, row), start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = CELL_FONT
            if header in NUM_COLS:
                cell.alignment = Alignment(horizontal="center")
                cell.number_format = NUM_FORMAT
            else:
                cell.alignment = Alignment(horizontal="left")

    # Anchos de columna automáticos (estimados)
    col_widths = {"Label": 10, "OutputCase": 16, "X": 12, "Y": 12,
                  "FX": 14, "FY": 14, "FZ": 14, "MX": 14, "MY": 14, "MZ": 14}
    for col_idx, header in enumerate(headers, start=1):
        width = col_widths.get(header, max(len(header) + 2, 10))
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # Freeze primera fila
    ws.freeze_panes = "A2"


def save_excel_with_retry(wb, path, max_retries=5, wait_sec=2):
    """Guarda el workbook; reintenta en PermissionError (OneDrive/Excel abierto)."""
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

    # Fallback: guardar con timestamp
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
    print("  ETABS → Joint Reactions (Story Base) → Excel")
    print("=" * 80)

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

    # 4. Extraer tabla Joint Reactions
    print(f"\n4. Extrayendo tabla '{REACT_TABLE}'...")
    ret_r = SapModel.DatabaseTables.GetTableForDisplayArray(REACT_TABLE, [], "")
    fields_r, nrec_r, data_r = normalize_gettable_return(ret_r)
    if nrec_r == 0:
        raise RuntimeError(
            f"La tabla '{REACT_TABLE}' está vacía. "
            "Verifica que el análisis esté corrido y que hay apoyos en el modelo."
        )
    print(f"   ✓ {nrec_r} registros | Campos: {fields_r}")

    df_react = to_dataframe(fields_r, nrec_r, data_r)

    # 3b. Ahora que tenemos la tabla, resolvemos el story base
    # (se hace aquí porque 'Base' no aparece en Story.GetStories_2())
    print("\n3. Identificando story base...")
    base_story = get_base_story(SapModel, df_react=df_react)
    print(f"   ✓ Story base: '{base_story}'")

    # Identificar columnas con pick_column (robusto a variantes de nombre)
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

    print(f"   Columnas identificadas → Label='{col_label}', UniqueName='{col_unique}', "
          f"OutputCase='{col_case}', FX='{col_fx}'")

    missing = {n: v for n, v in {
        "Story": col_story, "Label": col_label,
        "OutputCase": col_case, "FX": col_fx, "FY": col_fy, "FZ": col_fz
    }.items() if v is None}
    if missing:
        raise RuntimeError(
            f"Faltan columnas requeridas en '{REACT_TABLE}': {list(missing.keys())}. "
            f"Disponibles: {list(df_react.columns)}"
        )

    # Renombrar a nombres estándar; preservar UniqueName como columna separada
    rename_map = {
        col_story: "Story", col_label: "Label", col_case: "OutputCase",
        col_fx: "FX", col_fy: "FY", col_fz: "FZ"
    }
    for src, dst in [(col_mx, "MX"), (col_my, "MY"), (col_mz, "MZ")]:
        if src:
            rename_map[src] = dst
    # Si Label y UniqueName son columnas distintas, preservar UniqueName antes de renombrar
    if col_unique and col_unique != col_label:
        rename_map[col_unique] = "UniqueName"
    df_react = df_react.rename(columns=rename_map)
    # Si no había columna UniqueName separada, usar Label como fallback
    if "UniqueName" not in df_react.columns:
        df_react["UniqueName"] = df_react["Label"]

    # Agregar momentos con cero si no existen en la tabla
    for c in ("MX", "MY", "MZ"):
        if c not in df_react.columns:
            df_react[c] = "0"

    # Filtrar story base
    df_base = df_react[df_react["Story"] == base_story].copy()
    print(f"   ✓ Registros en story '{base_story}': {len(df_base)}")
    if df_base.empty:
        raise RuntimeError(
            f"No hay reacciones para el story '{base_story}'. "
            f"Stories disponibles en la tabla: {sorted(df_react['Story'].unique().tolist())}"
        )

    # Filtrar casos de carga objetivo
    df_base["_case_lower"] = df_base["OutputCase"].str.lower().str.strip()
    df_filtered = df_base[df_base["_case_lower"].isin(TARGET_CASES)].copy()
    df_filtered = df_filtered.drop(columns=["_case_lower"])

    found_cases = sorted(df_filtered["OutputCase"].unique().tolist())
    print(f"   ✓ Casos encontrados: {found_cases}")

    missing_cases = [c for c in TARGET_CASES
                     if c not in [x.lower().strip() for x in found_cases]]
    if missing_cases:
        print(f"   ⚠️ Casos no encontrados en el modelo (se omiten): {missing_cases}")

    if df_filtered.empty:
        raise RuntimeError(
            f"Ningún caso de TARGET_CASES encontrado. "
            f"TARGET_CASES={TARGET_CASES}. "
            f"Casos en modelo: {sorted(df_base['OutputCase'].unique().tolist())}"
        )

    # Convertir a float
    for c in ("FX", "FY", "FZ", "MX", "MY", "MZ"):
        df_filtered[c] = pd.to_numeric(df_filtered[c], errors="coerce").fillna(0.0)

    # 5. Extraer coordenadas
    # Estrategia: intentar tablas DatabaseTables; si retornan vacío usar API directa.
    print(f"\n5. Extrayendo coordenadas...")
    labels_needed = df_filtered["Label"].unique().tolist()
    df_coord_base = None

    # Intento 1 y 2: tablas de base de datos
    for coord_key in (COORD_TABLE, "Joint Coordinates"):
        try:
            ret_c = SapModel.DatabaseTables.GetTableForDisplayArray(coord_key, [], "")
            fields_c, nrec_c, data_c = normalize_gettable_return(ret_c)
            if nrec_c == 0:
                print(f"   ⚠️ Tabla '{coord_key}' devolvió 0 registros — saltando")
                continue
            df_coord = to_dataframe(fields_c, nrec_c, data_c)
            col_c_label = pick_column(df_coord.columns, "Label", "UniqueName", "Joint", "PointName")
            col_c_x     = pick_column(df_coord.columns, "X", "GlobalX", "XCoord", "CoordX")
            col_c_y     = pick_column(df_coord.columns, "Y", "GlobalY", "YCoord", "CoordY")
            if col_c_label and col_c_x and col_c_y:
                df_coord = df_coord.rename(columns={col_c_label: "Label", col_c_x: "X", col_c_y: "Y"})
                # Filtrar solo los labels que necesitamos (puede venir toda la estructura)
                col_c_story = pick_column(df_coord.columns, "Story")
                if col_c_story:
                    df_coord = df_coord.rename(columns={col_c_story: "Story"})
                    df_coord_base = df_coord[df_coord["Story"] == base_story][["Label", "X", "Y"]].copy()
                else:
                    df_coord_base = df_coord[df_coord["Label"].isin(labels_needed)][["Label", "X", "Y"]].copy()
                for c in ("X", "Y"):
                    df_coord_base[c] = pd.to_numeric(df_coord_base[c], errors="coerce")
                print(f"   ✓ Tabla '{coord_key}' — {len(df_coord_base)} joints")
                break
        except Exception as e:
            print(f"   ⚠️ Tabla '{coord_key}' error: {e}")

    # Intento 3: API directa — PointObj (modelo objeto) y PointElm (modelo análisis)
    # Los joints con nombre "~xxxx" son nodos auto-generados por el mesh de muros.
    # PointObj.GetCoordCartesian falla para ellos (retcode=1); hay que usar PointElm.
    if df_coord_base is None or df_coord_base.empty:
        print(f"   → Tablas de coordenadas vacías; usando API directa (PointObj + PointElm)...")

        label_to_unique = (
            df_filtered[["Label", "UniqueName"]]
            .drop_duplicates(subset="Label")
            .set_index("Label")["UniqueName"]
            .to_dict()
        )

        rows_coords = []
        n_obj = 0
        n_elm = 0
        n_fail = 0

        def _try_coord(name, api):
            """Intenta obtener (x,y) de una API dada. Acepta (0,0) como coordenada válida."""
            try:
                res = api.GetCoordCartesian(str(name))
                rc = int(res[-1]) if isinstance(res, (list, tuple)) else 0
                if rc == 0:
                    return float(res[0]), float(res[1])
            except Exception:
                pass
            return None, None

        for label in labels_needed:
            raw_unique = label_to_unique.get(label, label)
            # Si UniqueName es None/NaN (típico de nodos ~xxxx del mesh de muros),
            # usar el Label directamente como nombre de búsqueda.
            unique = label if (raw_unique is None or (isinstance(raw_unique, float) and pd.isna(raw_unique)) or str(raw_unique).strip() in ('', 'None', 'nan')) else str(raw_unique)

            x, y, resolved = None, None, False

            # Intento A: PointObj con UniqueName (caso normal)
            xv, yv = _try_coord(unique, SapModel.PointObj)
            if xv is not None:
                x, y, resolved = xv, yv, True
                n_obj += 1

            # Intento B: PointElm con UniqueName
            # (nodos ~xxxx del mesh automático tienen UniqueName=None → unique=label)
            if not resolved:
                xv, yv = _try_coord(unique, SapModel.PointElm)
                if xv is not None:
                    x, y, resolved = xv, yv, True
                    n_elm += 1

            # Intento C: PointObj/PointElm con Label directamente
            # (casos donde UniqueName apunta a un joint con nombre diferente al label)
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

            if resolved:
                rows_coords.append({"Label": label, "X": x, "Y": y})

        df_coord_base = pd.DataFrame(rows_coords, columns=["Label", "X", "Y"])
        print(f"   ✓ Coordenadas resueltas: {len(rows_coords)} joints "
              f"(PointObj={n_obj}, PointElm={n_elm}, sin resolver={n_fail})")

    if df_coord_base is None or df_coord_base.empty:
        raise RuntimeError(
            "No se pudieron obtener coordenadas por ningún método. "
            "Verifica que el modelo tenga joints con apoyos en el story base."
        )

    print(f"   ✓ Joints con coordenadas: {len(df_coord_base)}")

    # 6. Merge reacciones + coordenadas
    print("\n6. Combinando reacciones y coordenadas...")
    df_final = df_filtered.merge(df_coord_base, on="Label", how="left")
    df_final = df_final[["Label", "X", "Y", "OutputCase", "FX", "FY", "FZ", "MX", "MY", "MZ"]]
    df_final = df_final.sort_values(["Label", "OutputCase"]).reset_index(drop=True)

    n_joints = df_final["Label"].nunique()
    n_cases  = df_final["OutputCase"].nunique()
    n_rows   = len(df_final)
    print(f"   ✓ {n_joints} joints | {n_cases} casos de carga | {n_rows} filas totales")

    coords_null = df_final[["X", "Y"]].isna().any(axis=1).sum()
    if coords_null > 0:
        print(f"   ⚠️ {coords_null} filas sin coordenadas (joints no encontrados en tabla de coords)")

    # 7. Guardar Excel
    out_path = SCRIPT_DIR / OUTPUT_FILE
    print(f"\n7. Guardando Excel → {out_path.name}...")

    wb = Workbook()
    ws = wb.active
    ws.title = "Reactions"
    write_dataframe_sheet(ws, df_final)

    saved_path = save_excel_with_retry(wb, out_path)
    print(f"   ✓ Guardado: {saved_path}")

    # 8. Resumen final
    print("\n" + "=" * 80)
    print("RESUMEN")
    print("=" * 80)
    print(f"  Story base analizado : '{base_story}'")
    print(f"  Joints extraídos     : {n_joints}")
    print(f"  Casos de carga       : {found_cases}")
    print(f"  Filas en Excel       : {n_rows}")
    print(f"  Archivo generado     : {saved_path}")
    print("=" * 80)
    print("✓ PROCESO COMPLETADO")
    print("=" * 80)


if __name__ == "__main__":
    main()
