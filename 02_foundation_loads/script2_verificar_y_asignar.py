import comtypes.client
import pandas as pd
from pathlib import Path

# ========= CONFIGURA AQUÍ =========
EXCEL_PATH    = "reaccionesJoints.xlsx"   # relativo al directorio del script
TARGET_STORY  = "N+4.00"                  # story del modelo destino donde asignar
COORD_TABLE   = "Point Coordinates"       # fallback: "Joint Coordinates"
TOLERANCE_M   = 0.001                     # metros — tolerancia XY de comparación
REPLACE_LOADS = True                      # True = reemplazar cargas existentes
GLOBAL_CSYS   = "Global"
SIGN_FACTOR   = -1.0                      # reacciones ETABS → cargas cimentación: signo invertido

# Casos que se asignarán (deben coincidir con OUTPUT_FILE del script 1)
TARGET_CASES  = ["dead", "live", "sx", "sy", "lr","wx","wy"]

# Tipo de load pattern a crear si no existe en el modelo destino.
# Valores eLoadPatternType: Dead=1, SuperDead=2, Live=3, ReduceLive=4,
#                           Quake/Seismic=5, Wind=6, Snow=7, Other=8
PATTERN_TYPES = {
    "dead": 1,   # Dead
    "live": 3,   # Live
    "sx":   5,   # Seismic
    "sy":   5,   # Seismic
    "lr":   4, 
    "wx":   6,
    "wy":   6,   
}
# ==================================

try:
    SCRIPT_DIR = Path(__file__).parent
except NameError:
    SCRIPT_DIR = Path.cwd()  # Jupyter / IPython: usar directorio de trabajo actual


# ---------------------------------------------------------------------------
# Helpers (mismos del proyecto)
# ---------------------------------------------------------------------------

def normalize_gettable_return(ret):
    """Normaliza GetTableForDisplayArray a (fields, nrec, data)."""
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
    """Devuelve el nombre real de la primera columna candidata (case/space-insensitive)."""
    norm = {c.lower().replace(" ", ""): c for c in cols}
    for cand in candidates:
        key = cand.lower().replace(" ", "")
        if key in norm:
            return norm[key]
    return None


def get_exact_pattern_name(SapModel, target_ci):
    """
    Devuelve el nombre exacto del load pattern (case-insensitive) o None.
    Usa LoadPatterns.GetNameList() (patrones, no casos).
    """
    try:
        ret = SapModel.LoadPatterns.GetNameList()
        names = None
        # ret puede ser (n, [names], retcode) o ([names], n, retcode) etc.
        for item in ret:
            if isinstance(item, (list, tuple)) and item and isinstance(item[0], str):
                names = list(item)
                break
        if not names:
            # Intentar formato alternativo: primer elemento int, segundo list
            if len(ret) > 1 and isinstance(ret[1], (list, tuple)):
                names = list(ret[1])
        if not names:
            return None
        for nm in names:
            if str(nm).lower().strip() == target_ci.lower().strip():
                return str(nm)
        return None
    except Exception as e:
        print(f"   ⚠️ Error obteniendo LoadPatterns: {e}")
        return None


# ---------------------------------------------------------------------------
# FASE A: Validación de coordenadas
# ---------------------------------------------------------------------------

def _get_story_elevation(SapModel, story_name):
    """
    Devuelve la elevación Z (float, metros) del story indicado.
    Usa Story.GetElevation(); lanza RuntimeError si no lo encuentra.
    """
    try:
        ret = SapModel.Story.GetElevation(story_name)
        # ret = [elevation, retcode]
        if isinstance(ret, (list, tuple)):
            retcode = int(ret[-1])
            elev    = float(ret[0])
        else:
            retcode = 0
            elev    = float(ret)
        if retcode != 0:
            raise RuntimeError(f"Story.GetElevation('{story_name}') retornó {retcode}")
        return elev
    except Exception as e:
        raise RuntimeError(
            f"No se pudo obtener la elevación del story '{story_name}': {e}\n"
            "Verifica que TARGET_STORY coincida exactamente con el nombre del nivel en ETABS."
        )


def _get_all_joint_coords(SapModel, story=None):
    """
    Devuelve DataFrame con joints del modelo activo: columnas UniqueName, X, Y.
    Si se indica `story`, filtra por la elevación Z de ese nivel
    (usa Story.GetElevation() + tolerancia de 1 mm en Z).
    """
    z_target  = None
    z_tol     = 0.001   # 1 mm en Z para filtrar joints del story

    if story:
        z_target = _get_story_elevation(SapModel, story)

    ret_nl = SapModel.PointObj.GetNameList()
    all_names = None
    for item in ret_nl:
        if isinstance(item, (list, tuple)) and item and isinstance(item[0], str):
            all_names = list(item)
            break
    if all_names is None:
        for item in ret_nl:
            if isinstance(item, (list, tuple)) and len(item) > 0:
                all_names = [str(v) for v in item]
                break
    if not all_names:
        raise RuntimeError("PointObj.GetNameList() no devolvió nombres de joints")

    rows = []
    for unique in all_names:
        try:
            res = SapModel.PointObj.GetCoordCartesian(unique)
            x = float(res[0])
            y = float(res[1])
            z = float(res[2])
            if z_target is not None and abs(z - z_target) > z_tol:
                continue
            rows.append({"UniqueName": unique, "X": x, "Y": y})
        except Exception:
            continue
    return pd.DataFrame(rows)


def _create_joint_at(SapModel, x, y, z=0.0):
    """
    Crea un joint en las coordenadas (x, y, z) y devuelve su nombre único.
    Usa PointObj.AddCartesian(); el modelo debe estar desbloqueado.
    """
    try:
        if SapModel.GetModelIsLocked():
            SapModel.SetModelIsLocked(False)
        ret = SapModel.PointObj.AddCartesian(x, y, z)
        # ret puede ser (name, retcode) o [name, retcode]
        if isinstance(ret, (list, tuple)) and len(ret) >= 2:
            new_name = str(ret[0])
            retcode  = int(ret[-1])
        else:
            new_name = str(ret)
            retcode  = 0
        if retcode != 0:
            raise RuntimeError(f"AddCartesian retornó {retcode}")
        return new_name
    except Exception as e:
        raise RuntimeError(f"No se pudo crear joint en ({x},{y},{z}): {e}")


def fase_a_validar(SapModel, df_excel):
    """
    Verifica que cada joint del Excel exista en el modelo destino con
    coordenadas XY dentro de TOLERANCE_M.

    Si un joint del Excel NO tiene match dentro de la tolerancia, se crea
    automáticamente en esas coordenadas (XY del Excel, Z=0) en el modelo
    destino, en lugar de abortar.

    Retorna un DataFrame con columnas:
        ExcelLabel, UniqueName_modelo2, X, Y
    que se usa en Fase B para la asignación.
    """
    print(f"\n--- FASE A: Validación de coordenadas ---")
    print(f"   Tolerancia XY: {TOLERANCE_M} m")

    # Obtener elevación Z del story destino para crear joints a la altura correcta
    story_z = _get_story_elevation(SapModel, TARGET_STORY)
    print(f"   Elevación de '{TARGET_STORY}': Z={story_z:.4f} m")

    # Obtener todos los joints del modelo 2 con sus coordenadas
    print(f"   Obteniendo joints del modelo destino (story='{TARGET_STORY}')...")
    df_all = _get_all_joint_coords(SapModel, story=TARGET_STORY)
    print(f"   ✓ Joints en story '{TARGET_STORY}': {len(df_all)}")

    if df_all.empty:
        raise RuntimeError("No se encontraron joints en el modelo destino.")

    # Joints únicos del Excel (una fila por label, con sus coords del modelo origen)
    joints_excel = (
        df_excel[["Label", "X", "Y"]]
        .drop_duplicates(subset="Label")
        .copy()
    )
    print(f"   Joints en Excel (a asignar): {len(joints_excel)}")

    # Matching por coordenadas XY: para cada joint del Excel buscar el más
    # cercano en el modelo destino; si la distancia > TOLERANCE_M se crea el joint.
    matched      = []   # {"ExcelLabel", "UniqueName_modelo2", "X", "Y"}
    auto_created = []   # joints creados automáticamente

    modelo_xy = df_all[["UniqueName", "X", "Y"]].copy()

    for _, ex_row in joints_excel.iterrows():
        ex_label = str(ex_row["Label"])
        ex_x     = float(ex_row["X"])
        ex_y     = float(ex_row["Y"])

        # Distancia euclidiana XY a todos los joints del modelo
        dx = (modelo_xy["X"] - ex_x).abs()
        dy = (modelo_xy["Y"] - ex_y).abs()
        dist = (dx**2 + dy**2) ** 0.5

        idx_min  = dist.idxmin()
        min_dist = dist[idx_min]
        best     = modelo_xy.loc[idx_min]

        if min_dist > TOLERANCE_M:
            # Crear joint automáticamente a la elevación Z de TARGET_STORY
            try:
                new_name = _create_joint_at(SapModel, ex_x, ex_y, z=story_z)
                auto_created.append(
                    f"  CREADO | ExcelLabel='{ex_label}' → UniqueName='{new_name}' "
                    f"en ({ex_x:.4f}, {ex_y:.4f}) "
                    f"[más cercano previo dist={min_dist:.4f} m > tol={TOLERANCE_M}]"
                )
                matched.append({
                    "ExcelLabel":    ex_label,
                    "UniqueName_m2": new_name,
                    "X":             ex_x,
                    "Y":             ex_y,
                })
                # Actualizar modelo_xy para evitar duplicados en siguientes iteraciones
                new_row = pd.DataFrame([{"UniqueName": new_name, "X": ex_x, "Y": ex_y}])
                modelo_xy = pd.concat([modelo_xy, new_row], ignore_index=True)
            except Exception as e:
                raise RuntimeError(
                    f"No se pudo crear joint para ExcelLabel='{ex_label}' "
                    f"en ({ex_x:.4f},{ex_y:.4f}): {e}"
                )
        else:
            matched.append({
                "ExcelLabel":    ex_label,
                "UniqueName_m2": str(best["UniqueName"]),
                "X":             best["X"],
                "Y":             best["Y"],
            })

    if auto_created:
        print(f"\n   ℹ️  {len(auto_created)} joints creados automáticamente:")
        for msg in auto_created:
            print(f"   {msg}")

    df_matched = pd.DataFrame(matched)
    print(f"   ✓ Validación completada — {len(df_matched)} joints "
          f"({len(df_matched) - len(auto_created)} existentes, "
          f"{len(auto_created)} creados) — tolerancia {TOLERANCE_M} m")
    return df_matched


# ---------------------------------------------------------------------------
# FASE B: Asignación de cargas
# ---------------------------------------------------------------------------

def fase_b_asignar(SapModel, df_excel, df_matched):
    """
    Asigna Joint Loads (Force) para cada joint y caso de carga presentes en el Excel.

    Estrategia de agrupación: varios joints del Excel (modelo origen) pueden
    coincidir con el MISMO joint del modelo destino (p.ej. nodo de columna + nodos
    del mesh del muro en la misma ubicación).  En ese caso se SUMAN todas las
    reacciones que convergen al mismo joint destino antes de llamar SetLoadForce,
    evitando que una asignación sobrescriba a la anterior.
    """
    print(f"\n--- FASE B: Asignación de cargas ---")

    # Desbloquear modelo
    try:
        if SapModel.GetModelIsLocked():
            SapModel.SetModelIsLocked(False)
            print("   ✓ Modelo desbloqueado")
        else:
            print("   ✓ Modelo ya desbloqueado")
    except Exception as e:
        print(f"   ⚠️ No se pudo verificar/desbloquear el modelo: {e}")

    # Resolver nombres exactos de load patterns en el modelo destino.
    # Si alguno no existe, se crea automáticamente con el tipo definido en PATTERN_TYPES.
    print("\n   Resolviendo nombres de Load Patterns en modelo destino...")
    pattern_map = {}   # TARGET_CASE_lower → nombre_exacto_en_modelo

    for case_lower in TARGET_CASES:
        exact = get_exact_pattern_name(SapModel, case_lower)
        if exact:
            pattern_map[case_lower] = exact
            print(f"   ✓ '{case_lower}' → '{exact}'")
        else:
            # Crear el load pattern automáticamente
            pat_type = PATTERN_TYPES.get(case_lower, 8)   # 8 = Other si no está en el dict
            ret_add = SapModel.LoadPatterns.Add(case_lower, pat_type, 0.0, False)
            if ret_add == 0:
                pattern_map[case_lower] = case_lower
                type_names = {1:"Dead", 2:"SuperDead", 3:"Live", 4:"ReduceLive",
                              5:"Seismic", 6:"Wind", 7:"Snow", 8:"Other"}
                print(f"   ✚ Creado '{case_lower}' (tipo {type_names.get(pat_type, pat_type)}, "
                      f"SelfWeight=0) → asignado")
            else:
                print(f"   ❌ No se pudo crear '{case_lower}' (LoadPatterns.Add retornó {ret_add}) — se omitirá")

    if not pattern_map:
        raise RuntimeError(
            "Ningún load pattern de TARGET_CASES existe ni pudo crearse en el modelo destino. "
            f"TARGET_CASES={TARGET_CASES}"
        )

    # -----------------------------------------------------------------------
    # Construir mapa ExcelLabel → UniqueName_m2 y detectar colisiones
    # (múltiples joints de origen → mismo joint destino)
    # -----------------------------------------------------------------------
    label_to_unique = {
        str(row["ExcelLabel"]): str(row["UniqueName_m2"])
        for _, row in df_matched.iterrows()
    }

    # Agrupar: unique_m2 → [excel_labels que convergen a él]
    from collections import defaultdict
    unique_to_labels = defaultdict(list)
    for ex_label, u_name in label_to_unique.items():
        unique_to_labels[u_name].append(ex_label)

    # Reporte de colisiones (muchos-a-uno)
    collisions = {u: lbls for u, lbls in unique_to_labels.items() if len(lbls) > 1}
    if collisions:
        print(f"\n   ℹ️  {len(collisions)} joints destino reciben reacciones de MÚLTIPLES joints origen")
        print(f"       (se SUMAN las reacciones — típico en uniones muro+columna):")
        for u, lbls in sorted(collisions.items()):
            print(f"       UniqueName_m2='{u}' ← ExcelLabels {lbls}")
    else:
        print(f"\n   ℹ️  Mapeo 1-a-1: no hay colisiones de joints.")

    # -----------------------------------------------------------------------
    # Agregar reacciones por joint destino y caso de carga ANTES de asignar
    # -----------------------------------------------------------------------
    LOAD_COLS = ["FX", "FY", "FZ", "MX", "MY", "MZ"]

    # df_excel ya tiene Label como str; añadir columna con el unique_m2 destino
    df_excel_aug = df_excel.copy()
    df_excel_aug["UniqueName_m2"] = df_excel_aug["Label"].map(label_to_unique)
    # Descartar filas sin mapeo (labels que no están en df_matched)
    df_excel_aug = df_excel_aug.dropna(subset=["UniqueName_m2"])
    df_excel_aug["_case_lower"] = df_excel_aug["OutputCase"].str.lower().str.strip()

    # Sumar por (joint_destino, caso)
    df_sum = (
        df_excel_aug
        .groupby(["UniqueName_m2", "_case_lower"], as_index=False)[LOAD_COLS]
        .sum()
    )

    # -----------------------------------------------------------------------
    # Asignar cargas sumadas
    # -----------------------------------------------------------------------
    PointObj  = SapModel.PointObj
    n_assigned = 0
    joints_done = set()

    print(f"\n   Asignando cargas sumadas (SIGN_FACTOR={SIGN_FACTOR}, REPLACE=True)...")

    for _, row in df_sum.iterrows():
        unique_name = str(row["UniqueName_m2"])
        case_lower  = str(row["_case_lower"])

        if case_lower not in pattern_map:
            continue

        pattern_exact = pattern_map[case_lower]
        fx = float(row["FX"]) * SIGN_FACTOR
        fy = float(row["FY"]) * SIGN_FACTOR
        fz = float(row["FZ"]) * SIGN_FACTOR
        mx = float(row["MX"]) * SIGN_FACTOR
        my = float(row["MY"]) * SIGN_FACTOR
        mz = float(row["MZ"]) * SIGN_FACTOR

        values = (fx, fy, fz, mx, my, mz)
        # Replace=True: reemplaza cualquier carga previa del mismo patrón en este joint
        ret = PointObj.SetLoadForce(
            unique_name,
            pattern_exact,
            values,
            True,           # Replace
            GLOBAL_CSYS,
            0               # eItemType = Object
        )

        # comtypes puede devolver [values_tuple, retcode] o solo retcode (int)
        if isinstance(ret, (list, tuple)):
            retcode = int(ret[-1])
        else:
            retcode = int(ret)

        if retcode != 0:
            print(f"   ⚠️ SetLoadForce retornó {retcode} para UniqueName='{unique_name}', "
                  f"Pattern='{pattern_exact}'")
        else:
            n_assigned += 1
            joints_done.add(unique_name)

    # Guardar modelo
    print("\n   Guardando modelo...")
    try:
        SapModel.File.Save()
        print("   ✓ Modelo guardado")
    except Exception as e:
        print(f"   ⚠️ No se pudo guardar el modelo: {e}")

    return n_assigned, len(joints_done), len(pattern_map)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    print("=" * 80)
    print("  Verificar coordenadas y asignar Joint Loads al modelo destino")
    print("=" * 80)

    # 1. Conectar a ETABS activo (modelo destino ya abierto)
    print("\n1. Conectando a ETABS (modelo destino)...")
    ETABSObject = comtypes.client.GetActiveObject("CSI.ETABS.API.ETABSObject")
    SapModel = ETABSObject.SapModel
    print("   ✓ Conectado")

    # 2. Cargar Excel
    excel_path = SCRIPT_DIR / EXCEL_PATH
    print(f"\n2. Cargando Excel: {excel_path.name}...")
    if not excel_path.exists():
        raise FileNotFoundError(
            f"No se encontró el archivo Excel: {excel_path}\n"
            "Ejecuta primero script1_extraer_reacciones.py."
        )

    df_excel = pd.read_excel(excel_path, sheet_name="Reactions", engine="openpyxl")
    for c in ("FX", "FY", "FZ", "MX", "MY", "MZ", "X", "Y"):
        if c in df_excel.columns:
            df_excel[c] = pd.to_numeric(df_excel[c], errors="coerce").fillna(0.0)
    df_excel["Label"] = df_excel["Label"].astype(str)

    print(f"   ✓ {len(df_excel)} filas | {df_excel['Label'].nunique()} joints únicos")
    print(f"   Columnas: {list(df_excel.columns)}")

    required_cols = ["Label", "X", "Y", "OutputCase", "FX", "FY", "FZ", "MX", "MY", "MZ"]
    missing = [c for c in required_cols if c not in df_excel.columns]
    if missing:
        raise RuntimeError(
            f"El Excel no tiene las columnas requeridas: {missing}. "
            f"Columnas encontradas: {list(df_excel.columns)}"
        )

    # FASE A: Validación por coordenadas XY
    df_matched = fase_a_validar(SapModel, df_excel)

    # FASE B: Asignación usando UniqueName del modelo 2
    n_assigned, n_joints, n_patterns = fase_b_asignar(SapModel, df_excel, df_matched)

    # Resumen final
    print("\n" + "=" * 80)
    print("RESUMEN")
    print("=" * 80)
    print(f"  Story destino           : '{TARGET_STORY}'")
    print(f"  Joints origen (Excel)   : {df_matched['ExcelLabel'].nunique()}")
    print(f"  Joints destino únicos   : {n_joints}")
    print(f"  Casos de carga          : {n_patterns}")
    print(f"  Asignaciones totales    : {n_assigned}")
    print(f"  Factor de signo         : {SIGN_FACTOR}")
    print("=" * 80)
    print("✓ PROCESO COMPLETADO")
    print("=" * 80)


if __name__ == "__main__":
    main()
