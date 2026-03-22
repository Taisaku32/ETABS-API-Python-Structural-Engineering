# ETABS API — Python Automation for Structural Engineers

![Python](https://img.shields.io/badge/Python-3.8%2B-blue?logo=python)
![Platform](https://img.shields.io/badge/Platform-Windows-lightgrey?logo=windows)
![License](https://img.shields.io/badge/License-MIT-green)
![ETABS](https://img.shields.io/badge/ETABS-v19%2B-orange)

A collection of production-tested Python scripts that automate repetitive structural engineering workflows in **ETABS** via its COM API. All scripts run directly from the command line — no GUI, no plugins required.

---

## Why This Exists

ETABS is powerful, but many everyday tasks — extracting drift ratios, exporting design summaries, transferring loads between models — require navigating menus, clicking through tables, and copy-pasting data into spreadsheets. When you repeat this 10 times per project across 20 projects a year, the overhead adds up fast.

Python + the ETABS COM API changes that. Once connected, you can read any database table, write back load cases, update scale factors, and chain entire workflows together — all in a few seconds and without touching the ETABS UI. This repo gives you working, real-project scripts as starting points.

---

## Prerequisites

| Tool | Version | Notes |
|------|---------|-------|
| **ETABS** | v19 or v20+ | Must be installed with a valid license |
| **Python** | 3.8+ | [Download from python.org](https://www.python.org/downloads/) |
| **pip** | (included with Python) | Used to install dependencies |
| **Windows** | 10/11 | ETABS COM API is Windows-only |

> **ETABS must be open with a model loaded** before running any script. The COM API connects to the running process — it does not launch ETABS.

---

## Installation

```bash
# 1. Clone this repository
git clone https://github.com/Taisaku32/ETABS-API-Python-Structural-Engineering.git
cd ETABS-API-Python-Structural-Engineering

# 2. (Recommended) Create a virtual environment
python -m venv venv
venv\Scripts\activate        # Windows Command Prompt
# or
.\venv\Scripts\Activate.ps1  # Windows PowerShell

# 3. Install dependencies
pip install -r requirements.txt
```

---

## How the ETABS COM API Connection Works

Every script connects to ETABS using `comtypes`, which wraps the Windows COM interface that ETABS exposes:

```python
import comtypes.client

# Connect to the running ETABS instance
ETABSObject = comtypes.client.GetActiveObject("CSI.ETABS.API.ETABSObject")
SapModel = ETABSObject.SapModel

# From here, SapModel gives access to everything:
SapModel.DatabaseTables.GetTableForDisplayArray(...)   # read any table
SapModel.LoadCases.ResponseSpectrum.SetLoads(...)      # modify load cases
SapModel.Analyze.RunAnalysis()                          # run the analysis
SapModel.File.Save()                                   # save the model
```

**Key behavior:**
- `GetTableForDisplayArray(table_name, [], "")` returns a list: `[GroupName, TableVersion, Fields, NumRecords, Data, ...]`
- `Fields` is a list of column names; `Data` is a flat list of all cell values (row-major order)
- Return codes follow the pattern: the **last element** of the return tuple is the retcode (0 = success)
- **Always use `abs(x) > 1e-6` for near-zero float comparisons**, not `x != 0.0` — floating-point noise can cause false negatives

---

## Scripts by Category

### `01_seismic_analysis/`

---

#### `derivas.py` — Story Drift Extraction

Extracts maximum story drift ratios from a fully analyzed ETABS model for seismic cases (sismox / sismoy) in both global directions (X, Y). Displays a summary table and exports to a timestamped Excel file.

**Inputs:** Open ETABS model with analysis results
**Output:** `MaxStoryDrifts_YYYYMMDD_HHMMSS.xlsx`

**Config block:**
```python
SEISMIC_CASE_X = ["sismox", "eqx"]   # X-direction seismic case names (substring match)
SEISMIC_CASE_Y = ["sismoy", "eqy"]   # Y-direction seismic case names
```

**Run:**
```bash
python 01_seismic_analysis/derivas.py
```

---

#### `graficas_derivas.py` — Story Drift Plots

Reads the Excel output of `derivas.py` and generates two publication-quality PNG plots (one for sismox, one for sismoy), each showing the X and Y global direction drift curves vs. story height.

Features: automatic elevation sorting (handles non-numeric story labels like ROOF/CUMBRERA), synthetic base row at zero drift, and auto-scaled X axis (scientific notation for very small drifts).

**Inputs:** `MaxStoryDrifts_*.xlsx` (from `derivas.py`)
**Output:** Two PNG files in the same folder

**Config block:**
```python
OUTPUT_DIR = Path(__file__).parent   # where to save the plots
INPUT_FILE = None                    # set to a specific path, or None for auto-detect
```

**Run:**
```bash
python 01_seismic_analysis/graficas_derivas.py
```

---

#### `irregularidades.py` — Torsional Irregularity Check

Reads the `"Story Max Over Avg Drifts"` table from ETABS (sismox/X and sismoy/Y) and writes the results directly to specified rows in an existing Excel workbook. Drifts are scaled from meters to millimeters by default.

Useful for checking **plan irregularity** per seismic codes (e.g. NSR-10 §A.3.3.4, ASCE 7 Table 12.3-1).

**Inputs:** Open analyzed ETABS model + existing Excel file
**Output:** Values written to `CHEQUEO_DE_IRREGULARIDADES.xlsx`

**Config block:**
```python
EXCEL_PATH = Path(__file__).parent / "CHEQUEO_DE_IRREGULARIDADES.xlsx"
DEST_SHEET = "CHEQUEO DE IRREGULARIDADES"
BLOCKS = [
    {"output_case": "sismox", "direction": "X"},
    {"output_case": "sismoy", "direction": "Y"},
]
START_ROW  = 4      # row in Excel where first block starts
DRIFT_SCALE = 1000  # m → mm; set to 1.0 to keep meters
```

**Run:**
```bash
python 01_seismic_analysis/irregularidades.py
```

---

#### `masa_modal.py` — Modal Participating Mass Ratios

Extracts the `"Modal Participating Mass Ratios"` table (Case, Mode, Period, UX, UY, SumUX, SumUY) and exports it to a styled Excel file with a blue header and green data rows.

**Inputs:** Open ETABS model with modal analysis results
**Output:** `Modal_Participating_Mass_YYYYMMDD_HHMMSS.xlsx`

**Run:**
```bash
python 01_seismic_analysis/masa_modal.py
```

---

#### `ajuste.py` — Base Shear Verification + Response Spectrum Scale Factor Update

Two-part workflow commonly required by seismic codes (e.g. NSR-10, ASCE 7) when the dynamic base shear must be scaled to a minimum percentage of the static base shear.

**Part 1 — Base Reactions → Excel**
- Reads `"Base Reactions"` table from ETABS
- Aggregates (sums) FX, FY, FZ per load case
- Writes the values to specific cells in your seismic analysis spreadsheet (columns I, J, K)

**Part 2 — Response Spectrum Scale Factor Update**
- Opens the Excel file via COM (so formulas are recalculated)
- Reads scaling factors from specified cells
- Applies them to the ETABS Response Spectrum load cases via `SetLoads()`

**Config block:**
```python
EXCEL_PATH = Path(__file__).parent / "Analisis_Sismico.xlsx"
SHEET_NAME = None    # None = active sheet

# Part 1: case → Excel row (columns I, J, K)
CASE_ROW_MAP = {
    "dead":   23,   # use "masa" for warehouse/industrial projects
    "sismox": 24,
    "sismoy": 25,
    "sx":     26,
    "sy":     27,
}

# Part 2: RS case → Excel cell containing the scale factor
CASE_TO_CELL = {
    "sismox": "F25",
    "sismoy": "F26",
    "sx":     "F27",
    "sy":     "F28",
}
DEFAULT_SCALE = 1000.0   # used if ETABS Scale Factor is 0 or None
```

**Run:**
```bash
python 01_seismic_analysis/ajuste.py
```

> **Note:** Part 2 requires `pywin32` (`pip install pywin32`) and that Microsoft Excel is installed, since it reads cell values via Excel COM to get formula-computed results.

---

### `02_foundation_loads/`

A two-script pipeline for transferring support reactions from a structural model to a foundation model. Handles both column joints and wall auto-mesh joints (`~xxxx` labels).

---

#### `script1_extraer_reacciones.py` — Extract Base Reactions

Extracts joint reactions at the base story of the **structural model**, resolves XY coordinates for all joints (including wall auto-mesh nodes), and exports the complete reaction table to Excel.

**Handles edge cases:**
- Wall auto-mesh joints (`~xxxx`) have `UniqueName = None` in the reactions table → uses the Label directly
- `PointObj.GetCoordCartesian` fails for mesh nodes → falls back to `PointElm.GetCoordCartesian(label)`
- Near-zero float check uses `abs(x) > 1e-6` to avoid floating-point false negatives

**Inputs:** Open structural ETABS model (analysis already run)
**Output:** `reaccionesJoints.xlsx`

**Config block:**
```python
TARGET_CASES = ["dead", "live", "sx", "sy", "lr", "wx", "wy"]
OUTPUT_FILE  = "reaccionesJoints.xlsx"
BASE_STORY   = "N+4.00"   # exact story name in ETABS; or None for auto-detect
```

**Run:**
```bash
python 02_foundation_loads/script1_extraer_reacciones.py
```

---

#### `script2_verificar_y_asignar.py` — Transfer Loads to Foundation Model

Reads the Excel produced by script1 and assigns the reactions as joint concentrated loads to the **foundation model**.

**Key features:**
- XY coordinate matching with configurable tolerance (default: 1 mm)
- Auto-creates missing joints in the foundation model at the correct story elevation
- Aggregates (sums) reactions from multiple mesh nodes that map to the same foundation joint
- Sign inversion (`SIGN_FACTOR = -1.0`): reactions from structure become loads on foundation

**Inputs:** `reaccionesJoints.xlsx` (from script1) + open foundation ETABS model
**Output:** Joint loads assigned in ETABS; console log

**Config block:**
```python
EXCEL_PATH    = "reaccionesJoints.xlsx"   # relative to this script
TARGET_STORY  = "N+4.00"     # story in the FOUNDATION model where loads are assigned
TOLERANCE_M   = 0.001        # XY matching tolerance in meters
SIGN_FACTOR   = -1.0         # reactions → foundation loads: flip sign
TARGET_CASES  = ["dead", "live", "sx", "sy", "lr", "wx", "wy"]
```

**Run:**
```bash
python 02_foundation_loads/script2_verificar_y_asignar.py
```

---

#### `script_extraer_reacciones_filtradas.py` — Filtered Reactions

Like `script1`, but extracts reactions only for a **specific list of joints** (by label). Also adds an absolute-maximum-per-load-case summary sheet to the Excel output.

Useful when you need reactions for a specific column grid or a subset of supports.

**Config block:**
```python
TARGET_STORY  = "Base"       # story name in ETABS
TARGET_LABELS = ["1", "2", "3", "4"]   # labels of the joints to extract
TARGET_CASES  = ["dead", "live", "sx", "sy", "lr"]
SIGN_FACTOR   = -1
OUTPUT_FILE   = "reacciones_filtradas.xlsx"
```

**Run:**
```bash
python 02_foundation_loads/script_extraer_reacciones_filtradas.py
```

---

### `03_element_verification/`

---

#### `CompositeColumnCheck.py` — Composite Column Design Summary

Reads the `"Composite Column Filled Summary - AISC 360-10"` table from ETABS and exports a formatted Excel report with design ratios (PMM, P, M Major, M Minor, V Major, V Minor).

**Inputs:** Open ETABS model with composite column design performed
**Output:** `ChequeoColumnasCompuestas.xlsx`

**Run:**
```bash
python 03_element_verification/CompositeColumnCheck.py
```

> If ETABS column names differ from the expected mapping, the script prints all available columns and raises a clear error so you can update `ETABS_COL_MAP`.

---

#### `SteelCheck.py` — Steel Frame Design Summary

Reads the `"Steel Frame Design Summary - AISC 360-10"` table and exports a formatted Excel with the same design ratio columns.

**Inputs:** Open ETABS model with steel frame design performed
**Output:** `ChequeoAcero.xlsx`

**Run:**
```bash
python 03_element_verification/SteelCheck.py
```

---

### `04_xml_processing/`

---

#### `merge_element_forces_xml.py` — Merge Element Forces from Two Models

Merges `"Element Forces - Beams"` and `"Element Forces - Columns"` tables from two ETABS XML exports (structure model + foundation model) into a single XML. This is useful for post-processing workflows that require forces from both models in one file (e.g. RAM Connection, SpColumn).

**Priority rule:** if the same element appears in both models, the foundation model rows are kept.

**No external dependencies** — uses Python's standard library only.

**Config block:**
```python
XML_MODEL1 = "SolicitacionesEstructura.xml"     # structure model XML export
XML_MODEL2 = "SolicitacionesCimentacion.xml"    # foundation model XML export
OUTPUT_XML = ""    # empty = auto-generate timestamped filename
DRY_RUN    = False
```

**Run:**
```bash
# Normal run
python 04_xml_processing/merge_element_forces_xml.py

# Dry run (preview only, no file written)
python 04_xml_processing/merge_element_forces_xml.py --dry-run
```

---

## Common Patterns & Tips

### Reading any ETABS table

```python
ret = SapModel.DatabaseTables.GetTableForDisplayArray("Story Drifts", [], "")

# ret = [GroupName, TableVersion, Fields, NumRecords, Data, ...]
fields   = list(ret[2])   # list of column names
nrec     = int(ret[3])    # number of rows
data     = list(ret[4])   # flat list: row0_col0, row0_col1, ..., row1_col0, ...

# Convert to DataFrame
import pandas as pd
ncol = len(fields)
rows = [data[i*ncol:(i+1)*ncol] for i in range(nrec)]
df = pd.DataFrame(rows, columns=fields)
```

### PointObj vs PointElm

| Object | Description | When to use |
|--------|-------------|-------------|
| `SapModel.PointObj` | User-defined joints (columns, manual nodes) | Named with integers |
| `SapModel.PointElm` | Analysis model nodes (includes auto-mesh) | Named with `~xxxx` |

Wall auto-mesh joints (`~xxxx`) only exist in `PointElm`. If `PointObj.GetCoordCartesian(name)` returns `retcode=1`, try `PointElm.GetCoordCartesian(name)`.

### Return code conventions

```python
# Most API calls: last element is the retcode
ret = SapModel.PointObj.GetCoordCartesian("123")
x, y, z, retcode = ret[0], ret[1], ret[2], int(ret[-1])
if retcode != 0:
    # handle error

# SetLoadForce returns [(fx,fy,fz,mx,my,mz), retcode]
ret = SapModel.PointObj.SetLoadForce(...)
retcode = int(ret[-1])
```

### Near-zero float comparisons

```python
# ❌ Don't do this — floating-point noise causes false negatives
if reaction != 0.0:
    ...

# ✓ Do this instead
if abs(reaction) > 1e-6:
    ...
```

### OneDrive / file lock handling

When writing to Excel files that are synced via OneDrive, the file may be temporarily locked. All scripts that write to Excel include retry logic with a configurable wait interval, and fall back to writing a `_OUTPUT.xlsx` copy if all retries fail.

---

## Repository Structure

```
ETABS-API-Python-Structural-Engineering/
│
├── README.md
├── requirements.txt
├── LICENSE
│
├── 01_seismic_analysis/
│   ├── derivas.py                          # Max story drifts → Excel
│   ├── graficas_derivas.py                 # Drift plots (matplotlib)
│   ├── irregularidades.py                  # Max/avg drift ratio → Excel
│   ├── masa_modal.py                       # Modal participating mass → Excel
│   └── ajuste.py                           # Base reactions + RS scale factor update
│
├── 02_foundation_loads/
│   ├── script1_extraer_reacciones.py       # Extract base reactions → Excel
│   ├── script2_verificar_y_asignar.py      # Transfer loads to foundation model
│   └── script_extraer_reacciones_filtradas.py  # Filtered reactions + abs-max table
│
├── 03_element_verification/
│   ├── CompositeColumnCheck.py             # Composite column design check → Excel
│   └── SteelCheck.py                       # Steel frame design check → Excel
│
└── 04_xml_processing/
    └── merge_element_forces_xml.py         # Merge element forces from two ETABS XMLs
```

---

## Contributing

Contributions are welcome. If you have a script that automates a common ETABS task, feel free to open a PR.

**Guidelines:**
- Keep a `# ========= CONFIG =========` block at the top with all user-tunable settings
- No hardcoded absolute paths — use `Path(__file__).parent` for paths relative to the script
- No personal or company-specific information in the code or comments
- Follow the existing code style (short focused functions, explicit error messages)

---

## License

MIT — see [LICENSE](LICENSE) for details.
