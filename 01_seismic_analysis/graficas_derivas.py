"""
graficas_derivas.py
===================
Reads the MaxStoryDrifts_*.xlsx file produced by derivas.py and generates
two publication-quality drift plots (one for sismox, one for sismoy), each
showing both global X and Y drift curves.

Output: PNG files saved in the same folder as this script (or OUTPUT_DIR below).

REQUIREMENTS
------------
  pip install pandas openpyxl matplotlib numpy

USAGE
-----
1. Run derivas.py first to generate MaxStoryDrifts_*.xlsx.
2. Place both scripts in the same folder (or set OUTPUT_DIR / INPUT_FILE below).
3. Run:  python graficas_derivas.py
"""

import re
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
from pathlib import Path
from glob import glob
from datetime import datetime

# ========= CONFIG =========
# Folder where plots will be saved. Defaults to the script's own directory.
OUTPUT_DIR = Path(__file__).parent

# Path to the drift Excel file. Leave as None to auto-detect the most recent
# MaxStoryDrifts_*.xlsx in OUTPUT_DIR (output of derivas.py).
INPUT_FILE = None   # e.g. Path(__file__).parent / "MaxStoryDrifts_20260101_120000.xlsx"
# ==========================


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def parse_elev(label):
    """Extract first numeric value from a story label (e.g. 'N+2.75' → 2.75)."""
    s = str(label).replace(",", ".")
    m = re.search(r'([+-]?\d+(?:\.\d+)?)', s)
    return float(m.group(1)) if m else None


def order_stories(stories):
    """
    Return (labels, ys) sorted so that numeric-elevation stories come first
    (ascending elevation = base at bottom), then non-numeric ones appended above.

    This fixes the issue where any story without a numeric elevation (e.g. ROOF)
    caused the entire sort to fall back to index order.
    """
    pairs = [(str(s), parse_elev(s)) for s in stories]
    numeric     = sorted([(s, e) for s, e in pairs if e is not None], key=lambda t: t[1])
    non_numeric = [(s, None) for s, e in pairs if e is None]

    # Assign Y values: real elevations for numeric, synthetic floats above for the rest
    top = numeric[-1][1] if numeric else 0.0
    step = 1.0
    if len(numeric) >= 2:
        diffs = [numeric[i+1][1] - numeric[i][1] for i in range(len(numeric)-1)]
        step = min(d for d in diffs if d > 0) if diffs else 1.0

    ordered = numeric + non_numeric
    labels = [s for s, _ in ordered]
    ys = []
    synthetic_counter = 0
    for s, e in ordered:
        if e is not None:
            ys.append(e)
        else:
            synthetic_counter += 1
            ys.append(top + step * synthetic_counter)

    return labels, ys


def latest(pattern):
    files = glob(pattern)
    if not files:
        return None
    return max(files, key=lambda f: Path(f).stat().st_mtime)


def load_max_drifts():
    """Load the most recent MaxStoryDrifts_*.xlsx produced by derivas.py."""
    if INPUT_FILE is not None:
        f = str(INPUT_FILE)
    else:
        f = latest(str(OUTPUT_DIR / "MaxStoryDrifts_*.xlsx"))
    if f is None:
        raise FileNotFoundError(
            "No MaxStoryDrifts_*.xlsx file found.\n"
            "Run derivas.py first, or set INPUT_FILE in the CONFIG block."
        )
    print(f"Loading: {f}")
    df = pd.read_excel(f)
    required = {"Story", "MaxDrift_SX_X", "MaxDrift_SX_Y", "MaxDrift_SY_X", "MaxDrift_SY_Y"}
    if not required.issubset(df.columns):
        raise ValueError(f"File must contain columns: {required}")
    return df


def add_base_row(df, labels, ys):
    """
    Prepend a synthetic BASE row with Drift = 0 placed one step below the
    lowest numeric story.
    """
    if len(ys) >= 2:
        numeric_ys = sorted([y for y in ys if y is not None])
        if len(numeric_ys) >= 2:
            diffs = [numeric_ys[i+1] - numeric_ys[i] for i in range(len(numeric_ys)-1)]
            step = min(d for d in diffs if d > 0) if diffs else 1.0
        else:
            step = 1.0
        base_y = min(ys) - step
    else:
        base_y = min(ys) - 1.0 if ys else -1.0

    labels = ["Base"] + list(labels)
    ys     = [base_y] + list(ys)
    return labels, ys, base_y


# ---------------------------------------------------------------------------
# Plotting
# ---------------------------------------------------------------------------

def _setup_xaxis(ax, xmax):
    """Auto-choose scientific vs plain formatting for the X axis."""
    if xmax > 0 and xmax < 1e-3:
        ax.xaxis.set_major_formatter(mticker.ScalarFormatter(useMathText=True))
        ax.ticklabel_format(style='sci', axis='x', scilimits=(0, 0))
    else:
        ax.xaxis.set_major_formatter(mticker.FormatStrFormatter('%.4f'))


def _build_drift_array(df, labels, col):
    """Return drift values aligned to labels, with 0.0 for the Base row (index 0)."""
    return [0.0] + [
        float(df.loc[df["Story"] == s, col].values[0])
        if s in df["Story"].values else 0.0
        for s in labels[1:]
    ]


def plot_case(df, labels, ys, case, ts):
    """
    Plot both global directions (X and Y) for a given seismic case.

    case: "sismox" or "sismoy"

    Blue hollow squares  → Global X drift
    Red  hollow circles  → Global Y drift
    """
    case_upper = case.upper()
    prefix = "SX" if case.lower() == "sismox" else "SY"
    col_x = f"MaxDrift_{prefix}_X"
    col_y = f"MaxDrift_{prefix}_Y"

    ymap   = dict(zip(labels, ys))
    y_pos  = [ymap[s] for s in labels]
    x_vals = _build_drift_array(df, labels, col_x)
    y_vals = _build_drift_array(df, labels, col_y)

    fig, ax = plt.subplots(figsize=(9, 6), facecolor="white")
    ax.set_facecolor("white")

    # Global X — deep blue hollow squares
    ax.plot(
        x_vals, y_pos,
        color="#1565C0", linewidth=2,
        marker="s", markersize=7,
        markerfacecolor="white", markeredgecolor="#1565C0", markeredgewidth=1.8,
        label="Global X"
    )

    # Global Y — deep red hollow circles
    ax.plot(
        y_vals, y_pos,
        color="#C62828", linewidth=2,
        marker="o", markersize=7,
        markerfacecolor="white", markeredgecolor="#C62828", markeredgewidth=1.8,
        label="Global Y"
    )

    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, fontsize=9)

    ax.grid(True, axis='x', linestyle='--', linewidth=0.7, alpha=0.4, color="grey")
    ax.grid(True, axis='y', linestyle='-',  linewidth=0.4, alpha=0.15, color="grey")
    ax.set_axisbelow(True)

    xmax = max(max(x_vals), max(y_vals))
    ax.set_xlim(left=0.0, right=xmax * 1.15 if xmax > 0 else 1e-4)
    _setup_xaxis(ax, xmax)

    ax.set_xlabel("Drift, Unitless", fontsize=11)
    ax.set_ylabel("Story", fontsize=11)
    ax.set_title(f"Maximum Story Drifts – {case_upper}", fontsize=14, fontweight="bold")
    ax.legend(loc="upper right", frameon=True, framealpha=0.9, fontsize=10)

    max_xv = max(x_vals)
    max_xs = labels[x_vals.index(max_xv)] if max_xv > 0 else "—"
    max_yv = max(y_vals)
    max_ys = labels[y_vals.index(max_yv)] if max_yv > 0 else "—"

    annotation = (
        f"Global X — Max: ({max_xv:.6f}, {max_xs});  Min: (0, Base)\n"
        f"Global Y — Max: ({max_yv:.6f}, {max_ys});  Min: (0, Base)"
    )
    fig.text(
        0.5, 0.01, annotation,
        ha="center", va="bottom", fontsize=8.5,
        bbox=dict(boxstyle="round,pad=0.3", facecolor="#F5F5F5", edgecolor="#BDBDBD", alpha=0.85)
    )

    plt.tight_layout(rect=[0, 0.08, 1, 1])

    outpath = Path(OUTPUT_DIR) / f"MaxStoryDrifts_{case.lower()}_{ts}.png"
    plt.savefig(outpath, dpi=180, facecolor="white")
    plt.close()
    print(f"✓ {case_upper}: {outpath}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")

    df = load_max_drifts()

    # Order stories (handles non-numeric labels like ROOF correctly)
    labels, ys = order_stories(df["Story"].tolist())

    # Prepend synthetic BASE row with zero drifts
    labels, ys, _base_y = add_base_row(df, labels, ys)

    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)

    # One plot per seismic case, each showing both global directions
    plot_case(df, labels, ys, "sismox", ts)
    plot_case(df, labels, ys, "sismoy", ts)

    print("\n✓ All plots generated.")


if __name__ == "__main__":
    main()
