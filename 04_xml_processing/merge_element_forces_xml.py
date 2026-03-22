"""
merge_element_forces_xml.py
============================
Superimposes Element Forces tables from two non-overlapping ETABS XML exports.

- Model 1: Structure forces only (no foundation elements).
- Model 2: Foundation forces only (no structure elements).
- Logic: concatenate rows from both XMLs → merged output.
- Priority rule: if the same element appears in both models, only Model 2
  (foundation) rows are kept for that element.
- All other tables in Model 2's XML are preserved unchanged.

TYPICAL USE CASE
----------------
You have a two-model workflow (separate structure and foundation models).
You export "Element Forces - Beams" and "Element Forces - Columns" from each
model as XML, and want to merge them into a single XML for post-processing
(e.g. RAM Connection, SpColumn, or custom scripts).

USAGE
-----
1. Export Element Forces tables from both models via:
   ETABS → File → Export → Export Model to XML File
2. Set the paths in the CONFIG block below.
3. Run:  python merge_element_forces_xml.py
   Dry-run (no file written):  python merge_element_forces_xml.py --dry-run

DEPENDENCIES
------------
Python standard library only (xml.etree.ElementTree, pathlib, datetime, collections).
No pip install required.
"""

import xml.etree.ElementTree as ET
import sys
from pathlib import Path
from datetime import datetime
from collections import defaultdict

# =============================================================================
# CONFIG  ←  Edit these before running
# =============================================================================

# Path to the XML exported from the STRUCTURE model (structure elements only)
XML_MODEL1 = "SolicitacionesEstructura.xml"

# Path to the XML exported from the FOUNDATION model (foundation elements only)
XML_MODEL2 = "SolicitacionesCimentacion.xml"

# Output path. Leave as empty string "" to auto-generate a timestamped filename
# next to Model 2's XML.
OUTPUT_XML  = ""

# Tables to merge (must match the TableKey attribute in the XML exactly)
FORCE_TABLES = [
    "Element Forces - Beams",
    "Element Forces - Columns",
]

# Child element tag used to match rows between models.
# In ETABS ADO.NET flat XML, values are child elements (not XML attributes).
MATCH_ATTRS = ["Unique_x0020_Name"]   # space-encoded child element tag

# Set to True to skip writing the output file (preview summary only).
DRY_RUN = False

# =============================================================================
# END CONFIG
# =============================================================================


def name_to_xml_tag(display_name):
    """
    Convert a human-readable ETABS table name to its escaped XML tag name.
    ETABS encodes spaces as _x0020_ when using tag-based XML export.
    Example: 'Element Forces - Beams' → 'Element_x0020_Forces_x0020_-_x0020_Beams'
    """
    return display_name.replace(" ", "_x0020_")


def get_rows(root, table_key):
    """Return all row elements for a table (direct children of root with matching tag)."""
    return root.findall(name_to_xml_tag(table_key))


def detect_structure(root, label=""):
    """Print a summary of the XML structure to help verify before modifying."""
    print(f"\n{'='*60}")
    print(f"XML Structure Detection: {label}")
    print(f"{'='*60}")
    print(f"Root tag: <{root.tag}>")

    child_tags = {}
    for child in root:
        child_tags[child.tag] = child_tags.get(child.tag, 0) + 1
    print(f"Top-level child tags ({len(child_tags)} distinct):")
    for tag, count in sorted(child_tags.items())[:10]:
        print(f"  <{tag}> × {count}")

    print()
    for ft in FORCE_TABLES:
        rows = get_rows(root, ft)
        escaped = name_to_xml_tag(ft)
        if rows:
            first = rows[0]
            sample_children = [(c.tag, (c.text or "").strip()) for c in first][:5]
            print(f"  [OK] '{ft}'")
            print(f"       tag <{escaped}> × {len(rows)} rows")
            print(f"       First row child elements: {sample_children}")
        else:
            print(f"  [!!] '{ft}' NOT FOUND  (looked for tag <{escaped}>)")
    print()


def make_key(row_element, match_attrs):
    """Build a tuple key from child-element text values."""
    return tuple((row_element.findtext(a) or "").strip() for a in match_attrs)


def count_unique_elements(rows, match_attrs):
    """Count distinct element keys in a list of row elements."""
    keys = set()
    for row in rows:
        keys.add(make_key(row, match_attrs))
    return len(keys)


def merge_table(root1, root2, table_key, match_attrs, dry_run):
    """
    Superimpose one force table from two models.

    Priority rule for repeated elements:
      - If the same element (by Unique_x0020_Name) appears in both models,
        only the Model 2 (foundation) rows are kept for those elements.
      - Model 1 rows for non-repeated elements are kept as-is.

    Returns a dict with summary statistics, or None if table not found in either model.
    """
    rows1 = get_rows(root1, table_key)
    rows2 = get_rows(root2, table_key)

    if not rows1 and not rows2:
        print(f"  WARNING: '{table_key}' not found in either model — skipping.")
        return None

    m1_unique = count_unique_elements(rows1, match_attrs)
    m2_unique = count_unique_elements(rows2, match_attrs)

    # Detect overlapping elements
    overlap_details = []
    keys2 = {make_key(r, match_attrs) for r in rows2} if rows2 else set()

    if match_attrs and rows1 and rows2:
        keys1 = {make_key(r, match_attrs) for r in rows1}
        overlap = keys1 & keys2
        if overlap:
            key_to_row = {}
            for r in rows1:
                k = make_key(r, match_attrs)
                if k in overlap and k not in key_to_row:
                    key_to_row[k] = r
            for k in sorted(overlap):
                row = key_to_row.get(k)
                unique_name = k[0] if k else ""
                label = ""
                if row is not None:
                    for tag in ("Frame", "Frame_x0020_Name", "Label"):
                        val = (row.findtext(tag) or "").strip()
                        if val:
                            label = val
                            break
                overlap_details.append({"label": label, "unique_name": unique_name})
            print(f"  INFO: {len(overlap)} element(s) appear in BOTH models for '{table_key}'."
                  f" Foundation (Model 2) rows take priority.")

    rows1_filtered = [r for r in rows1 if make_key(r, match_attrs) not in keys2]
    rows1_discarded = len(rows1) - len(rows1_filtered)

    stats = {
        "table_key": table_key,
        "m1_rows": len(rows1),
        "m1_unique": m1_unique,
        "m1_discarded": rows1_discarded,
        "m2_rows": len(rows2),
        "m2_unique": m2_unique,
        "output_rows": len(rows1_filtered) + len(rows2),
        "overlap_details": overlap_details,
    }

    if not dry_run:
        if rows2:
            insert_pos = list(root2).index(rows2[0])
            for row in rows2:
                root2.remove(row)
        else:
            insert_pos = len(list(root2))

        all_rows = rows1_filtered + list(rows2)
        for i, row in enumerate(all_rows):
            root2.insert(insert_pos + i, row)

    return stats


def print_summary(stats_list, dry_run):
    """Print a human-readable merge summary."""
    print("\n" + "="*60)
    print("MERGE SUMMARY" + (" (DRY RUN — no file written)" if dry_run else ""))
    print("="*60)
    for s in stats_list:
        if s is None:
            continue
        print(f"\nTable: {s['table_key']}")
        print(f"  Structure rows  (Model 1): {s['m1_rows']:>10,}  ({s['m1_unique']} unique elements)")
        if s.get("m1_discarded", 0):
            print(f"  Structure rows discarded:  {s['m1_discarded']:>10,}  (also in Model 2 → foundation takes priority)")
        print(f"  Foundation rows (Model 2): {s['m2_rows']:>10,}  ({s['m2_unique']} unique elements)")
        print(f"  Output rows (combined):    {s['output_rows']:>10,}")
        if s["overlap_details"]:
            print(f"\n  *** {len(s['overlap_details'])} ELEMENT(S) IN BOTH MODELS — Foundation rows kept:")
            print(f"  {'Frame label':<30}  Unique name")
            print(f"  {'-'*30}  {'-'*20}")
            for d in s["overlap_details"]:
                print(f"  {d['label']:<30}  {d['unique_name']}")
    print()


def auto_output_path(model2_path):
    """Generate a timestamped output path next to Model 2's XML."""
    p = Path(model2_path)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    return str(p.parent / f"{p.stem}_Merged_{ts}{p.suffix}")


def main():
    dry_run = DRY_RUN or "--dry-run" in sys.argv

    if not Path(XML_MODEL1).exists():
        print(f"ERROR: Model 1 XML not found:\n  {XML_MODEL1}")
        print("Please edit the CONFIG block at the top of this script.")
        sys.exit(1)
    if not Path(XML_MODEL2).exists():
        print(f"ERROR: Model 2 XML not found:\n  {XML_MODEL2}")
        print("Please edit the CONFIG block at the top of this script.")
        sys.exit(1)

    if not OUTPUT_XML.strip():
        output_path = auto_output_path(XML_MODEL2)
    else:
        p = Path(OUTPUT_XML.strip())
        output_path = str(p if p.parent != Path(".") else Path(XML_MODEL2).parent / p)

    print(f"Model 1 XML : {XML_MODEL1}")
    print(f"Model 2 XML : {XML_MODEL2}")
    print(f"Output XML  : {output_path}" + (" (not written — dry run)" if dry_run else ""))
    print(f"Tables      : {FORCE_TABLES}")
    print(f"Match attrs : {MATCH_ATTRS}")

    print("\nParsing XML files...")
    tree1 = ET.parse(XML_MODEL1)
    tree2 = ET.parse(XML_MODEL2)
    root1, root2 = tree1.getroot(), tree2.getroot()

    detect_structure(root1, label="Model 1 (Structure)")
    detect_structure(root2, label="Model 2 (Foundation)")

    stats_list = []
    for table_key in FORCE_TABLES:
        print(f"Processing: '{table_key}' ...")
        s = merge_table(root1, root2, table_key, MATCH_ATTRS, dry_run)
        stats_list.append(s)

    print_summary(stats_list, dry_run)

    if not dry_run:
        print(f"Writing output to:\n  {output_path}")
        ET.register_namespace("", "")
        tree2.write(output_path, encoding="utf-8", xml_declaration=True)
        print("Done.")
    else:
        print("Dry run complete. Set DRY_RUN = False (or remove --dry-run) to write the output file.")


if __name__ == "__main__":
    main()
