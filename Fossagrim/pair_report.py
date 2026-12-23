"""
Overview of all Forvaltningsplan / Heureka results pairs in a folder tree

Usage:
    python pair_report.py <project_development_folder> [--csv <output.csv>]

Walks the folder recursively. In each subfolder, every "...Forvaltningsplan...xlsx" is paired with a
"...Heureka results...xlsx" in the same subfolder:
    - if the subfolder holds exactly one of each, they are paired
    - otherwise files with the same version tag (e.g. 't06_v2', 'v02' == 'v2') are paired, then the closest tags
Files without a partner are listed as unmatched.

For each pair it reports:
    Active volume        Forvaltning sheet, row 8, the 'Active' column of the 'VOLUM [m3 ub]' block (AO8 in t06)
    Active area          Forvaltning sheet, row 8, the 'Active' column of the 'AREA [daa]' block (AJ8 in t06)
    Total extracted vol  Rearranged results sheet, the 'Total Extracted Volume' column of the
                         '... Combined Stands ... BAU' table, row 4 (period 0)
    Area*Vol/10          Active area * Total extracted vol / 10
The cells are located by their labels, since older templates have them in other columns.

The source files are only read (cached values). A file that is locked by Excel is copied to a temporary folder
and read from there. The table is printed and written as a ';' separated csv with decimal commas
(default: heureka_pairs.csv in the project development folder).

The script can be called from any folder.
"""
import argparse
import csv
import os
import re
import shutil
import sys
import tempfile

import openpyxl
from openpyxl.utils import get_column_letter

COPY_DIR = os.path.join(tempfile.gettempdir(), "fossagrim_pair_report")

ID_RE = re.compile(r"FHF\d*[-_]\d+(?:[-_]\d{2})?(?=\D|$)", re.I)
STOP = {"heureka", "results", "forvaltningsplan", ""}


def tag_tokens(name):
    s = os.path.splitext(name)[0]
    s = ID_RE.sub(" ", s)
    s = re.sub(r"forvaltningsplan|heureka results", " ", s, flags=re.I).lower()
    toks = [re.sub(r"^v0+(\d)", r"v\1", t) for t in re.split(r"[\s_\-.]+", s)]
    return frozenset(t for t in toks if t not in STOP)


def score(a, b):
    ta, tb = tag_tokens(a), tag_tokens(b)
    if ta == tb:
        return 2.0
    if not ta or not tb:
        return 0.05  # untagged file: weak match, used only if nothing better
    inter = len(ta & tb)
    return inter / len(ta | tb)


def pair_dir(plans, results):
    if len(plans) == 1 and len(results) == 1:
        return [(plans[0], results[0])], [], []
    cands = sorted(((score(p, r), p, r) for p in plans for r in results), reverse=True)
    used_p, used_r, pairs = set(), set(), []
    for sc, p, r in cands:
        if sc <= 0 or p in used_p or r in used_r:
            continue
        pairs.append((p, r))
        used_p.add(p)
        used_r.add(r)
    return pairs, [p for p in plans if p not in used_p], [r for r in results if r not in used_r]


def open_wb(path):
    try:
        return openpyxl.load_workbook(path, data_only=True, read_only=True), ""
    except PermissionError:
        os.makedirs(COPY_DIR, exist_ok=True)
        dst = os.path.join(COPY_DIR, os.path.basename(path))
        try:
            shutil.copyfile(path, dst)
        except OSError:
            return None, "locked - close in Excel"
        return openpyxl.load_workbook(dst, data_only=True, read_only=True), "(read from copy, locked)"


def rows(ws, n):
    return [list(r) for r in ws.iter_rows(min_row=1, max_row=n, values_only=True)]


def get(rowlist, r, c):  # 1-based
    row = rowlist[r - 1] if len(rowlist) >= r else []
    return row[c - 1] if len(row) >= c else None


def read_plan(path):
    wb, note = open_wb(path)
    if wb is None:
        return None, None, note
    try:
        if "Forvaltning" not in wb.sheetnames:
            return None, None, "no 'Forvaltning' sheet"
        rl = rows(wb["Forvaltning"], 8)
        width = max(len(r) for r in rl)
        lab = lambda r, c: str(get(rl, r, c) or "").strip()
        area_hdr = max((c for c in range(1, width + 1) if lab(6, c).startswith("AREA [")), default=None)
        if area_hdr is None:
            return None, None, "no 'AREA [daa]' header in row 6"
        vol_hdr = next((c for c in range(area_hdr + 1, width + 1) if lab(6, c).lower().startswith("volum")), None)
        if vol_hdr is None:
            return None, None, "no 'VOLUM' header right of AREA"
        a_col = next((c for c in range(area_hdr, vol_hdr) if lab(7, c).lower() in ("active", "active.areal")), None)
        v_col = (next((c for c in range(vol_hdr, width + 1) if lab(7, c).lower() == "active"), None)
                 or next((c for c in range(vol_hdr, width + 1) if lab(1, c).lower() == "active"), None)
                 or next((c for c in range(1, width + 1) if lab(7, c).lower() == "active.vol"), None))
        area = get(rl, 8, a_col) if a_col else None
        vol = get(rl, 8, v_col) if v_col else None
        cells = f"vol {get_column_letter(v_col) if v_col else '?'}8, area {get_column_letter(a_col) if a_col else '?'}8"
        return vol, area, (note + " " + cells).strip()
    finally:
        wb.close()


def read_heureka(path):
    wb, note = open_wb(path)
    if wb is None:
        return None, note
    try:
        if "Rearranged results" not in wb.sheetnames:
            return None, "no 'Rearranged results' sheet"
        rl = rows(wb["Rearranged results"], 4)
        start = None
        for c, v in enumerate(rl[0] if rl else [], 1):
            if isinstance(v, str) and "combined" in v.lower() and "bau" in v.lower():
                start = c
                break
        if start is None:
            return None, "no 'Combined ... BAU' table"
        for c in range(start, start + 30):
            h = get(rl, 3, c)
            if isinstance(h, str) and h.lower().startswith("total extracted volume"):
                return get(rl, 4, c), (note + f" {get_column_letter(c)}4").strip()
        return None, "no 'Total Extracted Volume' column"
    finally:
        wb.close()


def num(x):
    return x if isinstance(x, (int, float)) and not isinstance(x, bool) else None


def fmt(x):
    return "" if x is None else (f"{x:.2f}" if isinstance(x, float) else str(x))


def main():
    parser = argparse.ArgumentParser(description="Overview of Forvaltningsplan / Heureka results pairs")
    parser.add_argument("root", help="Folder to search, e.g. 'Fossagrim - Project development'")
    parser.add_argument("--csv", help="Output csv (default: <root>/heureka_pairs.csv)")
    args = parser.parse_args()
    root = os.path.abspath(args.root)
    csv_path = args.csv or os.path.join(root, "heureka_pairs.csv")
    if not os.path.isdir(root):
        parser.error(f"not a folder: {root}")

    out, unmatched, mtimes = [], [], {}
    for d, dirs, files in os.walk(root):
        dirs.sort()
        xl = [f for f in files if f.lower().endswith(".xlsx") and not f.startswith("~$")]
        plans = sorted(f for f in xl if "forvaltningsplan" in f.lower())
        results = sorted(f for f in xl if "heureka results" in f.lower())
        for f in plans + results:
            mtimes[os.path.join(d, f)] = os.path.getmtime(os.path.join(d, f))
        if not plans or not results:
            continue
        rel = os.path.relpath(d, root)
        pairs, lp, lr = pair_dir(plans, results)
        unmatched += [(rel, f) for f in lp + lr]
        for p, r in pairs:
            vol, area, n1 = read_plan(os.path.join(d, p))
            ext, n2 = read_heureka(os.path.join(d, r))
            prod = num(area) * num(ext) / 10 if num(area) is not None and num(ext) is not None else None
            out.append([rel, p, r, vol, area, ext, prod, "; ".join(x for x in (n1, n2) if x)])

    hdr = ["Folder", "Forvaltningsplan", "Heureka results", "Active volume", "Active area",
           "Total extracted vol", "Area*Vol/10", "Notes"]
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(hdr)
        for row in out:
            w.writerow([fmt(v).replace(".", ",") if isinstance(v, float) else fmt(v) for v in row])

    for row in out:
        print(" | ".join(fmt(v) for v in row))
    print("\nUNMATCHED (folders with both kinds of file):")
    for rel, f in unmatched:
        print(f"  {rel}\\{f}")
    changed = [p for p, t in mtimes.items() if os.path.getmtime(p) != t]
    print(f"\nSource files with changed mtime: {len(changed)}")
    print("CSV:", csv_path)


if __name__ == "__main__":
    sys.exit(main())
