# """PLACEHOLDER for: Catalog vs Price Calculator
# Is poori file ko apne original code se replace kar do (paste karke save).
# Zaroori: file me  app = Flask(__name__)  hona chahiye."""
# from flask import Flask

# app = Flask(__name__)


# @app.get("/")
# def home():
#     return ("<body style='background:#030705;color:#00ff9c;font-family:monospace;padding:40px'>"
#             "<h2>Catalog vs Price Calculator</h2><p>Placeholder - paste your code in tools/catalog_compare/app.py</p></body>")


# if __name__ == "__main__":
#     app.run(host="127.0.0.1", port=5101)



#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Anaria Catalog  vs  Price Calculator  -  Comparison Tool
=========================================================

Compares the Shopify-style catalog (CSV / XLSX) with the Anaria Item Price
Calculator workbook and writes a professional Excel report.

Matching logic
--------------
1. PRODUCT  : base SKU (e.g. RI601) of catalog "Variant SKU"  ==  base SKU of
              calculator "Style #"  (text before the first '-').
2. VARIANT  : metal (9YG / 14YG / 18YG / 9WG ... ) read from the catalog
              Variant SKU  ==  calculator "Metal KT".
              If a style has several calculator rows (EF-VVSVS, FG-VSSI ...)
              the best row is picked using SKU tokens + stone-code agreement.
3. COMPARE  : every Stone Code N, every Stone Carat N and Net Metal Weight
              (columns are selected by you, auto-detected by default).

Note: Net Metal Weight is shown in the report with 2 decimals (e.g. 2.22).
      The comparison itself still uses full precision / the given tolerance.

Usage
-----
    python anaria_compare.py                       # fully interactive
    python anaria_compare.py -c catalog.csv -p calculator.xlsx
    python anaria_compare.py -c catalog.csv -p calculator.xlsx --yes
    python anaria_compare.py --help
"""

import argparse
import json
import math
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

try:
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover
    sys.exit("Required packages missing. Run:  pip install -r requirements.txt")

MAX_STONES = 7
METAL_ORDER = ["9YG", "14YG", "18YG", "9WG", "14WG", "18WG", "9RG", "14RG", "18RG"]
CONFIG_FILE = "anaria_compare_config.json"
FONT = "Arial"


# --------------------------------------------------------------------------
# Small helpers
# --------------------------------------------------------------------------
def norm_header(text):
    return re.sub(r"[^a-z0-9]+", " ", str(text).lower()).strip()


def is_empty(v):
    if v is None:
        return True
    if isinstance(v, float) and math.isnan(v):
        return True
    return str(v).strip().lower() in ("", "nan", "none", "null")


def to_num(v):
    if is_empty(v):
        return None
    try:
        return float(str(v).strip().replace(",", ""))
    except ValueError:
        return None


def norm_code(v):
    return re.sub(r"\s+", "", str(v)).upper()


def clean(v):
    return "" if is_empty(v) else str(v).strip()


def fmt2(v):
    """number ho to 2 decimal tak round, warna as-is text"""
    n = to_num(v)
    return clean(v) if n is None else round(n, 2)


def base_sku(sku):
    parts = re.split(r"[-_\s]+", str(sku).strip().upper())
    return parts[0] if parts else ""


def sku_tokens(sku):
    return [t for t in re.split(r"[-_\s/]+", str(sku).strip().upper()) if t]


def parse_metal(text):
    for tok in sku_tokens(text):
        m = re.match(r"^(\d{1,2})K?T?(YG|WG|RG)$", tok)
        if m:
            return f"{int(m.group(1))}{m.group(2)}"
    return None


def compare_values(kind, a, b, tol):
    """returns (status, diff)  status in Match / Mismatch / Both Empty"""
    ea, eb = is_empty(a), is_empty(b)
    if ea and eb:
        return "Both Empty", None
    if ea != eb:
        return "Mismatch", None
    if kind == "code":
        return ("Match" if norm_code(a) == norm_code(b) else "Mismatch"), None
    na, nb = to_num(a), to_num(b)
    if na is None or nb is None:
        return ("Match" if str(a).strip() == str(b).strip() else "Mismatch"), None
    diff = round(na - nb, 6)
    return ("Match" if abs(diff) <= tol + 1e-9 else "Mismatch"), diff


# --------------------------------------------------------------------------
# Column detection
# --------------------------------------------------------------------------
def role_patterns(role):
    kind, n = role
    if kind == "code":
        return [rf"(?:diamond|stone) code {n}(?!\d)"]
    if kind == "carat":
        return [rf"(?:diamond|stone) carat {n}(?!\d)", rf"carat {n}(?!\d)",
                rf"(?:diamond|stone) {n} ?carat", rf"total stone {n} ?carat"]
    if kind == "net":
        return [r"net metal"]
    if kind == "metal":
        return [r"^metal kt$", r"^metal$"]
    return []


def detect_column(headers, role):
    pats = role_patterns(role)
    for h in headers:
        nh = norm_header(h)
        if any(re.search(p, nh) for p in pats):
            return h
    return None


def detect_sku_column(headers, names):
    for h in headers:
        if norm_header(h) in names:
            return h
    return None


# --------------------------------------------------------------------------
# File loading
# --------------------------------------------------------------------------
def ask_path(prompt):
    while True:
        p = input(prompt).strip().strip('"').strip("'")
        if p and Path(p).exists():
            return p
        print("   File not found. Please enter a valid path.")


def read_csv_any(path):
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            return pd.read_csv(path, dtype=str, keep_default_na=False, encoding=enc)
        except UnicodeDecodeError:
            continue
    raise SystemExit("Could not read the CSV file (encoding issue).")


def find_header_row(raw, targets, scan=15):
    for i in range(min(scan, len(raw))):
        for cell in raw.iloc[i].tolist():
            if not is_empty(cell) and norm_header(cell) in targets:
                return i
    return None


def load_catalog(path, sheet=None, interactive=True):
    """returns (DataFrame, first_data_excel_row)"""
    p = Path(path)
    if p.suffix.lower() in (".csv", ".txt"):
        return read_csv_any(p), 2
    xl = pd.ExcelFile(p)
    names = xl.sheet_names
    if sheet is None:
        sheet = names[0]
        if len(names) > 1 and interactive:
            print("\nThe catalog file contains these sheets:")
            for i, n in enumerate(names, 1):
                print(f"  {i}. {n}")
            ans = input("Enter the catalog sheet number (Enter = 1): ").strip()
            if ans.isdigit() and 1 <= int(ans) <= len(names):
                sheet = names[int(ans) - 1]
    raw = pd.read_excel(p, sheet_name=sheet, header=None, dtype=object)
    raw = raw.astype(object).where(raw.notna(), None)
    hr = find_header_row(raw, {"variant sku", "sku"}) or 0
    headers, seen = [], Counter()
    for h in raw.iloc[hr].tolist():
        h = "" if is_empty(h) else str(h).strip()
        seen[h] += 1
        headers.append(h if seen[h] == 1 else f"{h}.{seen[h]-1}")
    df = raw.iloc[hr + 1:].copy()
    df.columns = headers
    df = df.reset_index(drop=True)
    return df, hr + 2


STYLE_NAMES = {"style", "style no", "style sku", "style code"}


def load_calculator(path, interactive=True):
    """returns list of dict(name, headers, rows, first_row)"""
    xl = pd.ExcelFile(path)
    sheets = []
    for name in xl.sheet_names:
        raw = pd.read_excel(path, sheet_name=name, header=None, dtype=object)
        if raw.empty:
            continue
        raw = raw.astype(object).where(raw.notna(), None)
        hr = find_header_row(raw, STYLE_NAMES)
        if hr is None:
            continue
        headers = ["" if is_empty(h) else str(h).strip() for h in raw.iloc[hr].tolist()]
        rows = raw.iloc[hr + 1:].values.tolist()
        sheets.append({"name": name, "headers": headers, "rows": rows, "first_row": hr + 2})
    if not sheets:
        raise SystemExit("No sheet with a 'Style #' column was found in the calculator file.")
    if interactive and len(sheets) > 1:
        print("\nSheets found in the calculator (containing 'Style #'):")
        for i, s in enumerate(sheets, 1):
            print(f"  {i}. {s['name']}  ({len(s['rows'])} rows)")
        ans = input("Which sheets should be used? (Enter = all, or e.g. 1,3): ").strip()
        if ans:
            idx = {int(x) for x in re.findall(r"\d+", ans)}
            chosen = [s for i, s in enumerate(sheets, 1) if i in idx]
            sheets = chosen or sheets
    return sheets


# --------------------------------------------------------------------------
# Column mapping (auto-detect + interactive edit)
# --------------------------------------------------------------------------
def build_default_mapping(cat_headers, calc_sheets, saved=None):
    calc_union = []
    for s in calc_sheets:
        for h in s["headers"]:
            if h and h not in calc_union:
                calc_union.append(h)
    saved = saved or {}

    def pick(role, key, side, headers):
        s = saved.get(key, {}).get(side)
        if s and s in headers:
            return s
        return detect_column(headers, role)

    pairs = []
    for n in range(1, MAX_STONES + 1):
        for kind, label in (("code", f"Stone {n} Code"), ("carat", f"Stone {n} Carat")):
            key = f"{kind}{n}"
            cat = pick((kind, n), key, "cat", cat_headers)
            calc = pick((kind, n), key, "calc", calc_union)
            if cat or calc:
                pairs.append({"key": key, "label": label, "kind": kind, "role": (kind, n),
                              "cat": cat, "calc": calc})
    cat = pick(("net", 0), "net", "cat", cat_headers)
    calc = pick(("net", 0), "net", "calc", calc_union)
    pairs.append({"key": "net", "label": "Net Metal Weight", "kind": "weight",
                  "role": ("net", 0), "cat": cat, "calc": calc})
    return pairs, calc_union


def short(text, width=48):
    text = str(text) if text else "(not found)"
    return text if len(text) <= width else text[: width - 3] + "..."


def show_mapping(sku_cat, sku_calc, pairs):
    print("\n" + "=" * 100)
    print(" COLUMN MAPPING  (Catalog  <->  Calculator)")
    print("=" * 100)
    print(f"  Product key : Catalog [{sku_cat}]  <->  Calculator [{sku_calc}]")
    print("-" * 100)
    print(f" {'#':>3}  {'Compare':<18} {'Catalog column':<48} {'Calculator column':<28}")
    for i, p in enumerate(pairs, 1):
        print(f" {i:>3}  {p['label']:<18} {short(p['cat']):<48} {short(p['calc'], 28):<28}")
    print("=" * 100)


def pick_column(title, headers):
    while True:
        kw = input(f"{title}\n  Search keyword (Enter = show all, 0 = none): ").strip()
        if kw == "0":
            return None
        opts = [h for h in headers if kw.lower() in h.lower()] if kw else list(headers)
        if not opts:
            print("  No match found, please try again.")
            continue
        for i, h in enumerate(opts[:60], 1):
            print(f"  {i:>3}. {h}")
        if len(opts) > 60:
            print(f"  ... and {len(opts) - 60} more columns (use a keyword to filter)")
        ans = input("  Enter a number (r = search again): ").strip()
        if ans.isdigit() and 1 <= int(ans) <= min(len(opts), 60):
            return opts[int(ans) - 1]


def edit_mapping(pairs, cat_headers, calc_headers):
    while True:
        ans = input("\nChange the column of any row? Enter the row number (Enter = all OK, "
                    "d = delete a row): ").strip().lower()
        if not ans:
            return pairs
        if ans == "d":
            n = input("  Which row should be deleted? ").strip()
            if n.isdigit() and 1 <= int(n) <= len(pairs):
                pairs.pop(int(n) - 1)
            continue
        if not ans.isdigit() or not (1 <= int(ans) <= len(pairs)):
            continue
        p = pairs[int(ans) - 1]
        side = input(f"  '{p['label']}' - which side? (c = Catalog, k = Calculator, b = both): ").lower()
        if side in ("c", "b"):
            p["cat"] = pick_column(f"  Catalog column for {p['label']}:", cat_headers)
        if side in ("k", "b"):
            p["calc"] = pick_column(f"  Calculator column for {p['label']}:", calc_headers)
        show_mapping(SKU_STATE[0], SKU_STATE[1], pairs)


SKU_STATE = ["", ""]


# --------------------------------------------------------------------------
# Core comparison
# --------------------------------------------------------------------------
def resolve_calc_col(headers, chosen, role):
    if chosen:
        target = norm_header(chosen)
        for i, h in enumerate(headers):
            if norm_header(h) == target:
                return i
    if role:
        h = detect_column(headers, role)
        if h is not None:
            return headers.index(h)
    return None


def build_calc_records(sheets, calc_sku_col, pairs):
    records = []
    for s in sheets:
        headers = s["headers"]
        i_sku = resolve_calc_col(headers, calc_sku_col, None)
        if i_sku is None:
            h = detect_sku_column(headers, STYLE_NAMES)
            i_sku = headers.index(h) if h else None
        if i_sku is None:
            continue
        i_metal = resolve_calc_col(headers, None, ("metal", 0))
        col_idx = {p["key"]: resolve_calc_col(headers, p["calc"], p["role"]) for p in pairs}
        for k, row in enumerate(s["rows"]):
            style = row[i_sku] if i_sku < len(row) else None
            if is_empty(style):
                continue
            style = str(style).strip()
            metal = None
            if i_metal is not None and not is_empty(row[i_metal]):
                metal = parse_metal(str(row[i_metal]).strip().upper()) or str(row[i_metal]).strip().upper()
            metal = metal or parse_metal(style)
            vals = {key: (row[i] if i is not None and i < len(row) else None)
                    for key, i in col_idx.items()}
            records.append({"sheet": s["name"], "row": s["first_row"] + k, "style": style,
                            "base": base_sku(style), "metal": metal,
                            "tokens": set(sku_tokens(style)), "vals": vals})
    return records


def compare_row(cat_vals, calc_vals, pairs, tol_carat, tol_weight):
    out = {}
    for p in pairs:
        tol = tol_weight if p["kind"] == "weight" else tol_carat
        out[p["key"]] = compare_values(p["kind"], cat_vals.get(p["key"]),
                                       calc_vals.get(p["key"]), tol)
    return out


def pick_candidate(cands, sku, cat_vals, pairs, tol_carat, tol_weight):
    """choose best calculator row; returns (record, n_tied, comparisons)"""
    if len(cands) == 1:
        return cands[0], 1, compare_row(cat_vals, cands[0]["vals"], pairs, tol_carat, tol_weight)
    all_tokens = [c["tokens"] for c in cands]
    common = set.intersection(*all_tokens)
    distinct = set.union(*all_tokens) - common
    cat_tokens = set(sku_tokens(sku))
    scored = []
    for c in cands:
        comp = compare_row(cat_vals, c["vals"], pairs, tol_carat, tol_weight)
        stone_score = sum(1 for p in pairs if p["kind"] != "weight" and comp[p["key"]][0] == "Match")
        stone_pen = sum(1 for p in pairs if p["kind"] != "weight" and comp[p["key"]][0] == "Mismatch")
        hint = len(cat_tokens & c["tokens"] & distinct)
        scored.append(((hint, stone_score, -stone_pen), c, comp))
    best = max(s[0] for s in scored)
    top = [s for s in scored if s[0] == best]
    return top[0][1], len(top), top[0][2]


def run_comparison(cat_df, cat_first_row, cat_sku_col, pairs, calc_records,
                   metals, tol_carat, tol_weight, title_col=None):
    by_base = defaultdict(list)
    by_key = defaultdict(list)
    for r in calc_records:
        by_base[r["base"]].append(r)
        by_key[(r["base"], r["metal"])].append(r)

    variants, details = [], []
    skipped_blank = 0
    for idx, row in cat_df.iterrows():
        sku = clean(row.get(cat_sku_col))
        if not sku:
            skipped_blank += 1
            continue
        base = base_sku(sku)
        metal = parse_metal(sku)
        rec = {"Catalog Row": cat_first_row + idx, "Variant SKU": sku, "Base SKU": base,
               "Metal": metal or "", "Title": clean(row.get(title_col)) if title_col else ""}
        if metals and metal and metal not in metals:
            continue
        cat_vals = {p["key"]: row.get(p["cat"]) if p["cat"] else None for p in pairs}

        if base not in by_base:
            rec.update(status="Not Found", note="Product (base SKU) not found in calculator")
            variants.append(rec); continue
        if not metal:
            rec.update(status="Not Found", note="Metal (9YG/14YG/18YG...) not found in Variant SKU")
            variants.append(rec); continue
        cands = by_key.get((base, metal))
        if not cands:
            rec.update(status="Not Found", note=f"Product found, but {metal} is not present in calculator")
            variants.append(rec); continue

        calc, ties, comp = pick_candidate(cands, sku, cat_vals, pairs, tol_carat, tol_weight)
        mism, stone_mism = [], []
        for p in pairs:
            st, diff = comp[p["key"]]
            if p["kind"] == "weight":
                continue
            if st == "Mismatch":
                stone_mism.append(p["label"])
        for p in pairs:
            st, diff = comp[p["key"]]
            is_w = p["kind"] == "weight"
            cv = fmt2(cat_vals[p["key"]]) if is_w else clean(cat_vals[p["key"]])
            kv = fmt2(calc["vals"][p["key"]]) if is_w else clean(calc["vals"][p["key"]])
            if st == "Mismatch":
                mism.append(f"{p['label']}: catalog '{cv}' vs calculator '{kv}'")
            if st != "Both Empty":
                dshow = "" if diff is None else (round(diff, 2) if is_w else diff)
                details.append({
                    "Variant SKU": sku, "Base SKU": base, "Metal": metal,
                    "Calculator Style #": calc["style"], "Field": p["label"],
                    "Catalog Value": cv, "Calculator Value": kv,
                    "Difference": dshow, "Status": st})
        net = comp.get("net")
        has_net = any(p["key"] == "net" for p in pairs)
        weight_status = net[0] if (has_net and net) else "N/A"
        stone_status = "Mismatch" if stone_mism else "Match"
        overall = "Matched" if (not stone_mism and weight_status != "Mismatch") else "Mismatched"
        rec.update(
            status=overall, stone_status=stone_status,
            stone_fields=", ".join(stone_mism), weight_status=weight_status,
            cat_weight=fmt2(cat_vals.get("net")), calc_weight=fmt2(calc["vals"].get("net")),
            weight_diff=round(net[1], 2) if net and net[1] is not None else "",
            calc_style=calc["style"], calc_sheet=calc["sheet"], calc_row=calc["row"],
            candidates=len(cands),
            note=("Multiple calculator rows tied - verify manually" if ties > 1 else ""),
            details="; ".join(mism))
        variants.append(rec)
    return variants, details, skipped_blank



# --------------------------------------------------------------------------
# SKU check (compulsory first step): catalog <-> calculator, both directions
# --------------------------------------------------------------------------
def sku_check(cat_df, cat_sku_col, calc_records, metals=None):
    metals = set(metals or [])
    cat = defaultdict(lambda: {"n": 0, "metals": set()})
    for v in cat_df[cat_sku_col].tolist():
        sku = clean(v)
        if not sku:
            continue
        b = base_sku(sku)
        cat[b]["n"] += 1
        m = parse_metal(sku)
        if m and (not metals or m in metals):
            cat[b]["metals"].add(m)
    calc = defaultdict(lambda: {"n": 0, "metals": set(), "sheets": set()})
    for r in calc_records:
        c = calc[r["base"]]
        c["n"] += 1
        c["sheets"].add(r["sheet"])
        if r["metal"] and (not metals or r["metal"] in metals):
            c["metals"].add(r["metal"])

    def order(ms):
        return ", ".join(sorted(ms, key=lambda x: METAL_ORDER.index(x) if x in METAL_ORDER else 99))
    rows = []
    for b in sorted(set(cat) | set(calc)):
        in_cat, in_calc = b in cat, b in calc
        status = "Matched" if in_cat and in_calc else ("Only in Catalog" if in_cat else "Only in Calculator")
        diff = []
        if in_cat and in_calc:
            mc = calc[b]["metals"] - cat[b]["metals"]
            mk = cat[b]["metals"] - calc[b]["metals"]
            if mc:
                diff.append("Metals missing in catalog: " + order(mc))
            if mk:
                diff.append("Metals missing in calculator: " + order(mk))
        rows.append({
            "Base SKU": b, "SKU Status": status,
            "Catalog Variants": cat[b]["n"] if in_cat else 0,
            "Calculator Rows": calc[b]["n"] if in_calc else 0,
            "Calculator Sheets": ", ".join(sorted(calc[b]["sheets"])) if in_calc else "",
            "Metal Differences": "; ".join(diff)})
    return rows

# --------------------------------------------------------------------------
# Report writing
# --------------------------------------------------------------------------
FILLS = {
    "Match": "C6EFCE", "Matched": "C6EFCE",
    "Mismatch": "FFC7CE", "Mismatched": "FFC7CE",
    "Not Found": "FFEB9C", "Both Empty": "EDEDED", "N/A": "EDEDED",
    "Only in Catalog": "FFEB9C", "Only in Calculator": "F8CBAD",
}


def style_sheet(ws, status_cols=()):
    hdr_fill = PatternFill("solid", fgColor="1F3864")
    for c in ws[1]:
        c.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name=FONT, size=10)
    heads = [c.value for c in ws[1]]
    for name in status_cols:
        if name in heads:
            j = heads.index(name) + 1
            for r in range(2, ws.max_row + 1):
                cell = ws.cell(row=r, column=j)
                color = FILLS.get(str(cell.value))
                if color:
                    cell.fill = PatternFill("solid", fgColor=color)
                    cell.alignment = Alignment(horizontal="center")
    for j, h in enumerate(heads, 1):
        longest = max([len(str(h))] + [len(str(ws.cell(row=r, column=j).value or ""))
                                      for r in range(2, min(ws.max_row, 300) + 1)])
        ws.column_dimensions[get_column_letter(j)].width = min(max(12, longest + 2), 60)
    # net weight columns: always show 2 decimals (e.g. 2.22)
    for j, h in enumerate(heads, 1):
        if h in ("Catalog Net Wt", "Calculator Net Wt", "Weight Diff"):
            for r in range(2, ws.max_row + 1):
                ws.cell(row=r, column=j).number_format = "0.00"
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions


def add_df(wb, name, df, status_cols=()):
    ws = wb.create_sheet(name)
    ws.append(list(df.columns))
    for r in df.itertuples(index=False):
        ws.append(list(r))
    style_sheet(ws, status_cols)
    return ws


def write_report(path, variants, details, pairs, meta, sku_rows=None):
    sku_rows = sku_rows or []
    VCOLS = ["Catalog Row", "Variant SKU", "Title", "Base SKU", "Metal", "Calculator Style #",
             "Calc Sheet", "Calc Row", "Calc Candidates", "Stone Status", "Stone Mismatch Fields",
             "Weight Status", "Catalog Net Wt", "Calculator Net Wt", "Weight Diff",
             "Overall Status", "Mismatch Details", "Note"]
    rows = []
    for v in variants:
        rows.append([v["Catalog Row"], v["Variant SKU"], v["Title"], v["Base SKU"], v["Metal"],
                     v.get("calc_style", ""), v.get("calc_sheet", ""), v.get("calc_row", ""),
                     v.get("candidates", ""), v.get("stone_status", "Not Found"),
                     v.get("stone_fields", ""), v.get("weight_status", "Not Found"),
                     v.get("cat_weight", ""), v.get("calc_weight", ""), v.get("weight_diff", ""),
                     v["status"], v.get("details", ""), v.get("note", "")])
    vdf = pd.DataFrame(rows, columns=VCOLS)
    if not any(v["Title"] for v in variants):
        vdf = vdf.drop(columns=["Title"])
    status_cols = ["Stone Status", "Weight Status", "Overall Status", "Status"]

    # ---- product level
    prod = defaultdict(lambda: {"total": 0, "nf": 0, "sm": 0, "sx": 0, "wm": 0, "wx": 0,
                                "fields": set(), "metal": defaultdict(set), "metals_all": set()})
    for v in variants:
        p = prod[v["Base SKU"]]
        p["total"] += 1
        if v["status"] == "Not Found":
            p["nf"] += 1
            continue
        p["sm" if v["stone_status"] == "Match" else "sx"] += 1
        if v["weight_status"] == "Mismatch":
            p["wx"] += 1
        elif v["weight_status"] == "Match":
            p["wm"] += 1
        for f in v["stone_fields"].split(", "):
            if f:
                p["fields"].add(f)
        p["metal"][v["Metal"]].add(v["weight_status"])
    metals_present = [m for m in METAL_ORDER if any(m in p["metal"] for p in prod.values())]
    prows = []
    for b in sorted(prod):
        p = prod[b]
        found = p["total"] - p["nf"]
        stone = "Not Found" if found == 0 else ("Mismatch" if p["sx"] else "Match")
        weight = "Not Found" if found == 0 else ("Mismatch" if p["wx"] else "Match")
        overall = "Not Found" if found == 0 else ("Matched" if stone == "Match" and weight == "Match" else "Mismatched")
        row = [b, p["total"], found, p["nf"], p["sm"], p["sx"], p["wm"], p["wx"], stone, weight, overall,
               ", ".join(sorted(p["fields"]))]
        for m in metals_present:
            s = p["metal"].get(m)
            row.append("" if not s else ("Mismatch" if "Mismatch" in s else ("Match" if "Match" in s else "N/A")))
        prows.append(row)
    pcols = ["Base SKU", "Catalog Variants", "Found in Calculator", "Not Found", "Stone Match Variants",
             "Stone Mismatch Variants", "Weight Match Variants", "Weight Mismatch Variants",
             "Product Stone Status", "Product Weight Status", "Overall Status",
             "Mismatching Stone Fields"] + [f"{m} Net Wt" for m in metals_present]
    pdf = pd.DataFrame(prows, columns=pcols)
    pstatus = ["Product Stone Status", "Product Weight Status", "Overall Status"] + \
              [f"{m} Net Wt" for m in metals_present]

    # ---- summary
    n = len(variants)
    cnt = Counter(v["status"] for v in variants)
    sm = sum(1 for v in variants if v.get("stone_status") == "Match")
    sx = sum(1 for v in variants if v.get("stone_status") == "Mismatch")
    wm = sum(1 for v in variants if v.get("weight_status") == "Match")
    wx = sum(1 for v in variants if v.get("weight_status") == "Mismatch")
    pc = Counter(r[10] for r in prows)
    field_cnt = Counter()
    for v in variants:
        for f in v.get("stone_fields", "").split(", "):
            if f:
                field_cnt[f] += 1
    wbk = Workbook()
    wbk.remove(wbk.active)
    ws = wbk.create_sheet("Summary")
    lines = [
        ("Anaria - Catalog vs Price Calculator Comparison", ""),
        ("Generated", datetime.now().strftime("%d-%b-%Y %H:%M")),
        ("Catalog file", meta["catalog"]), ("Calculator file", meta["calculator"]),
        ("Calculator sheets used", ", ".join(meta["sheets"])),
        ("Metals compared", ", ".join(meta["metals"]) if meta["metals"] else "All"),
        ("Carat tolerance", meta["tol_carat"]), ("Net weight tolerance", meta["tol_weight"]),
        ("", ""), ("SKU CHECK (base SKU - compulsory)", "Count"),
        ("SKUs in catalog", sum(1 for r in sku_rows if r["Catalog Variants"])),
        ("SKUs in calculator", sum(1 for r in sku_rows if r["Calculator Rows"])),
        ("SKUs matched (both)", sum(1 for r in sku_rows if r["SKU Status"] == "Matched")),
        ("Only in Catalog (not in calculator)", sum(1 for r in sku_rows if r["SKU Status"] == "Only in Catalog")),
        ("Only in Calculator (not in catalog)", sum(1 for r in sku_rows if r["SKU Status"] == "Only in Calculator")),
        ("", ""), ("VARIANT LEVEL", "Count"),
        ("Catalog variants checked", n), ("Overall Matched", cnt["Matched"]),
        ("Overall Mismatched", cnt["Mismatched"]), ("Not Found in calculator", cnt["Not Found"]),
        ("Stone codes + carats: Match", sm), ("Stone codes + carats: Mismatch", sx),
        ("Net metal weight: Match", wm), ("Net metal weight: Mismatch", wx),
        ("", ""), ("PRODUCT LEVEL (base SKU)", "Count"),
        ("Products in catalog", len(prows)), ("Products Matched", pc["Matched"]),
        ("Products Mismatched", pc["Mismatched"]), ("Products Not Found", pc["Not Found"]),
        ("", ""), ("MISMATCH BY FIELD (variants)", "Count"),
    ] + [(k, v) for k, v in sorted(field_cnt.items())] + [
        ("", ""), ("COLUMN MAPPING USED (Catalog -> Calculator)", "")] + \
        [(p["label"], f"{p['cat'] or '-'}  ->  {p['calc'] or '-'}") for p in pairs]
    for a, b in lines:
        ws.append([a, b])
    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 110
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name=FONT, size=10)
            c.alignment = Alignment(horizontal="left")
        if row[1].value in ("Count",) or (row[0].value and row[1].value == "" and row[0].value.isupper()):
            for c in row:
                c.font = Font(name=FONT, bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F3864")
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    ws["A1"].fill = PatternFill(fill_type=None)

    if sku_rows:
        add_df(wbk, "SKU_Check", pd.DataFrame(sku_rows), ["SKU Status"])
    add_df(wbk, "Product_Summary", pdf, pstatus)
    add_df(wbk, "Variant_Results", vdf, status_cols)
    add_df(wbk, "Matched", vdf[vdf["Overall Status"] == "Matched"], status_cols)
    add_df(wbk, "Mismatched", vdf[vdf["Overall Status"] == "Mismatched"], status_cols)
    nf = vdf[vdf["Overall Status"] == "Not Found"]
    nf_cols = [c for c in ["Catalog Row", "Variant SKU", "Title", "Base SKU", "Metal", "Note"] if c in vdf.columns]
    add_df(wbk, "Not_Found", nf[nf_cols], ())
    ddf = pd.DataFrame(details, columns=["Variant SKU", "Base SKU", "Metal", "Calculator Style #", "Field",
                                         "Catalog Value", "Calculator Value", "Difference", "Status"])
    wsd = add_df(wbk, "Stone_Detail", ddf, ["Status"])
    for r in range(2, wsd.max_row + 1):
        if wsd.cell(row=r, column=5).value == "Net Metal Weight":
            for col in (6, 7, 8):
                wsd.cell(row=r, column=col).number_format = "0.00"
    wbk.save(path)
    return cnt, len(prows), pc


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Anaria Catalog vs Price Calculator comparison tool")
    ap.add_argument("-c", "--catalog", help="Catalog file (.csv / .xlsx)")
    ap.add_argument("-p", "--calculator", help="Price calculator workbook (.xlsx)")
    ap.add_argument("-o", "--output", help="Output Excel path")
    ap.add_argument("--catalog-sheet", help="Sheet name if catalog is .xlsx")
    ap.add_argument("--metals", default="", help="Comma separated, e.g. 9YG,14YG,18YG (default: all)")
    ap.add_argument("--tol-carat", type=float, default=0.0001, help="Carat tolerance (default 0.0001)")
    ap.add_argument("--tol-weight", type=float, default=0.0001, help="Net weight tolerance (default 0.0001)")
    ap.add_argument("--yes", action="store_true", help="No prompts: use auto-detected / saved mapping")
    a = ap.parse_args()
    interactive = not a.yes

    print("=" * 70)
    print("  ANARIA  -  Catalog vs Price Calculator Comparison")
    print("=" * 70)
    cat_path = a.catalog or ask_path("\nCatalog file path (CSV/XLSX): ")
    calc_path = a.calculator or ask_path("Calculator (Item Price) file path: ")

    print("\nLoading files ...")
    cat_df, cat_first = load_catalog(cat_path, a.catalog_sheet, interactive)
    sheets = load_calculator(calc_path, interactive)
    cat_headers = [h for h in cat_df.columns]
    print(f"  Catalog   : {len(cat_df)} rows, {len(cat_headers)} columns")
    print(f"  Calculator: {sum(len(s['rows']) for s in sheets)} rows in {len(sheets)} sheet(s)")

    sku_cat = detect_sku_column(cat_headers, {"variant sku", "sku"})
    if sku_cat is None or (interactive and not sku_cat):
        sku_cat = pick_column("Select the Variant SKU column in the catalog:", cat_headers)
    calc_union = []
    for s in sheets:
        for h in s["headers"]:
            if h and h not in calc_union:
                calc_union.append(h)
    sku_calc = detect_sku_column(calc_union, STYLE_NAMES) or pick_column(
        "Select the Style # column in the calculator:", calc_union)

    saved = {}
    if Path(CONFIG_FILE).exists():
        try:
            saved = json.loads(Path(CONFIG_FILE).read_text(encoding="utf-8"))
            print(f"  Previously saved mapping found ({CONFIG_FILE}) - using it.")
        except Exception:
            saved = {}
    pairs, calc_headers = build_default_mapping(cat_headers, sheets, saved)
    SKU_STATE[0], SKU_STATE[1] = sku_cat, sku_calc
    show_mapping(sku_cat, sku_calc, pairs)
    if interactive:
        pairs = edit_mapping(pairs, cat_headers, calc_headers)
    Path(CONFIG_FILE).write_text(json.dumps(
        {p["key"]: {"cat": p["cat"], "calc": p["calc"]} for p in pairs}, indent=2), encoding="utf-8")

    metals = [m.strip().upper() for m in a.metals.split(",") if m.strip()]
    if interactive and not a.metals:
        ans = input("\nWhich metals should be compared? (Enter = all, e.g. 9YG,14YG,18YG): ").strip()
        metals = [m.strip().upper() for m in ans.split(",") if m.strip()]

    title_col = detect_sku_column(cat_headers, {"title"})
    records = build_calc_records(sheets, sku_calc, pairs)
    print(f"\nComparing ... ({len(records)} calculator rows)")
    variants, details, skipped = run_comparison(
        cat_df, cat_first, sku_cat, pairs, records, metals, a.tol_carat, a.tol_weight, title_col)

    sku_rows = sku_check(cat_df, sku_cat, records, metals)
    sc = Counter(r["SKU Status"] for r in sku_rows)
    out = a.output or str(Path(cat_path).with_name(
        f"Anaria_Comparison_Report_{datetime.now():%Y%m%d_%H%M%S}.xlsx"))
    cnt, nprod, pc = write_report(out, variants, details, pairs, {
        "catalog": Path(cat_path).name, "calculator": Path(calc_path).name,
        "sheets": [s["name"] for s in sheets], "metals": metals,
        "tol_carat": a.tol_carat, "tol_weight": a.tol_weight}, sku_rows)

    print("\n" + "=" * 70)
    print("  RESULT")
    print("=" * 70)
    print(f"  SKU check            : matched {sc['Matched']}, only in catalog {sc['Only in Catalog']}, "
          f"only in calculator {sc['Only in Calculator']}")
    print(f"  Variants checked     : {len(variants)}   (blank SKU rows skipped: {skipped})")
    print(f"  Matched              : {cnt['Matched']}")
    print(f"  Mismatched           : {cnt['Mismatched']}")
    print(f"  Not found in calc    : {cnt['Not Found']}")
    print(f"  Products             : {nprod}  (Matched {pc['Matched']}, Mismatched {pc['Mismatched']}, "
          f"Not Found {pc['Not Found']})")
    print(f"\n  Report saved -> {out}\n")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nCancelled.")