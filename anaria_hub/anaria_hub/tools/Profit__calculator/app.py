#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Aria COGS - Metal Purity wise Profit % Tool
===========================================

Kya karta hai
-------------
1. Excel file (jaisi sample sheet hai, "USA Aria Cogs") upload karo.
2. Tool file me jitni Metal Purity hai (Silver, 10K, 14K, Brass ...) un sabki list dikhata hai.
3. Har purity ke saamne aap target "Profit %" daalte ho (jaise Silver = 15, 10K = 20).
4. "Apply" dabane par har row ke liye List Price aise nikalta hai ki sheet ke formulas
   (Referral fee, 10% ADS, Returns 20%, Discount 5%/10%, S&H) lagne ke baad
   "% Profit" (column Z = Profit / List Price) aapke target ke barabar aaye.
5. Sirf List Price wale cell badalte hain. Baaki sab formulas, dropdowns, formatting,
   dusri sheets - sab waise hi rehte hain. Naya file alag naam se save hota hai
   (original file kabhi overwrite nahi hoti) + ek report file bhi banti hai.

Dependencies (already listed in the hub requirements):
    Flask and openpyxl
Run from the Anaria Hub dashboard, or:
    python app.py
"""

import math
import os
import re
import shutil
import statistics
import threading
import time
import tempfile
import uuid
import zipfile
from datetime import datetime
from xml.sax.saxutils import unescape

import openpyxl
from flask import Flask, jsonify, render_template_string, request, send_file
from werkzeug.utils import secure_filename

# --------------------------------------------------------------------------
# Sheet ke fee rules (jo formulas USA Aria Cogs sheet me hain, unhi ki copy)
#   Referral fee : price <= 250  ->  20% of price
#                  price  > 250  ->  (price - 250) * 5% + 50
#   10% ADS      : 10% of price
#   Returns      : 20% of price
#   Discounts    : 10K / 14K / 18K -> 5% of price, baaki sab -> 10%
# Agar sheet ke formulas kabhi badle to sirf yahin badalna hai.
# --------------------------------------------------------------------------
REFERRAL_LOW_RATE = 0.20
REFERRAL_THRESHOLD = 250.0
REFERRAL_HIGH_RATE = 0.05
REFERRAL_HIGH_FIXED = 50.0
ADS_RATE = 0.10
RETURNS_RATE = 0.20
GOLD_PURITIES = {"10K", "14K", "18K"}   # sheet ke formula me ye 5% discount pate hain
GOLD_DISCOUNT = 0.05
OTHER_DISCOUNT = 0.10

# Sheet ke 18K wale formula me #REF! tha (G column). Isko $G$2 (18K gold rate) se theek karte hain.
FIX_18K_REF = True

MAX_UPLOAD_SIZE = 100 * 1024 * 1024
MAX_SESSION_AGE = 6 * 60 * 60
UPLOADS = {}
UPLOAD_LOCK = threading.Lock()

# Header ke naam (row 10 me). Alag naam ho to yahan aur naam jod sakte ho.
HDR_PURITY = ["Metal Purity"]
HDR_COGS = ["COGS With Labour Cost", "COGS"]
HDR_SHIP = ["S&H to FBA"]
HDR_PRICE = ["List Price"]
HDR_DUTY_COST = ["Cost With Duty"]
HDR_REFERRAL = ["Referral fees"]
HDR_ADS = ["10% ADS"]
HDR_RETURNS = ["RETURNS (20%)"]
HDR_DISC = ["DISCOUNTS"]
HDR_TOTAL = ["Total Cost"]
HDR_PROFIT = ["Profit/pc"]
HDR_PCT = ["% Profit"]
HDR_REMARK = ["Remark"]
HDR_SKU = ["Sku", "SKU"]


# ----------------------------- helpers ------------------------------------
def col_letter(idx0):
    """0-based index -> Excel column letters"""
    s = ""
    n = idx0 + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def col_index(letters):
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and not (
        isinstance(v, float) and math.isnan(v))


def norm_purity(v):
    return str(v).strip().upper() if v is not None else ""


def find_header(headers, names):
    low = {str(h).strip().lower(): i for i, h in headers.items() if h is not None}
    for n in names:
        if n.lower() in low:
            return low[n.lower()]
    return None


# ----------------------------- calculation --------------------------------
def discount_rate(purity_key):
    return GOLD_DISCOUNT if purity_key in GOLD_PURITIES else OTHER_DISCOUNT


def std_fee(name, price, purity_key):
    """Sheet ke standard formula ke hisab se ek fee ki value."""
    if name == "referral":
        if price <= REFERRAL_THRESHOLD:
            return price * REFERRAL_LOW_RATE
        return (price - REFERRAL_THRESHOLD) * REFERRAL_HIGH_RATE + REFERRAL_HIGH_FIXED
    if name == "ads":
        return price * ADS_RATE
    if name == "returns":
        return price * RETURNS_RATE
    return price * discount_rate(purity_key)


FEE_KEYS = ("referral", "ads", "returns", "disc")


def classify_fees(price, vals, cols, purity_key):
    """
    Har row me har fee cell 3 me se ek hota hai:
      'std'   - sheet ka standard formula (price ke saath badalta hai)
      'zero'  - cell khali hai (us SKU par ye kharcha nahi lagta, jaise discount blank)
      'fixed' - cell me alag/manual value hai (price badalne par waisi hi rehti hai)
    Return: (modes, fixed_values)  ya  (None, error_text)
    """
    modes, fixed = {}, {}
    for k in FEE_KEYS:
        idx = cols.get(k)
        val = get(vals, idx) if idx is not None else None
        if idx is None or not is_num(price) or price <= 0:
            modes[k] = "std"      # purana price nahi hai to standard maan lete hain
        elif val is None or val == "":
            modes[k] = "zero"
        elif is_num(val):
            if abs(val - std_fee(k, price, purity_key)) < 1e-6:
                modes[k] = "std"
            else:
                modes[k] = "fixed"
                fixed[k] = float(val)
        else:
            return None, "%s cell me error/text hai" % k
    return modes, fixed


def fees_at(price, purity_key, modes, fixed):
    """Diye hue price par har fee ki value (zero mode = 0)."""
    out = {}
    for k in FEE_KEYS:
        m = modes[k]
        out[k] = std_fee(k, price, purity_key) if m == "std" else (fixed[k] if m == "fixed" else 0.0)
    return out


def profit_pct_for(price, cogs, ship, purity_key, modes=None, fixed=None):
    if modes is None:
        modes, fixed = {k: "std" for k in FEE_KEYS}, {}
    f = fees_at(price, purity_key, modes, fixed)
    profit = price - (cogs + ship + sum(f.values()))
    return profit / price if price else None


def solve_price(cogs, ship, purity_key, target, modes=None, fixed=None):
    """
    Profit % = target ke liye List Price nikalta hai.   Return: (price, error_text)
    Math:  Profit% = 1 - (cogs + ship + fixed kharche)/P - (price-linked kharche ka %)
    """
    if modes is None:
        modes, fixed = {k: "std" for k in FEE_KEYS}, {}
    base = cogs + ship + sum(fixed.values())
    rate = 0.0
    if modes["ads"] == "std":
        rate += ADS_RATE
    if modes["returns"] == "std":
        rate += RETURNS_RATE
    if modes["disc"] == "std":
        rate += discount_rate(purity_key)
    if modes["referral"] != "std":
        denom = 1 - rate - target
        if denom <= 0:
            return None, "Itna profit %% possible nahi (max %.1f%% se kam rakho)" % ((1 - rate) * 100)
        return base / denom, None
    # referral standard: price <= 250 wali branch
    denom1 = 1 - rate - REFERRAL_LOW_RATE - target
    if denom1 > 0:
        p1 = base / denom1
        if p1 <= REFERRAL_THRESHOLD:
            return p1, None
    # price > 250 wali branch
    denom2 = 1 - rate - REFERRAL_HIGH_RATE - target
    if denom2 <= 0:
        return None, "Itna profit %% possible nahi (max %.1f%% se kam rakho)" % ((1 - rate - REFERRAL_HIGH_RATE) * 100)
    fixed2 = REFERRAL_HIGH_FIXED - REFERRAL_THRESHOLD * REFERRAL_HIGH_RATE
    p2 = (base + fixed2) / denom2
    if p2 <= 0:
        return None, "Price negative aa raha hai"
    return p2, None


def round_price(price, mode):
    """mode: '99' -> next .99 (profit target se kam nahi hoga), 'cent' -> upar ke paise tak"""
    if mode == "99":
        return math.ceil(price + 0.01 - 1e-9) - 0.01
    return math.ceil(price * 100 - 1e-9) / 100


# ----------------------------- reading ------------------------------------
def sheet_xml_path(zf, sheet_name):
    wb_xml = zf.read("xl/workbook.xml").decode("utf8")
    rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf8")
    rid = None
    for m in re.finditer(r"<sheet\b([^>]*)/?>", wb_xml):
        attrs = m.group(1)
        nm = re.search(r'\bname="([^"]*)"', attrs)
        if nm and unescape(nm.group(1), {"&quot;": '"', "&apos;": "'"}) == sheet_name:
            r = re.search(r'\br:id="([^"]*)"', attrs)
            rid = r.group(1) if r else None
            break
    if rid is None:
        raise ValueError("Sheet '%s' nahi mili" % sheet_name)
    for m in re.finditer(r"<Relationship\b([^>]*)/?>", rels):
        a = m.group(1)
        if re.search(r'\bId="%s"' % re.escape(rid), a):
            t = re.search(r'\bTarget="([^"]*)"', a).group(1)
            t = t.lstrip("/")
            return t if t.startswith("xl/") else "xl/" + t
    raise ValueError("Sheet ka XML path nahi mila")


def list_sheets_with_purity(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = []
    for ws in wb.worksheets:
        for r in ws.iter_rows(min_row=1, max_row=30, values_only=True):
            if any(isinstance(c, str) and c.strip().lower() == "metal purity" for c in r):
                out.append(ws.title)
                break
    wb.close()
    return out


def read_sheet(path, sheet_name):
    """Sheet ka cached data padhta hai. Return dict with header map + rows."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name]
    header_row = None
    headers = {}
    rows = {}
    for rnum, vals in enumerate(ws.iter_rows(min_row=1, values_only=True), start=1):
        if header_row is None:
            if any(isinstance(c, str) and c.strip().lower() == "metal purity" for c in vals):
                header_row = rnum
                headers = {i: v for i, v in enumerate(vals) if v is not None}
            continue
        if vals and any(v is not None for v in vals):
            rows[rnum] = vals
    wb.close()
    if header_row is None:
        raise ValueError("Is sheet me 'Metal Purity' header nahi mila")

    cols = {
        "purity": find_header(headers, HDR_PURITY),
        "cogs": find_header(headers, HDR_COGS),
        "ship": find_header(headers, HDR_SHIP),
        "price": find_header(headers, HDR_PRICE),
        "duty": find_header(headers, HDR_DUTY_COST),
        "referral": find_header(headers, HDR_REFERRAL),
        "ads": find_header(headers, HDR_ADS),
        "returns": find_header(headers, HDR_RETURNS),
        "disc": find_header(headers, HDR_DISC),
        "total": find_header(headers, HDR_TOTAL),
        "profit": find_header(headers, HDR_PROFIT),
        "pct": find_header(headers, HDR_PCT),
        "remark": find_header(headers, HDR_REMARK),
        "sku": find_header(headers, HDR_SKU),
    }
    for k in ("purity", "cogs", "ship", "price"):
        if cols[k] is None:
            raise ValueError("Header nahi mila: %s" % k)
    return {"header_row": header_row, "cols": cols, "rows": rows}


def get(vals, idx):
    if idx is None or idx >= len(vals):
        return None
    return vals[idx]


def summarize(data):
    """Purity wise count + current avg profit %."""
    c = data["cols"]
    groups = {}
    for rnum, vals in data["rows"].items():
        p = norm_purity(get(vals, c["purity"]))
        if not p:
            continue
        g = groups.setdefault(p, {"count": 0, "pcts": []})
        g["count"] += 1
        z = get(vals, c["pct"]) if c["pct"] is not None else None
        if is_num(z):
            g["pcts"].append(z)
    return groups


def model_check(data):
    """Hamara formula model vs sheet ke saved % Profit - kitni rows match nahi karti."""
    c = data["cols"]
    ok = bad = 0
    for rnum, vals in data["rows"].items():
        p = norm_purity(get(vals, c["purity"]))
        cogs, ship, price = get(vals, c["cogs"]), get(vals, c["ship"]), get(vals, c["price"])
        z = get(vals, c["pct"]) if c["pct"] is not None else None
        if not p or not (is_num(cogs) and is_num(price) and price > 0 and is_num(z)):
            continue
        modes, fixed = classify_fees(price, vals, c, p)
        if modes is None:
            bad += 1
            continue
        mine = profit_pct_for(price, cogs, ship if is_num(ship) else 0.0, p, modes, fixed)
        if mine is not None and abs(mine - z) < 1e-6:
            ok += 1
        else:
            bad += 1
    return ok, bad


# ----------------------------- plan ---------------------------------------
def build_plan(data, targets, rounding):
    """targets: {PURITY_KEY: fraction}. Return (changes, skipped)."""
    c = data["cols"]
    changes, skipped = [], []
    for rnum, vals in data["rows"].items():
        p = norm_purity(get(vals, c["purity"]))
        if p not in targets:
            continue
        sku = get(vals, c["sku"]) if c["sku"] is not None else None
        cogs = get(vals, c["cogs"])
        ship = get(vals, c["ship"])
        ship = ship if is_num(ship) else 0.0
        old_price = get(vals, c["price"])
        old_pct = get(vals, c["pct"]) if c["pct"] is not None else None
        if not is_num(cogs) or cogs <= 0:
            skipped.append((rnum, sku, p, old_price, "COGS nahi mila / 0 hai"))
            continue
        modes, fixed = classify_fees(old_price, vals, c, p)
        if modes is None:
            skipped.append((rnum, sku, p, old_price, fixed))
            continue
        raw, err = solve_price(cogs, ship, p, targets[p], modes, fixed)
        if err:
            skipped.append((rnum, sku, p, old_price, err))
            continue
        new_price = round_price(raw, rounding)
        new_pct = profit_pct_for(new_price, cogs, ship, p, modes, fixed)
        notes = []
        if modes["disc"] == "zero":
            notes.append("Discount cell khali (no discount)")
        for k in FEE_KEYS:
            if modes[k] == "fixed":
                notes.append("%s manual/fixed value" % k)
            elif modes[k] == "zero" and k != "disc":
                notes.append("%s cell khali" % k)
        changes.append({
            "row": rnum, "sku": sku, "purity": p, "cogs": cogs, "ship": ship,
            "old_price": old_price if is_num(old_price) else None,
            "old_pct": old_pct if is_num(old_pct) else None,
            "new_price": new_price, "new_pct": new_pct, "target": targets[p],
            "duty_cost": get(vals, c["duty"]) if c["duty"] is not None else None,
            "modes": modes, "fixed": fixed, "note": "; ".join(notes),
        })
    return changes, skipped


# ----------------------------- writing (XML patch) ------------------------
CELL_RE_T = r'<c r="%s"([^>]*?)(?:/>|>(.*?)</c>)'


def fmt_num(v):
    return format(float(v), ".15g")


def set_cell(row_xml, ref, value, default_style=None, create=False):
    """Row xml me ek cell ki value badalta hai (formula waisa hi rehta hai)."""
    m = re.search(CELL_RE_T % re.escape(ref), row_xml, re.S)
    if m:
        attrs = re.sub(r'\s+t="[^"]*"', "", m.group(1))
        body = m.group(2) or ""
        f = re.search(r"<f\b[^>]*?/>|<f\b[^>]*>.*?</f>", body, re.S)
        new = '<c r="%s"%s>%s<v>%s</v></c>' % (ref, attrs, f.group(0) if f else "", fmt_num(value))
        return row_xml[:m.start()] + new + row_xml[m.end():]
    if not create:
        return row_xml
    style = ' s="%s"' % default_style if default_style else ""
    new = '<c r="%s"%s><v>%s</v></c>' % (ref, style, fmt_num(value))
    letters = re.match(r"[A-Z]+", ref).group(0)
    target = col_index(letters)
    pos = None
    for cm in re.finditer(r'<c r="([A-Z]+)\d+"', row_xml):
        if col_index(cm.group(1)) > target:
            pos = cm.start()
            break
    if pos is None:
        pos = row_xml.rfind("</row>")
        if pos < 0:  # self-closing <row .../>
            return row_xml[:-2] + ">" + new + "</row>"
    return row_xml[:pos] + new + row_xml[pos:]


def has_formula(row_xml, ref):
    m = re.search(CELL_RE_T % re.escape(ref), row_xml, re.S)
    return bool(m and m.group(2) and "<f" in m.group(2))


def patch_xlsx(src, dst, sheet_name, data, changes, log):
    cols = data["cols"]
    L = {k: (col_letter(v) if v is not None else None) for k, v in cols.items()}
    by_row = {ch["row"]: ch for ch in changes}

    with zipfile.ZipFile(src) as zin:
        xml_path = sheet_xml_path(zin, sheet_name)
        xml = zin.read(xml_path).decode("utf8")

        # 18K #REF! fix
        n_ref = 0
        if FIX_18K_REF:
            xml, n_ref = re.subn(r'(&quot;18K&quot;|"18K"),#REF!', r"\1,$G$2", xml)
            if n_ref:
                log("18K formula me #REF! tha -> $G$2 se theek kiya (%d formula)" % n_ref)

        # list price sheet-level source column (R = AJn wala formula)
        src_col = None
        for rnum in sorted(by_row)[:200]:
            m = re.search(CELL_RE_T % (L["price"] + str(rnum)), xml, re.S)
            if m and m.group(2):
                f = re.search(r"<f\b[^>]*>(.*?)</f>", m.group(2), re.S)
                if f:
                    mm = re.fullmatch(r"=?\$?([A-Z]+)\$?\d+", f.group(1).strip())
                    if mm:
                        src_col = mm.group(1)
                        break
        if src_col is None:
            src_col = "AJ"
        style_m = re.search(r'<c r="%s\d+"[^>]*?\bs="(\d+)"' % src_col, xml)
        src_style = style_m.group(1) if style_m else None

        stats = {"via_src": 0, "direct": 0}

        def row_fn(m):
            rnum = int(m.group(1))
            ch = by_row.get(rnum)
            if ch is None:
                return m.group(0)
            row = m.group(0)
            price = ch["new_price"]
            pk = ch["purity"]
            ship = ch["ship"]
            cogs = ch["cogs"]
            fees = fees_at(price, pk, ch["modes"], ch["fixed"])
            total = cogs + ship + sum(fees.values())
            profit = price - total

            # 1) List price kahan likhna hai
            price_ref = L["price"] + str(rnum)
            if has_formula(row, price_ref):
                row = set_cell(row, src_col + str(rnum), price, src_style, create=True)
                stats["via_src"] += 1
            else:
                row = set_cell(row, price_ref, price, src_style, create=True)
                stats["direct"] += 1
            # 2) dependent cells ki saved value update (Excel waise bhi recalc karega)
            updates = [("price", price), ("total", total), ("profit", profit), ("pct", profit / price)]
            for k in FEE_KEYS:     # sirf standard-formula wale fee cells; khali/manual cells ko haath nahi lagate
                if ch["modes"][k] == "std":
                    updates.append((k, fees[k]))
            for key, val in updates:
                if L[key]:
                    row = set_cell(row, L[key] + str(rnum), val)
            if L["remark"] and is_num(ch["duty_cost"]):
                row = set_cell(row, L["remark"] + str(rnum), (price - ch["duty_cost"]) / price)
            return row

        xml = re.sub(r'<row r="(\d+)"[^>]*?(?:/>|>.*?</row>)', row_fn, xml, flags=re.S)
        log("List Price %d rows me (%s column se linked) aur %d rows me seedha update hua" %
            (stats["via_src"], src_col, stats["direct"]))

        wb_xml = zin.read("xl/workbook.xml").decode("utf8")
        if re.search(r"<calcPr\b[^>]*/>", wb_xml):
            wb_xml = re.sub(r"<calcPr\b[^>]*/>", '<calcPr fullCalcOnLoad="1"/>', wb_xml, count=1)
        elif "<calcPr" not in wb_xml:
            wb_xml = wb_xml.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')

        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == xml_path:
                    zout.writestr(item, xml.encode("utf8"))
                elif item.filename == "xl/workbook.xml":
                    zout.writestr(item, wb_xml.encode("utf8"))
                else:
                    zout.writestr(item, zin.read(item.filename))


def write_report(path, changes, skipped, sheet_name):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Changes"
    ws.append(["Row", "SKU", "Metal Purity", "COGS", "S&H", "Old List Price", "New List Price",
               "Old % Profit", "Target % Profit", "New % Profit", "Note"])
    for ch in changes:
        ws.append([ch["row"], ch["sku"], ch["purity"], ch["cogs"], ch["ship"], ch["old_price"],
                   ch["new_price"], ch["old_pct"], ch["target"], ch["new_pct"], ch["note"]])
    for r in ws.iter_rows(min_row=2):
        for i in (3, 4, 5, 6):
            r[i].number_format = "$#,##0.00"
        for i in (7, 8, 9):
            r[i].number_format = "0.0%"
    ws2 = wb.create_sheet("Skipped")
    ws2.append(["Row", "SKU", "Metal Purity", "Old List Price", "Reason"])
    for s in skipped:
        ws2.append(list(s))
    for w in (ws, ws2):
        for c in w[1]:
            c.font = openpyxl.styles.Font(bold=True)
        w.freeze_panes = "A2"
        for col in w.columns:
            w.column_dimensions[col[0].column_letter].width = 18
    ws3 = wb.create_sheet("Info")
    ws3.append(["Sheet", sheet_name])
    ws3.append(["Date", datetime.now().strftime("%Y-%m-%d %H:%M")])
    ws3.append(["Rows changed", len(changes)])
    ws3.append(["Rows skipped", len(skipped)])
    wb.save(path)


# ----------------------------- web UI -------------------------------------
PAGE = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Profit Calculator | Anaria Hub</title>
  <style>
    :root{color-scheme:dark;--bg:#06100b;--panel:#0b1912;--panel2:#0e2117;--line:#1e4932;
      --green:#41e697;--green2:#a4f5ca;--text:#e9f4ed;--muted:#91a99a;--red:#ff7788;--amber:#ffd27a}
    *{box-sizing:border-box}
    body{margin:0;background:radial-gradient(ellipse at 50% -20%,#143a26 0,transparent 55%),var(--bg);
      color:var(--text);font:15px/1.55 Inter,"Segoe UI",Arial,sans-serif}
    .wrap{width:min(1120px,100%);margin:auto;padding:74px 24px 48px}
    header{margin-bottom:26px}
    .eyebrow{color:var(--green);font-size:12px;font-weight:700;letter-spacing:.16em;text-transform:uppercase}
    h1{font-size:clamp(28px,4vw,40px);line-height:1.15;margin:7px 0}
    .subtitle{color:var(--muted);max-width:680px;margin:0}
    .steps{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:16px}
    .card{background:linear-gradient(145deg,rgba(16,35,24,.97),rgba(8,20,13,.97));border:1px solid var(--line);
      border-radius:14px;padding:20px;box-shadow:0 12px 35px rgba(0,0,0,.18)}
    .card h2{font-size:17px;margin:0 0 15px}
    .step{color:var(--green);font-size:12px;font-weight:700;letter-spacing:.1em;text-transform:uppercase}
    .upload-row{display:flex;align-items:center;gap:12px;flex-wrap:wrap}
    input[type=file]{min-width:0;max-width:100%;color:var(--muted)}
    select,input[type=number]{background:#07140d;color:var(--text);border:1px solid #2b5b40;border-radius:8px;
      padding:10px 12px;min-height:42px}
    select{width:100%} input[type=number]{width:120px}
    button{border:0;border-radius:8px;background:var(--green);color:#082013;font-weight:750;padding:11px 16px;
      cursor:pointer;transition:filter .15s,transform .15s}
    button:hover:not(:disabled){filter:brightness(1.08);transform:translateY(-1px)}
    button:disabled{opacity:.48;cursor:wait}
    .secondary{background:#173a27;color:var(--green2);border:1px solid #286042}
    .muted{color:var(--muted);font-size:13px}
    .file-name{overflow-wrap:anywhere;margin-top:12px}
    .sheet-row{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:10px;align-items:end}
    .field-label{display:block;color:var(--muted);font-size:12px;margin-bottom:6px}
    #targets{margin-top:16px;grid-column:1/-1}
    .summary{display:flex;gap:10px;flex-wrap:wrap;margin:15px 0}
    .pill{border:1px solid #244c36;background:#0b1c12;border-radius:999px;padding:6px 11px;color:var(--muted);font-size:13px}
    .pill strong{color:var(--green2)}
    .table-wrap{overflow:auto;border:1px solid var(--line);border-radius:10px}
    table{width:100%;border-collapse:collapse;min-width:620px}
    th,td{text-align:left;padding:12px 14px;border-bottom:1px solid #193725}
    th{background:#10241a;color:var(--green2);font-size:12px;letter-spacing:.04em}
    tbody tr:last-child td{border-bottom:0}
    tbody tr:hover{background:rgba(65,230,151,.035)}
    .purity{font-weight:700}
    .target-input{display:flex;align-items:center;gap:8px}
    .target-input input{min-height:38px}
    .target-input span{color:var(--muted)}
    .options{display:flex;align-items:center;gap:10px;margin:16px 0;color:var(--muted)}
    .options input{accent-color:var(--green);width:17px;height:17px}
    .actions{display:flex;align-items:center;gap:14px;flex-wrap:wrap}
    .status{min-height:24px;color:var(--muted);font-size:13px}
    .status.error{color:var(--red)} .status.success{color:var(--green2)}
    [hidden]{display:none!important}
    @media(max-width:760px){.wrap{padding:62px 15px 32px}.steps{grid-template-columns:1fr}.card{padding:17px}
      .sheet-row{grid-template-columns:1fr}.sheet-row button{width:100%}}
  </style>
</head>
<body>
<main class="wrap">
  <header>
    <div class="eyebrow">Anaria Hub · Finance</div>
    <h1>Profit Calculator</h1>
    <p class="subtitle">Set a target profit percentage by metal purity. The calculator updates list prices and prepares a change report without overwriting your original workbook.</p>
  </header>
  <section class="steps">
    <article class="card">
      <div class="step">Step 01</div><h2>Choose your workbook</h2>
      <div class="upload-row">
        <input id="file" type="file" accept=".xlsx,.xlsm">
        <button id="upload">Upload workbook</button>
      </div>
      <p class="muted">Excel .xlsx or .xlsm · Maximum file size 100 MB</p>
      <div id="file-name" class="file-name muted"></div>
    </article>
    <article class="card">
      <div class="step">Step 02</div><h2>Select a worksheet</h2>
      <div class="sheet-row">
        <label><span class="field-label">Worksheet containing Metal Purity</span>
          <select id="sheet" disabled><option value="">Upload a workbook first</option></select>
        </label>
        <button id="load" class="secondary" disabled>Load purity list</button>
      </div>
      <p class="muted">The original workbook stays unchanged.</p>
    </article>
    <article class="card" id="targets" hidden>
      <div class="step">Step 03</div><h2>Set target profit</h2>
      <p class="muted">Leave a target blank to skip that purity.</p>
      <div id="summary" class="summary"></div>
      <div class="table-wrap">
        <table>
          <thead><tr><th>Metal purity</th><th>Rows</th><th>Current average profit</th><th>Target profit</th></tr></thead>
          <tbody id="group-rows"></tbody>
        </table>
      </div>
      <label class="options"><input id="round99" type="checkbox" checked>
        Round prices up to end in .99 (uncheck to round up to cents)
      </label>
      <div class="actions">
        <button id="apply" disabled>Calculate &amp; download files</button>
        <span id="status" class="status" role="status" aria-live="polite"></span>
      </div>
    </article>
  </section>
</main>
<script>
  const fileInput = document.getElementById("file");
  const uploadButton = document.getElementById("upload");
  const sheetSelect = document.getElementById("sheet");
  const loadButton = document.getElementById("load");
  const targetPanel = document.getElementById("targets");
  const targetRows = document.getElementById("group-rows");
  const applyButton = document.getElementById("apply");
  const statusBox = document.getElementById("status");
  let sessionId = "";
  let filename = "";

  function setStatus(message, kind) {
    statusBox.textContent = message;
    statusBox.className = "status" + (kind ? " " + kind : "");
  }
  async function responseJson(response) {
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "Request failed.");
    return data;
  }
  function savedTargets() {
    try { return JSON.parse(localStorage.getItem("profit-targets") || "{}"); }
    catch (_) { return {}; }
  }
  function rememberTargets() {
    const targets = {};
    targetRows.querySelectorAll("input[data-purity]").forEach(input => {
      if (input.value.trim()) targets[input.dataset.purity] = input.value;
    });
    try {
      localStorage.setItem("profit-targets", JSON.stringify(targets));
      localStorage.setItem("profit-round99", document.getElementById("round99").checked ? "1" : "0");
    } catch (_) { /* Browser storage can be disabled. */ }
  }

  uploadButton.addEventListener("click", async () => {
    const file = fileInput.files[0];
    if (!file) { setStatus("Choose an Excel workbook first.", "error"); return; }
    uploadButton.disabled = true;
    setStatus("Uploading and checking workbook…");
    try {
      const body = new FormData();
      body.append("file", file);
      const data = await responseJson(await fetch("/api/upload", {method:"POST", body}));
      sessionId = data.session_id;
      filename = data.filename;
      document.getElementById("file-name").textContent = filename;
      sheetSelect.replaceChildren(...data.sheets.map(name => new Option(name, name)));
      sheetSelect.disabled = false;
      loadButton.disabled = false;
      targetPanel.hidden = true;
      setStatus("Workbook ready. Select a worksheet and load its purity list.", "success");
    } catch (error) {
      setStatus(error.message, "error");
    } finally { uploadButton.disabled = false; }
  });

  loadButton.addEventListener("click", async () => {
    if (!sessionId || !sheetSelect.value) return;
    loadButton.disabled = true;
    setStatus("Reading worksheet…");
    try {
      const data = await responseJson(await fetch("/api/load", {
        method:"POST", headers:{"Content-Type":"application/json"},
        body:JSON.stringify({session_id:sessionId, sheet:sheetSelect.value})
      }));
      targetRows.replaceChildren();
      const saved = savedTargets();
      data.groups.forEach(group => {
        const row = document.createElement("tr");
        const purity = document.createElement("td");
        purity.className = "purity";
        purity.textContent = group.purity;
        const count = document.createElement("td");
        count.textContent = group.count.toLocaleString();
        const average = document.createElement("td");
        average.textContent = group.average === null ? "—" : group.average.toFixed(1) + "%";
        const target = document.createElement("td");
        const targetWrap = document.createElement("label");
        targetWrap.className = "target-input";
        const input = document.createElement("input");
        input.type = "number"; input.step = "any"; input.min = "-99.99"; input.max = "99.99";
        input.placeholder = "e.g. 20"; input.dataset.purity = group.purity;
        if (saved[group.purity] !== undefined) input.value = saved[group.purity];
        input.addEventListener("input", rememberTargets);
        const percent = document.createElement("span"); percent.textContent = "%";
        targetWrap.append(input, percent); target.append(targetWrap);
        row.append(purity, count, average, target);
        targetRows.append(row);
      });
      document.getElementById("summary").replaceChildren(
        Object.assign(document.createElement("span"), {className:"pill", innerHTML:"Purity types: <strong>"+data.groups.length+"</strong>"}),
        Object.assign(document.createElement("span"), {className:"pill", innerHTML:"Model matched: <strong>"+data.model_ok+"</strong>"}),
        Object.assign(document.createElement("span"), {className:"pill", innerHTML:"Model differs: <strong>"+data.model_bad+"</strong>"})
      );
      targetPanel.hidden = false;
      applyButton.disabled = data.groups.length === 0;
      const note = data.model_bad ? " Some workbook rows use different/manual fee formulas." : "";
      setStatus(filename + " loaded." + note, "success");
    } catch (error) {
      setStatus(error.message, "error");
    } finally { loadButton.disabled = false; }
  });

  applyButton.addEventListener("click", async () => {
    const targets = {};
    let invalid = "";
    targetRows.querySelectorAll("input[data-purity]").forEach(input => {
      const value = input.value.trim().replace("%", "").replace(",", ".");
      if (!value) return;
      const number = Number(value);
      if (!Number.isFinite(number) || number >= 100 || number < -100) invalid = input.dataset.purity;
      else targets[input.dataset.purity] = number;
    });
    if (invalid) { setStatus("Enter a valid profit percentage below 100 for " + invalid + ".", "error"); return; }
    if (!Object.keys(targets).length) { setStatus("Enter a target for at least one purity.", "error"); return; }
    applyButton.disabled = true;
    setStatus("Calculating prices and preparing the workbook…");
    rememberTargets();
    try {
      const response = await fetch("/api/process", {
        method:"POST", headers:{"Content-Type":"application/json"},
        body:JSON.stringify({session_id:sessionId, sheet:sheetSelect.value, targets,
          round99:document.getElementById("round99").checked})
      });
      if (!response.ok) {
        const data = await response.json();
        throw new Error(data.error || "Could not create the result.");
      }
      const blob = await response.blob();
      const link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download = filename.replace(/\.(xlsx|xlsm)$/i, "") + "_profit_results.zip";
      document.body.append(link); link.click(); link.remove();
      setTimeout(() => URL.revokeObjectURL(link.href), 1000);
      setStatus("Done. Updated workbook and report downloaded together.", "success");
    } catch (error) {
      setStatus(error.message, "error");
    } finally { applyButton.disabled = false; }
  });

  document.getElementById("round99").checked = localStorage.getItem("profit-round99") !== "0";
  document.getElementById("round99").addEventListener("change", rememberTargets);
</script>
</body>
</html>"""

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_SIZE


@app.errorhandler(413)
def upload_too_large(_error):
    return jsonify(error="Workbook exceeds the 100 MB upload limit."), 413


def cleanup_uploads():
    cutoff = time.time() - MAX_SESSION_AGE
    with UPLOAD_LOCK:
        expired = [
            session_id for session_id, state in UPLOADS.items()
            if state["last_used"] < cutoff
        ]
        for session_id in expired:
            state = UPLOADS.pop(session_id)
            shutil.rmtree(state["directory"], ignore_errors=True)


def get_upload(session_id):
    cleanup_uploads()
    with UPLOAD_LOCK:
        state = UPLOADS.get(session_id)
        if state is not None:
            state["last_used"] = time.time()
        return state


@app.get("/")
def home():
    return render_template_string(PAGE)


@app.post("/api/upload")
def upload_workbook():
    upload = request.files.get("file")
    if upload is None or not upload.filename:
        return jsonify(error="Choose an Excel workbook to upload."), 400
    filename = secure_filename(upload.filename)
    if os.path.splitext(filename)[1].lower() not in (".xlsx", ".xlsm"):
        return jsonify(error="Only .xlsx and .xlsm workbooks are supported."), 400

    cleanup_uploads()
    directory = tempfile.mkdtemp(prefix="profit_calculator_")
    path = os.path.join(directory, filename or "workbook.xlsx")
    try:
        upload.save(path)
        sheets = list_sheets_with_purity(path)
        if not sheets:
            shutil.rmtree(directory, ignore_errors=True)
            return jsonify(error="No worksheet with a 'Metal Purity' column was found."), 400
    except Exception as exc:
        shutil.rmtree(directory, ignore_errors=True)
        return jsonify(error="Could not read the workbook: %s" % exc), 400

    session_id = uuid.uuid4().hex
    with UPLOAD_LOCK:
        UPLOADS[session_id] = {
            "directory": directory,
            "path": path,
            "filename": filename,
            "sheets": sheets,
            "last_used": time.time(),
        }
    return jsonify(session_id=session_id, filename=filename, sheets=sheets)


@app.post("/api/load")
def load_workbook_sheet():
    payload = request.get_json(silent=True) or {}
    state = get_upload(payload.get("session_id", ""))
    if state is None:
        return jsonify(error="Workbook upload expired. Please upload it again."), 400
    sheet = payload.get("sheet")
    if sheet not in state["sheets"]:
        return jsonify(error="Choose a valid worksheet."), 400
    try:
        data = read_sheet(state["path"], sheet)
        groups = summarize(data)
        model_ok, model_bad = model_check(data)
    except Exception as exc:
        app.logger.exception("Could not load uploaded worksheet")
        return jsonify(error="Could not load worksheet: %s" % exc), 400

    result = []
    for purity, group in sorted(groups.items(), key=lambda item: (-item[1]["count"], item[0])):
        average = statistics.mean(group["pcts"]) * 100 if group["pcts"] else None
        result.append({"purity": purity, "count": group["count"], "average": average})
    return jsonify(groups=result, model_ok=model_ok, model_bad=model_bad)


@app.post("/api/process")
def process_workbook():
    payload = request.get_json(silent=True) or {}
    state = get_upload(payload.get("session_id", ""))
    if state is None:
        return jsonify(error="Workbook upload expired. Please upload it again."), 400
    sheet = payload.get("sheet")
    if sheet not in state["sheets"]:
        return jsonify(error="Choose a valid worksheet."), 400

    raw_targets = payload.get("targets")
    if not isinstance(raw_targets, dict) or not raw_targets:
        return jsonify(error="Enter a target for at least one purity."), 400
    targets = {}
    for purity, value in raw_targets.items():
        if not isinstance(purity, str):
            return jsonify(error="Invalid purity in target list."), 400
        try:
            percent = float(str(value).replace("%", "").replace(",", "."))
        except ValueError:
            return jsonify(error="Target for %s must be a number." % purity), 400
        if not math.isfinite(percent) or percent >= 100 or percent < -100:
            return jsonify(error="Target for %s must be below 100%% and at least -100%%." % purity), 400
        targets[norm_purity(purity)] = percent / 100.0

    try:
        data = read_sheet(state["path"], sheet)
        groups = summarize(data)
        unknown = sorted(set(targets) - set(groups))
        if unknown:
            return jsonify(error="Unknown metal purity: %s" % ", ".join(unknown)), 400
    except Exception:
        app.logger.exception("Could not read workbook for profit calculation")
        return jsonify(error="Could not read the selected worksheet."), 400

    output_dir = tempfile.mkdtemp(prefix="profit_results_")
    try:
        rounding = "99" if payload.get("round99", True) is True else "cent"
        changes, skipped = build_plan(data, targets, rounding)
        base_name = os.path.splitext(state["filename"])[0] or "workbook"
        extension = os.path.splitext(state["filename"])[1].lower()
        output_path = os.path.join(output_dir, base_name + "_profit_updated" + extension)
        report_path = os.path.join(output_dir, base_name + "_profit_report.xlsx")
        patch_xlsx(state["path"], output_path, sheet, data, changes, app.logger.info)
        write_report(report_path, changes, skipped, sheet)

        archive_path = os.path.join(output_dir, "profit_results.zip")
        with zipfile.ZipFile(archive_path, "w", zipfile.ZIP_DEFLATED) as archive:
            archive.write(output_path, os.path.basename(output_path))
            archive.write(report_path, os.path.basename(report_path))
        response = send_file(archive_path, as_attachment=True,
                             download_name=base_name + "_profit_results.zip",
                             mimetype="application/zip")
        response.call_on_close(lambda: shutil.rmtree(output_dir, ignore_errors=True))
        return response
    except Exception:
        shutil.rmtree(output_dir, ignore_errors=True)
        app.logger.exception("Profit calculation failed")
        return jsonify(error="Calculation failed. Check the workbook and try again."), 500


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5110, debug=False, threaded=True)
