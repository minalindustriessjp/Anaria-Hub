"""
Jewellery Listing Generator  (v2)
 - Tab 1: Single image  -> Name + Shopify HTML description + Tags
 - Tab 2: Bulk Excel    -> sample Excel download, fill it, upload it, get the SAME Excel back
                           with Product Name / Description (HTML) / Tags / Status filled in.

Run:
    pip install -r requirements.txt
    export ANTHROPIC_API_KEY=your_key      (Windows: set ANTHROPIC_API_KEY=your_key)
    streamlit run app_v2.py
"""

import base64
import csv
import io
import json
import os
import re
import zipfile
from html import escape
from pathlib import Path

import anthropic
import requests
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from PIL import Image

MODEL = os.getenv("CLAUDE_MODEL", "claude-sonnet-5-5")
USED_NAMES_FILE = Path("used_names.json")  # remembers names so they never repeat

CATEGORIES = ["Auto-detect", "Ring", "Earrings", "Pendant", "Necklace", "Bracelet", "Bangle", "Anklet", "Nose Pin", "Brooch", "Other"]

# Excel columns
INPUT_COLS = ["SKU", "Image", "Category", "Stone Shape", "Style", "Setting", "Carat (CTW)", "Metal", "Extra Notes"]
OUTPUT_COLS = ["Product Name", "Description (HTML)", "Tags", "Status"]

SYSTEM_PROMPT = """You are a senior jewellery copywriter and e-commerce cataloguer for a lab-grown diamond jewellery brand selling on Shopify.
You will receive ONE product photo (and sometimes optional details typed by the merchant).
Return ONLY a valid JSON object, no markdown, no commentary.

JSON keys:
- "modern_name": ONE modern, elegant, single-word feminine/unisex first name (e.g. Aria, Elara, Zoya, Nova, Saanvi, Liora). It must be NEW and must NOT be in the "already used names" list. Never use a brand or celebrity name.
- "stone_shape": main stone shape in Title Case (Round, Oval, Pear, Emerald, Princess, Cushion, Marquise, Heart, Radiant, Asscher, Baguette, Trillion, etc.)
- "style": jewellery style in 1-2 words (Solitaire, Halo, Three Stone, Cluster, Tennis, Eternity, Bezel, Pave, Stud, Hoop, Drop, Huggie, Cocktail, Vintage, Minimalist, etc.)
- "category": Ring / Earrings / Pendant / Necklace / Bracelet / Bangle / Anklet / etc.
- "stone_line": text for the bullet "stone shape + diamond or gemstone". Examples: "Oval Diamond", "Round Diamond & Emerald Gemstone". Use "Gemstone" only if a clearly coloured stone is visible.
- "setting": setting type in Title Case (Prong Setting, Bezel Setting, Halo Setting, Pave Setting, Channel Setting, Cluster Setting, etc.)
- "paragraph_1": EXACTLY about 4 lines (55-65 words). Describe the design, stone shape, overall look and craftsmanship.
- "paragraph_2": EXACTLY about 4 lines (55-65 words). Describe the feel, comfort, styling ideas, occasions and gifting.
- "tags": 12-18 Shopify tags (short): category, stone shape, style, setting, occasion, "lab grown diamond", "igi certified", gifting etc.

STRICT RULES (jewellery sensitivity):
1. Never guess or claim metal type/purity (gold, silver, platinum, 14k, 18k) unless the merchant typed it. If not given, do not mention any metal.
2. Never invent carat weight, dimensions, weight, price, or colour/clarity grade. Only use what the merchant typed.
3. Always treat diamonds as lab-grown. Never write "natural" or "mined" diamonds.
4. Do not make medical, astrology or investment claims. No exaggerated words like "flawless" or "perfect diamond".
5. If the photo is unclear, choose the most visually likely value and stay generic.
6. Paragraphs: plain text only, no HTML, no bullet points, no emojis.
7. If the merchant gave details (stone shape, style, setting, category, notes), they override what you see in the image.
"""


# ----------------------------- core helpers -----------------------------
def load_used_names():
    if USED_NAMES_FILE.exists():
        try:
            return json.loads(USED_NAMES_FILE.read_text(encoding="utf-8"))
        except Exception:
            return []
    return []


def save_used_name(name):
    names = load_used_names()
    if name.lower() not in [n.lower() for n in names]:
        names.append(name)
        USED_NAMES_FILE.write_text(json.dumps(names, ensure_ascii=False, indent=2), encoding="utf-8")


def image_to_b64(file_bytes, max_side=1568):
    img = Image.open(io.BytesIO(file_bytes)).convert("RGB")
    img.thumbnail((max_side, max_side))
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=90)
    return base64.b64encode(buf.getvalue()).decode()


def parse_json(text):
    text = re.sub(r"^```(?:json)?|```$", "", text.strip(), flags=re.MULTILINE).strip()
    match = re.search(r"\{.*\}", text, re.DOTALL)
    return json.loads(match.group(0) if match else text)


def ask_claude(client, file_bytes, extra, used_names):
    extra_lines = [f"- {k}: {v}" for k, v in extra.items() if v]
    extra_text = "\n".join(extra_lines) if extra_lines else "None provided."
    user_text = (
        f"Already used names (do NOT reuse): {', '.join(used_names[-300:]) or 'none'}\n\n"
        f"Merchant's optional details:\n{extra_text}\n\n"
        "Analyse the product image and return the JSON."
    )
    resp = client.messages.create(
        model=MODEL,
        max_tokens=1500,
        system=SYSTEM_PROMPT,
        messages=[{
            "role": "user",
            "content": [
                {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": image_to_b64(file_bytes)}},
                {"type": "text", "text": user_text},
            ],
        }],
    )
    return parse_json("".join(b.text for b in resp.content if b.type == "text"))


def generate(client, file_bytes, extra):
    """extra keys: Category, Stone shape, Style, Setting, Carat (CTW), Metal, Extra notes"""
    used = load_used_names()
    used_lower = {n.lower() for n in used}
    data = None
    for _ in range(3):  # retry if the model repeats a name
        data = ask_claude(client, file_bytes, extra, used)
        if data["modern_name"].strip().lower() not in used_lower:
            break
        used.append(data["modern_name"])
    save_used_name(data["modern_name"].strip())
    return build_output(data, extra)


def build_output(d, extra):
    shape = (extra.get("Stone shape") or d["stone_shape"]).strip().title()
    style = (extra.get("Style") or d["style"]).strip().title()
    cat_in = extra.get("Category")
    category = (cat_in if cat_in not in (None, "", "Auto-detect") else d["category"]).strip().title()
    setting = (extra.get("Setting") or d["setting"]).strip().title()
    if extra.get("Setting") and "setting" not in setting.lower():
        setting += " Setting"
    stone_line = d["stone_line"].strip()
    if extra.get("Stone shape"):
        stone_line = f"{shape} Diamond"
    ctw_raw = str(extra.get("Carat (CTW)") or "").strip().lower().replace("ctw", "").strip()
    ctw = f"{float(ctw_raw):.2f} CTW" if re.fullmatch(r"\d+(\.\d+)?", ctw_raw) else "0.00 CTW"

    name = re.sub(r"\s+", " ", f"{d['modern_name'].strip().title()} {shape} Diamond {style} {category}")

    html = (
        f"<p>{escape(d['paragraph_1'].strip())}</p>\n"
        f"<p>{escape(d['paragraph_2'].strip())}</p>\n"
        f"<p><strong>Details</strong></p>\n"
        f"<ul>\n"
        f"  <li>{escape(ctw)}</li>\n"
        f"  <li>IGI-Certified Lab-Grown Diamonds</li>\n"
        f"  <li>{escape(stone_line)}</li>\n"
        f"  <li>{escape(setting)}</li>\n"
        f"  <li>Perfect for Everyday &amp; Special Occasion Wear</li>\n"
        f"</ul>"
    )
    tags = ", ".join(dict.fromkeys(t.strip() for t in d["tags"] if t.strip()))
    return {"name": name, "html": html, "tags": tags, "category": category}


def to_shopify_csv(rows):
    out = io.StringIO()
    w = csv.writer(out)
    w.writerow(["Handle", "Title", "Body (HTML)", "Type", "Tags", "Published"])
    for r in rows:
        handle = re.sub(r"[^a-z0-9]+", "-", r["name"].lower()).strip("-")
        w.writerow([handle, r["name"], r["html"], r["category"], r["tags"], "FALSE"])
    return out.getvalue().encode("utf-8-sig")


# ----------------------------- Excel helpers -----------------------------
def make_sample_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "Products"
    head_fill = PatternFill("solid", fgColor="1F3A5F")
    out_fill = PatternFill("solid", fgColor="7A5C1E")
    for i, col in enumerate(INPUT_COLS + OUTPUT_COLS, start=1):
        c = ws.cell(row=1, column=i, value=col)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = head_fill if col in INPUT_COLS else out_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
    widths = [12, 26, 14, 14, 14, 16, 12, 18, 30, 28, 60, 40, 22]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w

    examples = [
        ["SKU-001", "ring1.jpg", "Ring", "Oval", "Halo", "Prong", 1.5, "14K White Gold", "Everyday wear ring"],
        ["SKU-002", "https://example.com/earring2.jpg", "Auto-detect", "", "", "", "", "", ""],
    ]
    for r, row in enumerate(examples, start=2):
        for c, v in enumerate(row, start=1):
            ws.cell(row=r, column=c, value=v)

    dv = DataValidation(type="list", formula1='"' + ",".join(CATEGORIES) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("C2:C1000")
    ws.freeze_panes = "A2"

    info = wb.create_sheet("Instructions")
    lines = [
        "HOW TO USE",
        "1. 'Products' sheet me har product ki ek row bharo. Blue columns = aapka input, Brown columns = tool khud bharega.",
        "2. IMAGE ke 3 tareeke (kisi ek se kaam chalega):",
        "   a) Image column me file ka naam likho (e.g. ring1.jpg) aur app me images / ZIP upload karo.",
        "   b) Image column me direct image URL (https://...) daalo.",
        "   c) Image column khali chhodo aur image ko Excel me us row par paste/insert karo (floating image).",
        "3. Sirf Image zaroori hai. Baaki columns optional hain; bharoge to image se detect hue data ko override karenge.",
        "4. Carat (CTW) sirf number likho, jaise 1.5. Khali rahega to description me 0.00 CTW aayega.",
        "5. Metal sirf tab bharo jab pakka ho. Khali hone par description me koi metal mention nahi hoga.",
        "6. Sample ki 2 example rows delete kar dena.",
        "7. File upload karke Generate dabao. Wahi Excel wapas milegi jisme Product Name, Description (HTML), Tags aur Status bhare honge.",
        "8. Jin rows me Product Name pehle se bhara hai wo skip hongi (jab tak 'Overwrite' tick na karo).",
    ]
    for i, t in enumerate(lines, start=1):
        info.cell(row=i, column=1, value=t)
    info["A1"].font = Font(bold=True, size=13)
    info.column_dimensions["A"].width = 120

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def collect_uploaded_images(files):
    """files: list of uploaded image files and/or ZIPs -> {lowercase filename: bytes}"""
    store = {}
    for f in files or []:
        if f.name.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(f.getvalue())) as z:
                for n in z.namelist():
                    if n.lower().endswith((".jpg", ".jpeg", ".png", ".webp")) and not n.endswith("/"):
                        store[os.path.basename(n).lower()] = z.read(n)
        else:
            store[f.name.lower()] = f.getvalue()
    return store


def fetch_url(url):
    r = requests.get(url, timeout=30, headers={"User-Agent": "Mozilla/5.0"})
    r.raise_for_status()
    return r.content


def process_excel(excel_bytes, image_store, client, overwrite, progress_cb):
    wb = load_workbook(io.BytesIO(excel_bytes))
    ws = wb["Products"] if "Products" in wb.sheetnames else wb.worksheets[0]

    headers = {str(c.value).strip().lower(): c.column for c in ws[1] if c.value}
    for col in OUTPUT_COLS:  # add output columns if the user's sheet doesn't have them
        if col.lower() not in headers:
            idx = ws.max_column + 1
            ws.cell(row=1, column=idx, value=col).font = Font(bold=True)
            headers[col.lower()] = idx
    col_of = lambda name: headers.get(name.lower())

    # images pasted inside Excel (floating images), keyed by row number
    embedded = {}
    for img in getattr(ws, "_images", []):
        try:
            embedded[img.anchor._from.row + 1] = img._data()
        except Exception:
            pass

    def cell(row, name):
        c = col_of(name)
        v = ws.cell(row=row, column=c).value if c else None
        return "" if v is None else str(v).strip()

    rows = [r for r in range(2, ws.max_row + 1)
            if cell(r, "Image") or r in embedded or cell(r, "Category") or cell(r, "Stone Shape")]
    results, stats = [], {"done": 0, "skipped": 0, "failed": 0}

    for n, r in enumerate(rows, start=1):
        status_cell = ws.cell(row=r, column=col_of("Status"))
        try:
            if cell(r, "Product Name") and not overwrite:
                status_cell.value = "Skipped (already done)"
                stats["skipped"] += 1
                continue

            ref = cell(r, "Image")
            if ref.lower().startswith("http"):
                img_bytes = fetch_url(ref)
            elif ref:
                img_bytes = image_store.get(os.path.basename(ref).lower())
                if img_bytes is None:
                    raise FileNotFoundError(f"Image '{ref}' upload nahi hui")
            elif r in embedded:
                img_bytes = embedded[r]
            else:
                raise FileNotFoundError("Image nahi mili")

            extra = {
                "Category": cell(r, "Category"),
                "Stone shape": cell(r, "Stone Shape"),
                "Style": cell(r, "Style"),
                "Setting": cell(r, "Setting"),
                "Carat (CTW)": cell(r, "Carat (CTW)"),
                "Metal (merchant confirmed)": cell(r, "Metal"),
                "Extra notes": cell(r, "Extra Notes"),
            }
            out = generate(client, img_bytes, extra)
            ws.cell(row=r, column=col_of("Product Name"), value=out["name"])
            html_cell = ws.cell(row=r, column=col_of("Description (HTML)"), value=out["html"])
            html_cell.alignment = Alignment(wrap_text=True, vertical="top")
            ws.cell(row=r, column=col_of("Tags"), value=out["tags"])
            status_cell.value = "Done"
            stats["done"] += 1
            results.append(out)
        except Exception as e:
            status_cell.value = f"Error: {e}"[:200]
            stats["failed"] += 1
        finally:
            progress_cb(n / max(len(rows), 1))

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), results, stats


# ----------------------------- UI -----------------------------
st.set_page_config(page_title="Jewellery Listing Generator", page_icon="💎", layout="wide")
st.title("💎 Jewellery Listing Generator")
st.caption("Image se Product Name + Shopify HTML Description + Tags. Single bhi, Excel se bulk bhi.")

with st.sidebar:
    api_key = st.text_input("Anthropic API Key", value=os.getenv("ANTHROPIC_API_KEY", ""), type="password")
    st.markdown(f"**Model:** `{MODEL}`")
    st.markdown(f"**Used names saved:** {len(load_used_names())}")
    if st.button("Used names reset karo"):
        USED_NAMES_FILE.unlink(missing_ok=True)
        st.rerun()

tab_single, tab_bulk = st.tabs(["🖼️ Single / Few Images", "📊 Bulk via Excel"])

# ---------- Single ----------
with tab_single:
    files = st.file_uploader("Product images upload karo", type=["jpg", "jpeg", "png", "webp"],
                             accept_multiple_files=True, key="single_up")
    if "results" not in st.session_state:
        st.session_state.results = {}

    extras = {}
    for f in files or []:
        key = f"{f.name}_{f.size}"
        c1, c2 = st.columns([1, 2])
        with c1:
            st.image(f, use_container_width=True)
        with c2:
            with st.expander("➕ Additional details (optional)"):
                a, b = st.columns(2)
                extras[key] = {
                    "Category": a.selectbox("Category", CATEGORIES, key=f"cat_{key}"),
                    "Stone shape": a.text_input("Stone shape (e.g. Oval)", key=f"shape_{key}"),
                    "Style": a.text_input("Style (e.g. Halo)", key=f"style_{key}"),
                    "Setting": b.text_input("Setting (e.g. Prong)", key=f"set_{key}"),
                    "Carat (CTW)": b.text_input("Carat CTW (e.g. 1.50)", key=f"ctw_{key}"),
                    "Metal (merchant confirmed)": b.text_input("Metal (e.g. 14K White Gold)", key=f"metal_{key}"),
                    "Extra notes": st.text_area("Extra notes", key=f"notes_{key}", height=68),
                }
            if key in st.session_state.results:
                r = st.session_state.results[key]
                st.subheader(r["name"])
                st.text_area("Shopify HTML (Description me paste karo)", r["html"], height=260, key=f"html_{key}")
                st.text_input("Tags", r["tags"], key=f"tags_{key}")
                with st.expander("Preview"):
                    st.markdown(r["html"], unsafe_allow_html=True)
        st.divider()

    if files and st.button("✨ Generate", type="primary", key="gen_single"):
        if not api_key:
            st.error("Sidebar me Anthropic API key daalo.")
        else:
            client = anthropic.Anthropic(api_key=api_key)
            bar = st.progress(0.0)
            for i, f in enumerate(files):
                key = f"{f.name}_{f.size}"
                try:
                    st.session_state.results[key] = generate(client, f.getvalue(), extras.get(key, {}))
                except Exception as e:
                    st.error(f"{f.name}: {e}")
                bar.progress((i + 1) / len(files))
            st.rerun()

    if st.session_state.results:
        st.download_button("⬇️ Shopify CSV download karo", to_shopify_csv(list(st.session_state.results.values())),
                           file_name="jewellery_products.csv", mime="text/csv")

# ---------- Bulk Excel ----------
with tab_bulk:
    st.markdown("**Step 1:** Sample Excel download karo, products ki details bharo.")
    st.download_button("⬇️ Sample Excel download karo", make_sample_excel(),
                       file_name="jewellery_sample.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    st.markdown("**Step 2:** Bhari hui Excel upload karo.")
    excel_file = st.file_uploader("Excel (.xlsx)", type=["xlsx"], key="bulk_excel")

    st.markdown("**Step 3:** Agar Image column me file ke naam likhe hain to images ya ZIP upload karo "
                "(URL ya Excel me pasted images ho to ye skip kar sakte ho).")
    img_files = st.file_uploader("Images / ZIP", type=["jpg", "jpeg", "png", "webp", "zip"],
                                 accept_multiple_files=True, key="bulk_imgs")
    overwrite = st.checkbox("Jin rows me Product Name pehle se hai unhe bhi dobara generate karo")

    if excel_file and st.button("🚀 Generate for all rows", type="primary", key="gen_bulk"):
        if not api_key:
            st.error("Sidebar me Anthropic API key daalo.")
        else:
            client = anthropic.Anthropic(api_key=api_key)
            bar = st.progress(0.0, text="Processing...")
            store = collect_uploaded_images(img_files)
            out_bytes, res, stats = process_excel(excel_file.getvalue(), store, client, overwrite,
                                                  lambda p: bar.progress(min(p, 1.0), text="Processing..."))
            st.session_state.bulk_out = {"xlsx": out_bytes, "results": res, "stats": stats}

    if "bulk_out" in st.session_state:
        o = st.session_state.bulk_out
        s = o["stats"]
        st.success(f"Done: {s['done']}  |  Skipped: {s['skipped']}  |  Failed: {s['failed']}")
        if s["failed"]:
            st.warning("Failed rows ka reason Excel ke 'Status' column me likha hai.")
        d1, d2 = st.columns(2)
        d1.download_button("⬇️ Filled Excel download karo", o["xlsx"], file_name="jewellery_products_filled.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        if o["results"]:
            d2.download_button("⬇️ Shopify CSV download karo", to_shopify_csv(o["results"]),
                               file_name="jewellery_products_shopify.csv", mime="text/csv")
            with st.expander("Preview (pehle 3 products)"):
                for r in o["results"][:3]:
                    st.subheader(r["name"])
                    st.markdown(r["html"], unsafe_allow_html=True)
                    st.caption(r["tags"])
