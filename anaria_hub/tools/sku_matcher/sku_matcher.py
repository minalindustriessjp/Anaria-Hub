# """PLACEHOLDER for: SKU Matcher (OCR)  -  isko apne Streamlit code se replace kar do."""
# import streamlit as st

# st.title("SKU Matcher (OCR)")
# st.write("Placeholder - paste your code in tools/sku_matcher/sku_matcher.py")



"""
SKU Matcher v2 - Catalogue SKU -> Website SKU   (image se SKU padhne ke liye OCR ke saath)

Catalogue SKU        Website SKU
Ring      CMR34780   R34780
Earring   CME7845    E7845
Bracelet  CMWB3423   BR3423
Necklace  CSMN2384   NCK2384

Setup (ek baar):
    pip install streamlit requests beautifulsoup4 pandas openpyxl pypdf pillow pytesseract
    + Tesseract OCR install karein (Windows):
      https://github.com/UB-Mannheim/tesseract/wiki  (default folder me install karein)

UI: terminal/code look + live % progress.
Website side: URL ya Excel/CSV sheet dono chalega. SKU converted (R3492) ya as-is (CMR3492) dono match honge.

Run:
    python -m streamlit run sku_matcher.py
"""

import io
import os
import re
import shutil
from collections import Counter
import html as htmllib
from datetime import datetime
from collections import deque
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests
import streamlit as st
from bs4 import BeautifulSoup
from PIL import Image, ImageOps
from pypdf import PdfReader

# ---------------- SKU RULES ----------------
# catalogue prefix -> (website prefix, product type)
PREFIX_MAP = {
    "CMWB": ("BR", "Bracelet"),
    "CSMN": ("NCK", "Necklace"),
    "CMR": ("R", "Ring"),
    "CME": ("E", "Earring"),
}

# Catalogue SKU (OCR ki chhoti galtiyon ke liye thoda tolerant: "C M R", O/0, I/1)
CAT_RE = re.compile(
    r"(?<![A-Za-z0-9])(C\s?M\s?W\s?B|C\s?S\s?M\s?N|C\s?M\s?R|C\s?M\s?E)\s?([0-9][0-9OoIl]{2,5})(?![A-Za-z0-9])",
    re.I,
)
# OCR ke confusable letters (O, I, l) wale SKU-jaise tokens (jaise CMR9IO0930) - ye galat padhe hue hote hain
CONFUSABLE_RE = re.compile(
    r"(?<![A-Za-z0-9])(?:C\s?M\s?W\s?B|C\s?S\s?M\s?N|C\s?M\s?R|C\s?M\s?E)\s?[0-9]*[OoIl][0-9OoIl]*(?![A-Za-z0-9])",
    re.I,
)
SKU_WORD_RE = re.compile(r"^[CcGgSs][A-Za-z]{1,3}[0-9OoIl]")
# Website SKU: R34780, E7845, BR3423, NCK2384
WEB_RE = re.compile(r"(?<![A-Za-z0-9])(NCK|BR|R|E)(\d{3,7})(?![A-Za-z0-9])", re.I)

# Website/sheet par kabhi kabhi catalogue wala SKU as-it-is bhi hota hai (CMR3492)
WEB_ASIS_RE = re.compile(r"(?<![A-Za-z0-9])(CMWB|CSMN|CMR|CME)(\d{3,7})(?![A-Za-z0-9])", re.I)


def find_web_skus(text: str) -> list:
    """Website/sheet text me dono tarah ke SKU nikalta hai:
    converted (R3492, E7845, BR3423, NCK2384) aur as-is (CMR3492, CME7845, CMWB3423, CSMN2384)"""
    out = [p.upper() + n for p, n in WEB_RE.findall(text)]
    out += [p.upper() + n for p, n in WEB_ASIS_RE.findall(text)]
    return out


HEADERS = {"User-Agent": "Mozilla/5.0 (SKU-Matcher)"}
IMG_EXT = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff")

TESS_INSTALL_MSG = (
    "Tesseract OCR install nahi mila. Install karein: "
    "https://github.com/UB-Mannheim/tesseract/wiki  (default folder me), "
    "phir `pip install pytesseract` aur app dobara chalayein."
)


# ---------------- OCR ----------------
def setup_tesseract():
    import pytesseract
    if shutil.which("tesseract"):
        return pytesseract
    for p in [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.expanduser(r"~\AppData\Local\Programs\Tesseract-OCR\tesseract.exe"),
    ]:
        if os.path.exists(p):
            pytesseract.pytesseract.tesseract_cmd = p
            return pytesseract
    raise RuntimeError(TESS_INSTALL_MSG)


STRICT_SKU_RE = re.compile(r"(CMWB|CSMN|CMR|CME)\d{3,6}")
ROWS_BLOCK_RE = re.compile(r"<<<ROWS>>>(.*?)<<<END>>>", re.S)
OCR_DEBUG = []  # har image ka raw OCR text (galti dhoondhne ke liye)


def _flatten(img: Image.Image) -> Image.Image:
    """Transparent PNG ko white background par rakhta hai (warna text kala background me kho jata hai)."""
    if img.mode in ("RGBA", "LA", "P"):
        img = img.convert("RGBA")
        bg = Image.new("RGBA", img.size, (255, 255, 255, 255))
        bg.alpha_composite(img)
        img = bg
    return img.convert("RGB")


def _vote_sku(pt, gray, box):
    """Ek SKU word ko alag-alag size / mode se padhkar sabse zyada baar aaya hua SKU chunta hai."""
    x, y, bw, bh = box
    pad = max(6, bh // 3)
    crop = gray.crop((max(x - pad, 0), max(y - pad, 0),
                      min(x + bw + pad, gray.width), min(y + bh + pad, gray.height)))
    reads = []
    for H in (70, 100):
        c = crop.resize((max(int(crop.width * H / max(crop.height, 1)), 1), H), Image.LANCZOS)
        c = ImageOps.expand(c, border=24, fill=255)
        for psm in (8, 13):  # 8 = single word, 13 = raw line
            t = pt.image_to_string(
                c, config=f"--oem 3 --psm {psm} -c tessedit_char_whitelist=CMREWBSN0123456789")
            t = re.sub(r"\s", "", t)
            if STRICT_SKU_RE.fullmatch(t):
                reads.append(t)
    return Counter(reads).most_common(1)[0][0] if reads else None


def ocr_image(img: Image.Image) -> str:
    pt = setup_tesseract()
    img = _flatten(img)
    w, h = img.size
    if w < 2400:  # chhoti image ko bada karne se OCR behtar hota hai
        scale = 2400 / w
        img = img.resize((int(w * scale), int(h * scale)), Image.LANCZOS)
    gray = ImageOps.autocontrast(img.convert("L"))

    # Pass 1: poori image padho (2 tarike se)
    raw = [pt.image_to_string(gray, config=f"--oem 3 --psm {psm}") for psm in (11, 6)]
    OCR_DEBUG.append("\n".join(raw))

    # Pass 2: words + unki position
    d = pt.image_to_data(gray, config="--oem 3 --psm 11", output_type=pt.Output.DICT)
    words, boxes = [], []
    for k, t in enumerate(d["text"]):
        t = (t or "").strip()
        if not t:
            continue
        try:
            conf = float(d["conf"][k])
        except Exception:
            conf = 0.0
        wd = {"text": t, "conf": conf, "x": d["left"][k], "y": d["top"][k], "w": d["width"][k], "h": d["height"][k]}
        core = t.strip(" -_.,:;|'\"()[]")
        if len(core) >= 6 and SKU_WORD_RE.match(core):
            wd["core"] = core
            boxes.append(wd)
        else:
            words.append(wd)
    if not boxes:
        return "\n".join(raw)  # position wala tareeka kaam nahi aaya -> seedha raw text

    # Har SKU box ko vote se sahi padho
    for b in boxes:
        sku = _vote_sku(pt, gray, (b["x"], b["y"], b["w"], b["h"]))
        if not sku:
            sku = next(iter(extract_catalogue_skus(b["core"])), None)
        b["sku"] = sku
        b["det"] = []
    boxes = [b for b in boxes if b["sku"]]
    if not boxes:
        return "\n".join(raw)

    # Column ki chaudai: ek hi row ke do SKU ke beech ka aadha fasla
    pitches = [abs(a["x"] - b["x"]) for a in boxes for b in boxes if a is not b and abs(a["y"] - b["y"]) < a["h"]]
    tol = 0.5 * min(pitches) if pitches else 1.5 * max(b["w"] for b in boxes) + 100

    # Har SKU ke niche (usi column me) likha text us SKU se jodo
    for wd in words:
        if wd["conf"] < 40:
            continue
        cx = wd["x"] + wd["w"] / 2
        cands = [b for b in boxes
                 if b["y"] + b["h"] * 0.5 < wd["y"] and wd["y"] - b["y"] < 9 * b["h"]
                 and abs(cx - (b["x"] + b["w"] / 2)) < tol]
        if cands:
            b = max(cands, key=lambda b: (b["y"], -abs(cx - (b["x"] + b["w"] / 2))))
            b["det"].append(wd)

    lines = []
    for b in boxes:
        ordered = sorted(b["det"], key=lambda q: (round(q["y"] / max(b["h"] * 0.9, 1)), q["x"]))
        lines.append(f"{b['sku']} " + " ".join(q["text"] for q in ordered)[:200])

    # Position se na pakde gaye SKU (dono raw pass me aaye ho aur kisi SKU se 1 digit ke fark par na hon)
    def near(a, c):
        return len(a) == len(c) and sum(x != y for x, y in zip(a, c)) <= 1

    def skus_of(t):
        return set(extract_catalogue_skus(CONFUSABLE_RE.sub(" ", t)))

    have = {b["sku"] for b in boxes}
    for sku in sorted((skus_of(raw[0]) & skus_of(raw[1])) - have):
        if not any(near(sku, hv) for hv in have):
            lines.append(sku)
    return "<<<ROWS>>>\n" + "\n".join(lines) + "\n<<<END>>>"


def ocr_bytes(data: bytes) -> str:
    try:
        img = Image.open(io.BytesIO(data))
        img.load()
    except Exception:
        return ""  # image hi nahi hai (corrupt / unsupported)
    if img.width < 150 or img.height < 80:  # icon/logo skip
        return ""
    return ocr_image(img)  # OCR ki asli error ab chupti nahi, upar dikhegi


# ---------------- CATALOGUE READING ----------------
def text_from_pdf(data: bytes, use_ocr: bool, cb=None) -> str:
    reader = PdfReader(io.BytesIO(data))
    n_pages = max(len(reader.pages), 1)
    if cb:
        cb(0.05, f"PDF text extract ho raha hai ({n_pages} pages)...")
    text = "\n".join((p.extract_text() or "") for p in reader.pages)
    if use_ocr and not CAT_RE.search(text):  # text me SKU nahi -> pages images hain
        for pi, page in enumerate(reader.pages):
            if cb:
                cb(0.1 + 0.9 * pi / n_pages, f"OCR page {pi + 1}/{n_pages}")
            try:
                imgs = list(page.images)
            except Exception:
                imgs = []
            for im in imgs:
                text += "\n" + ocr_bytes(im.data)
    return text


def read_source(name: str, data: bytes, use_ocr: bool = True, ctype: str = "", cb=None) -> str:
    n = name.lower().split("?")[0]
    if n.endswith(".pdf") or "pdf" in ctype:
        return text_from_pdf(data, use_ocr, cb)
    if n.endswith(IMG_EXT) or ctype.startswith("image/"):
        if cb:
            cb(0.2, "Image OCR chal raha hai (2 pass)...")
        out = ocr_bytes(data)
        if cb:
            cb(1.0, "Image OCR complete")
        return out
    if cb:
        cb(0.5, "File padh raha hu...")
    if n.endswith((".xlsx", ".xls")):
        sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, dtype=str)
        return "\n".join(df.fillna("").to_string() for df in sheets.values())
    if n.endswith(".csv"):
        return pd.read_csv(io.BytesIO(data), dtype=str).fillna("").to_string()
    return data.decode("utf-8", errors="ignore")


def read_url(url: str, use_ocr: bool = True, cb=None) -> str:
    r = requests.get(url, headers=HEADERS, timeout=40)
    r.raise_for_status()
    ctype = r.headers.get("content-type", "").lower()
    if "html" not in ctype and "text" not in ctype:
        return read_source(url, r.content, use_ocr, ctype, cb)

    html = r.text
    text = html
    if use_ocr and not CAT_RE.search(html):  # page me SKU text nahi -> images OCR karo
        soup = BeautifulSoup(html, "html.parser")
        seen = set()
        imgs = soup.find_all("img")[:80]
        for ti, tag in enumerate(imgs):
            if cb:
                cb(ti / max(len(imgs), 1), f"Image OCR {ti + 1}/{len(imgs)}")
            src = tag.get("src") or tag.get("data-src") or tag.get("data-lazy-src")
            if not src or src.startswith("data:"):
                continue
            src = urljoin(url, src)
            if src in seen:
                continue
            seen.add(src)
            try:
                content = requests.get(src, headers=HEADERS, timeout=30).content
            except Exception:
                continue
            text += "\n" + ocr_bytes(content)
    return text


def extract_catalogue_skus(text: str) -> dict:
    """returns {catalogue_sku: (expected_website_sku, type)}"""
    out = {}
    for pre, num in CAT_RE.findall(text):
        pre = re.sub(r"\s", "", pre).upper()
        num = num.translate(str.maketrans("OoIl", "0011"))
        if not num.isdigit() or pre not in PREFIX_MAP:
            continue
        web_pre, ptype = PREFIX_MAP[pre]
        out[pre + num] = (web_pre + num, ptype)
    return out


def _parse_details(chunk: str, prio: int, best: dict):
    matches = list(CAT_RE.finditer(chunk))
    for i, m in enumerate(matches):
        pre = re.sub(r"\s", "", m.group(1)).upper()
        num = m.group(2).translate(str.maketrans("OoIl", "0011"))
        if not num.isdigit() or pre not in PREFIX_MAP:
            continue
        sku = pre + num
        end = matches[i + 1].start() if i + 1 < len(matches) else len(chunk)
        seg = chunk[m.end(): min(end, m.end() + 200)]
        k = re.search(r"(?<!\d)(\d{1,2})\s?K\b", seg, re.I)
        g = re.search(r"(\d+(?:\.\d+)?)\s?g\b", seg, re.I) or re.search(r"(\d+\.\d+)\s?9\b", seg)
        c = re.search(r"(\d*\.?\d+)\s?cttw", seg, re.I)
        web_pre, ptype = PREFIX_MAP[pre]
        row = {
            "Type": ptype,
            "Catalogue SKU": sku,
            "Website SKU (converted)": web_pre + num,
            "Gold Karat": (k.group(1) + "K") if k else "",
            "Gold Weight (g)": g.group(1) if g else "",
            "Diamond (cttw)": c.group(1) if c else "",
            "Details (raw)": " ".join(seg.split())[:150],
        }
        score = (prio, sum(bool(row[x]) for x in ("Gold Karat", "Gold Weight (g)", "Diamond (cttw)")))
        if sku not in best or score > best[sku][0]:
            best[sku] = (score, row)


def extract_catalogue_details(text: str) -> list:
    """Har SKU ke saath uska data (karat, gold weight, diamond cttw) nikalta hai.
    Image OCR ke ROWS block (position se jude SKU+data) ko pehli priority milti hai."""
    best, pos = {}, 0
    for blk in ROWS_BLOCK_RE.finditer(text):
        _parse_details(text[pos:blk.start()], 0, best)
        _parse_details(blk.group(1), 1, best)
        pos = blk.end()
    _parse_details(text[pos:], 0, best)
    return [r for _, r in best.values()]


# ---------------- WEBSITE CRAWL ----------------
def crawl_website(start_url: str, max_pages: int, progress=None) -> dict:
    """returns {website_sku: first_page_url_where_found}"""
    found = {}
    domain = urlparse(start_url).netloc
    seen, queue = set(), deque([start_url])

    while queue and len(seen) < max_pages:
        url = queue.popleft()
        if url in seen:
            continue
        seen.add(url)
        try:
            r = requests.get(url, headers=HEADERS, timeout=30)
            if "html" not in r.headers.get("content-type", "").lower():
                continue
            html = r.text
        except Exception:
            continue

        for s in find_web_skus(html):
            found.setdefault(s, url)

        soup = BeautifulSoup(html, "html.parser")
        for a in soup.find_all("a", href=True):
            link = urljoin(url, a["href"]).split("#")[0]
            if urlparse(link).netloc == domain and link not in seen:
                queue.append(link)

        if progress:
            progress(len(seen) / max_pages, f"Scanned {len(seen)} pages...")
    return found


# ---------------- WEBSITE DATA FROM EXCEL / CSV ----------------
def sheet_website_skus(name: str, data: bytes, only_col: str = "") -> dict:
    """Sheet ke saare cells me website SKU (R / E / BR / NCK) dhoondhta hai.
    returns {website_sku: 'Sheet -> row N -> poori row ka data'}"""
    if name.lower().endswith(".csv"):
        try:
            sheets = {"CSV": pd.read_csv(io.BytesIO(data), dtype=str)}
        except UnicodeDecodeError:
            sheets = {"CSV": pd.read_csv(io.BytesIO(data), dtype=str, encoding="latin-1")}
    else:
        sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, dtype=str)

    found, col_seen = {}, False
    for sname, df in sheets.items():
        df = df.fillna("")
        headers = [str(c) for c in df.columns]
        if only_col:
            idxs = [j for j, h in enumerate(headers) if h.strip().lower() == only_col.strip().lower()]
        else:
            idxs = list(range(len(headers)))
        col_seen = col_seen or bool(idxs)
        for i, vals in enumerate(df.values.tolist()):
            row_txt = " | ".join(f"{headers[j]}: {v}" for j, v in enumerate(vals) if str(v).strip())[:250]
            for j in idxs:
                for s in find_web_skus(str(vals[j])):
                    found.setdefault(s, f"{sname} → row {i + 2} → {row_txt}")
    if only_col and not col_seen:
        raise ValueError(f"Sheet me '{only_col}' naam ka column nahi mila.")
    return found


# ---------------- UI ----------------
st.set_page_config(page_title="SKU Matcher", layout="wide")

TERM_CSS = """<style>
.stApp, .stApp p, .stApp label, .stApp h1, .stApp h2, .stApp h3, .stApp input, .stApp textarea,
.stApp button, .stApp li, .stApp td, .stApp th {
  font-family: "Cascadia Mono",Consolas,"Courier New",monospace !important; }
.stApp { background:#030705 !important; }
header[data-testid="stHeader"] { background:#030705 !important; }
.stApp p, .stApp label, .stApp li, .stApp span, .stApp div[data-testid="stMarkdownContainer"] { color:#d6ffe9 !important; }
.stApp h1, .stApp h2, .stApp h3 { color:#00ff9c !important; }
[data-testid="stCaptionContainer"] * { color:#4c7a66 !important; }
.stTextInput input, .stTextArea textarea { background:#04100a !important; color:#d6ffe9 !important;
  border:1px solid #12402c !important; }
[data-testid="stFileUploaderDropzone"] { background:#07120d !important; border:1px dashed #00b36e !important; }
[data-testid="stFileUploaderDropzone"] button { background:#04100a !important; color:#00ff9c !important;
  border:1px solid #00b36e !important; }
.stButton button, .stDownloadButton button { background:transparent !important; color:#00ff9c !important;
  border:1px solid #00b36e !important; border-radius:0; font-weight:600; }
.stButton button:hover, .stDownloadButton button:hover { background:#00ff9c !important; color:#031008 !important; }
.stButton button p, .stDownloadButton button p { color:inherit !important; }
[data-testid="stExpander"] { background:#07120d !important; border:1px solid #12402c !important; border-radius:0; }
[data-testid="stAlert"] { background:#07120d !important; border:1px solid #12402c !important; }
[data-testid="stMetric"] { background:#07120d; border:1px solid #12402c; border-radius:0; padding:10px 14px; }
[data-testid="stMetricValue"], [data-testid="stMetricValue"] * { color:#00ff9c !important; }
[data-baseweb="tab"] * { color:#4c7a66 !important; }
[aria-selected="true"][data-baseweb="tab"] * { color:#00ff9c !important; }
.stApp .cur { color:#00ff9c !important; animation: blink 1s step-end infinite; }
@keyframes blink { 50% { opacity:0; } }
.stApp .sub { color:#4c7a66 !important; margin:-6px 0 14px; }
.term { background:#030705; border:1px solid #12402c; border-radius:0; margin:10px 0 18px;
  overflow:hidden; box-shadow:0 0 18px rgba(63,185,80,.10); }
.term .th { background:#07120d; padding:8px 12px; border-bottom:1px solid #12402c; display:flex; align-items:center; gap:7px; }
.term .d { width:11px; height:11px; border-radius:50%; display:inline-block; }
.term .d.r { background:#ff4d6d; } .term .d.y { background:#ffb020; } .term .d.g { background:#00ff9c; }
.term .tt { margin-left:8px; font-size:12px; color:#4c7a66 !important; }
.term .tb { padding:12px 14px; font-size:13px; line-height:1.55; min-height:90px; }
.term .tl { color:#d6ffe9 !important; white-space:pre-wrap; word-break:break-word; }
.term .ts { color:#4c7a66 !important; }
.term .lv { white-space:pre; font-weight:700; }
.term .lv.info { color:#00e5ff !important; } .term .lv.ok { color:#00ff9c !important; }
.term .lv.warn { color:#ffb020 !important; } .term .lv.err { color:#ff4d6d !important; }
.term .live, .term .live * { color:#ffb020 !important; }
.term .tp { padding:6px 14px 4px; font-size:13px; color:#00ff9c !important; border-top:1px solid #12402c; }
.term .tp * { color:#00ff9c !important; }
.term .pb { height:4px; background:#07120d; }
.term .pf { height:4px; background:linear-gradient(90deg,#00b36e,#00ff9c); transition:width .25s; }
.tbl-wrap { overflow:auto; max-height:460px; border:1px solid #12402c; border-radius:0; margin:6px 0 14px; }
table.term-table { width:100%; border-collapse:collapse; font-size:13px; }
table.term-table th { position:sticky; top:0; background:#07120d; color:#00ff9c !important; text-align:left !important;
  padding:8px 10px; border-bottom:1px solid #12402c; white-space:nowrap; }
table.term-table td { padding:6px 10px; border-bottom:1px solid #12402c; color:#d6ffe9 !important; vertical-align:top; }
table.term-table tr:hover td { background:#07120d; }
</style>"""
st.markdown(TERM_CSS, unsafe_allow_html=True)


class Terminal:
    """Terminal jaisa live log + % progress bar."""

    def __init__(self, title="sku-matcher@pc:~$"):
        self.title, self.lines, self.pct, self.live = title, [], 0, None
        self.ph = st.empty()
        self.render()

    def log(self, msg, pct=None, level="INFO"):
        if pct is not None:
            self.pct = max(self.pct, min(100, int(pct)))
        self.lines.append((datetime.now().strftime("%H:%M:%S"), level, msg))
        self.live = None
        self.render()

    def tick(self, pct, msg=None):
        self.pct = max(self.pct, min(100, int(pct)))
        self.live = msg
        self.render()

    def render(self):
        esc = htmllib.escape
        body = "".join(
            f"<div class='tl'><span class='ts'>[{ts}]</span> "
            f"<span class='lv {lv.lower()}'>{lv.ljust(4)}</span> {esc(m)}</div>"
            for ts, lv, m in self.lines[-14:]
        )
        body += (f"<div class='tl live'>⏳ {esc(self.live)}<span class='cur'>█</span></div>"
                 if self.live else "<div class='tl'><span class='cur'>█</span></div>")
        filled = int(self.pct / 100 * 30)
        bar = "█" * filled + "░" * (30 - filled)
        self.ph.markdown(
            f"<div class='term'><div class='th'><span class='d r'></span><span class='d y'></span>"
            f"<span class='d g'></span><span class='tt'>{esc(self.title)}</span></div>"
            f"<div class='tb'>{body}</div>"
            f"<div class='tp'>[{bar}] <b>{self.pct}%</b></div>"
            f"<div class='pb'><div class='pf' style='width:{self.pct}%'></div></div></div>",
            unsafe_allow_html=True,
        )


def show_table(df):
    html_tbl = df.to_html(index=False, escape=True, classes="term-table", border=0).replace("\n", "")
    st.markdown(f"<div class='tbl-wrap'>{html_tbl}</div>", unsafe_allow_html=True)


st.markdown("<h1>&gt;_ SKU_MATCHER<span class='cur'>█</span></h1>"
            "<div class='sub'>$ catalogue &harr; website sku matcher</div>", unsafe_allow_html=True)

app_mode = st.radio(
    "Kya karna hai?",
    ["Catalogue + Website/Sheet matching", "Sirf catalogue se saare SKU nikalo"],
    horizontal=True,
)
extract_only = app_mode.startswith("Sirf")

left, right = st.columns(2)

with left:
    st.subheader("📘 Catalogue")
    mode = st.radio("Catalogue source", ["Upload file", "Catalogue URL"], horizontal=True)
    cat_file, cat_url = None, ""
    if mode == "Upload file":
        cat_file = st.file_uploader(
            "PDF / Image / Excel / CSV / TXT",
            type=["pdf", "png", "jpg", "jpeg", "webp", "xlsx", "xls", "csv", "txt"],
        )
    else:
        cat_url = st.text_input("Catalogue URL (PDF / image / web page)")
    use_ocr = st.checkbox("Image ke andar likhe SKU bhi padho (OCR)", value=True)
    manual = st.text_area("Optional: SKU khud paste karein (OCR miss kare to)", height=70,
                          placeholder="CMR90930, CME7845 ...")

with right:
    site_url, site_file, only_col, max_pages = "", None, "", 30
    if extract_only:
        st.subheader("🌐 Website / Sheet")
        st.info("Is mode me website ya sheet ki zarurat nahi hai. "
                "Sirf catalogue se saare SKU aur unka data nikalega.")
    else:
        st.subheader("🌐 Website / Sheet")
        web_mode = st.radio("Website data source", ["Website URL", "Excel / CSV sheet"], horizontal=True)
        if web_mode == "Website URL":
            site_url = st.text_input("Website URL (collection / category page)")
            max_pages = st.slider("Kitne pages scan karne hain", 1, 200, 30)
        else:
            site_file = st.file_uploader("Website products sheet (Excel / CSV)",
                                         type=["xlsx", "xls", "csv"], key="webfile")
            only_col = st.text_input("Optional: SKU sirf is column me dhoondho (column ka naam)",
                                     placeholder="khali chhodein to saare columns scan honge")

st.caption("Rule: CMR→R | CME→E | CMWB→BR | CSMN→NCK  (number same rahega)")

if st.button("Extract All SKUs" if extract_only else "Search Match Product", type="primary"):
    if not (cat_file or cat_url or manual.strip()):
        st.error("Catalogue (file/URL/manual SKU) dijiye.")
        st.stop()
    if not extract_only and not (site_url or site_file):
        st.error("Website (URL ya sheet) bhi dijiye.")
        st.stop()

    term = Terminal("sku-matcher@pc:~$ " + ("extract --catalogue" if extract_only else "match --catalogue --website"))
    term.log("Session start", 0)
    if use_ocr:
        try:
            ver = str(setup_tesseract().get_tesseract_version())
            term.log(f"OCR engine ready: tesseract {ver}", 2, "OK")
        except Exception:
            term.log("Tesseract nahi mila - sirf selectable text / manual SKU padh sakta hu", 2, "WARN")

    # ---------- 1. Catalogue padhna ----------
    text = manual
    end_read = 80 if extract_only else 35
    cb = lambda f, m: term.tick(5 + (end_read - 5) * f, m)
    try:
        if cat_file:
            data = cat_file.read()
            term.log(f"Catalogue file: {cat_file.name} ({len(data) // 1024} KB)", 5)
            text += "\n" + read_source(cat_file.name, data, use_ocr, cat_file.type or "", cb=cb)
        elif cat_url:
            term.log(f"Catalogue URL fetch: {cat_url}", 5)
            text += "\n" + read_url(cat_url, use_ocr, cb=cb)
        term.log(f"Catalogue read complete ({len(text)} characters)", end_read, "OK")
    except Exception as e:
        term.log(f"Catalogue read fail: {e}", level="ERR")
        st.error(f"Catalogue read nahi hua: {e}")
        st.stop()

    # ---------- 2. SKU nikalna ----------
    term.log("SKU pattern scan (CMR / CME / CMWB / CSMN)...", end_read + 2)
    cat_skus = extract_catalogue_skus(text)
    if not cat_skus:
        term.log("0 SKU mile", level="WARN")
        st.warning("Catalogue me koi SKU nahi mila (CMR / CME / CMWB / CSMN). "
                   "Image clear/badi rakhein ya SKU manually paste karein.")
        with st.expander("OCR se jo text mila"):
            st.text((text + "\n\n--- RAW OCR ---\n" + "\n".join(OCR_DEBUG))[:6000])
        st.stop()
    term.log(f"{len(cat_skus)} SKU capture hue", end_read + 5, "OK")

    # ---------- Mode A: sirf extract ----------
    if extract_only:
        term.log("Har SKU ka data (karat / weight / cttw) parse ho raha hai...", 90)
        ddf = pd.DataFrame(extract_catalogue_details(text))
        term.log(f"Done: {len(ddf)} SKU ready - download kar sakte hain", 100, "OK")
        counts = ddf["Type"].value_counts()
        cols = st.columns(max(len(counts), 1))
        for col, (t, n) in zip(cols, counts.items()):
            col.metric(t, int(n))
        show_table(ddf)
        buf = io.BytesIO()
        ddf.to_excel(buf, index=False)
        d1, d2 = st.columns(2)
        d1.download_button("⬇️ Download CSV", ddf.to_csv(index=False).encode("utf-8-sig"),
                           "catalogue_skus.csv", "text/csv")
        d2.download_button("⬇️ Download Excel", buf.getvalue(), "catalogue_skus.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        with st.expander("OCR / catalogue se jo text mila"):
            st.text((text + "\n\n--- RAW OCR ---\n" + "\n".join(OCR_DEBUG))[:6000])
        st.stop()

    # ---------- Mode B: matching ----------
    with st.expander(f"📋 Catalogue se {len(cat_skus)} SKU capture hue (check kar lein)", expanded=False):
        show_table(pd.DataFrame(
            [{"Catalogue SKU": k, "Expected Website SKU": v[0], "Type": v[1]} for k, v in cat_skus.items()]
        ))

    try:
        if site_file:
            term.log(f"Sheet read: {site_file.name}", 40)
            term.tick(50, "Sheet ke saare cells scan ho rahe hain...")
            web_skus = sheet_website_skus(site_file.name, site_file.read(), only_col)
            term.log(f"Sheet me {len(web_skus)} SKU mile", 85, "OK")
        else:
            term.log(f"Website crawl: {site_url} (max {max_pages} pages)", 40)
            web_skus = crawl_website(site_url, max_pages,
                                     lambda p, m: term.tick(40 + 45 * min(p, 1.0), m))
            term.log(f"Website par {len(web_skus)} SKU mile", 85, "OK")
    except Exception as e:
        term.log(f"Website/sheet read fail: {e}", level="ERR")
        st.error(f"Website/sheet read nahi hua: {e}")
        st.stop()

    if not web_skus:
        term.log("Website/sheet me koi SKU nahi mila", level="WARN")
        st.warning("Website/sheet me koi SKU nahi mila (R / E / BR / NCK ya as-is format).")

    term.log("Matching chal rahi hai...", 90)
    rows = []
    for cat_sku, (web_sku, ptype) in cat_skus.items():
        conv_hit = web_sku in web_skus      # R3492 type (converted)
        asis_hit = cat_sku in web_skus      # CMR3492 type (as-is)
        found_as = " + ".join(s for s, ok in ((web_sku, conv_hit), (cat_sku, asis_hit)) if ok)
        rows.append({
            "Type": ptype,
            "Catalogue SKU": cat_sku,
            "Website SKU (expected)": web_sku,
            "Found On Website/Sheet As": found_as,
            "Status": "✅ Matched" if found_as else "❌ Not found",
            "Website Page / Sheet Row": web_skus.get(web_sku) or web_skus.get(cat_sku, ""),
        })
    df = pd.DataFrame(rows)
    matched = df[df["Status"].str.contains("Matched")]
    term.log(f"Done: Matched {len(matched)} / {len(df)}  |  Not found {len(df) - len(matched)}", 100, "OK")

    c1, c2, c3 = st.columns(3)
    c1.metric("Catalogue SKUs", len(df))
    c2.metric("Matched", len(matched))
    c3.metric("Not found", len(df) - len(matched))

    tab1, tab2, tab3 = st.tabs(["Matched Products", "Not Found", "All"])
    with tab1:
        show_table(matched)
    with tab2:
        show_table(df.drop(matched.index))
    with tab3:
        show_table(df)

    st.download_button("⬇️ Download CSV", df.to_csv(index=False).encode("utf-8"),
                       "sku_match_result.csv", "text/csv")