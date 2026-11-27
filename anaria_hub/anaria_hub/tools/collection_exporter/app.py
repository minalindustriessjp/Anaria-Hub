# # """PLACEHOLDER for: Product Detector / Collection Exporter
# # Is poori file ko apne original code se replace kar do (paste karke save).
# # Zaroori: file me  app = Flask(__name__)  hona chahiye."""
# # from flask import Flask

# # app = Flask(__name__)


# # @app.get("/")
# # def home():
# #     return ("<body style='background:#030705;color:#00ff9c;font-family:monospace;padding:40px'>"
# #             "<h2>Product Detector / Collection Exporter</h2><p>Placeholder - paste your code in tools/collection_exporter/app.py</p></body>")


# # if __name__ == "__main__":
# #     app.run(host="127.0.0.1", port=5104)



# """
# Collection Exporter
# -------------------
# Web app: enter a website URL -> analyze all collections -> select collections
# -> export every product (URL, name, description, ALL image URLs incl. variant
# images) to an Excel sheet.

# Works with Shopify-based stores (uses public /collections.json and
# /collections/<handle>/products.json endpoints).

# Run:  python app.py       ->  http://localhost:5000
# """

# import io
# import re
# import threading
# import time
# import uuid
# from urllib.parse import urlparse
# import generic_scraper as gs

# import requests
# from concurrent.futures import ThreadPoolExecutor, as_completed
# from deep_translator import GoogleTranslator
# from bs4 import BeautifulSoup
# from flask import Flask, jsonify, render_template_string, request, send_file
# from openpyxl import Workbook
# from openpyxl.styles import Alignment, Font, PatternFill


# app = Flask(__name__)

# HEADERS = {
#     "User-Agent": (
#         "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
#         "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
#     ),
#     "Accept": "application/json, text/plain, */*",
# }
# PAGE_LIMIT = 250
# REQUEST_DELAY = 0.15  # seconds between requests, to be polite to the store
# JOBS = {}  # job_id -> dict(status, progress, message, file, error)


# # --------------------------------------------------------------------------
# # Helpers
# # --------------------------------------------------------------------------
# def normalize_base(url: str) -> str:
#     url = (url or "").strip()
#     if not url:
#         raise ValueError("Please enter a website URL.")
#     if not re.match(r"^https?://", url, re.I):
#         url = "https://" + url
#     p = urlparse(url)
#     if not p.netloc:
#         raise ValueError("Invalid URL.")
#     base = f"{p.scheme}://{p.netloc}"
#     first = p.path.strip("/").split("/")[0] if p.path.strip("/") else ""
#     if re.fullmatch(r"[a-zA-Z]{2}(-[a-zA-Z]{2,4})?", first or "-"):
#         base += "/" + first  # locale prefix, e.g. /en or /en-us
#     return base


# def get_json(url, params=None, retries=3):  # noqa: C901
#     last = None
#     for attempt in range(retries):
#         try:
#             r = requests.get(url, params=params, headers=HEADERS, timeout=20)
#             if r.status_code == 429:
#                 time.sleep(2 * (attempt + 1))
#                 continue
#             r.raise_for_status()
#             return r.json()
#         except Exception as e:  # noqa: BLE001
#             last = e
#             time.sleep(1 + attempt)
#     raise RuntimeError(f"Request failed for {url}: {last}")


# def html_to_text(html: str) -> str:
#     if not html:
#         return ""
#     soup = BeautifulSoup(html, "html.parser")
#     for br in soup.find_all("br"):
#         br.replace_with("\n")
#     for tag in soup.find_all(["p", "li", "div", "h1", "h2", "h3", "h4", "tr"]):
#         tag.append("\n")
#     text = soup.get_text()
#     text = re.sub(r"[ \t\xa0]+", " ", text)
#     text = re.sub(r"\n\s*\n+", "\n", text)
#     return text.strip()


# _TR_CACHE = {}
# LAST_TR_ERROR = [""]
# TRANSLATE_TIME_LIMIT = 120  # seconds; untranslated text stays in original language


# def _split_chunks(text, limit=4500):
#     chunks, cur = [], ""
#     for line in text.split("\n"):
#         while len(line) > limit:  # very long single line
#             if cur:
#                 chunks.append(cur)
#                 cur = ""
#             chunks.append(line[:limit])
#             line = line[limit:]
#         if len(cur) + len(line) + 1 > limit and cur:
#             chunks.append(cur)
#             cur = ""
#         cur = f"{cur}\n{line}" if cur else line
#     if cur:
#         chunks.append(cur)
#     return chunks


# def _expired(deadline):
#     return deadline is not None and time.time() > deadline


# def translate_text(text, deadline=None):
#     """Any language -> English (auto-detect). Returns original text on failure/timeout."""
#     text = (text or "").strip()
#     if not text:
#         return ""
#     if text in _TR_CACHE:
#         return _TR_CACHE[text]
#     parts, ok = [], True
#     for chunk in _split_chunks(text):
#         result = chunk
#         translated = False
#         for attempt in range(2):
#             if _expired(deadline):
#                 break
#             try:
#                 result = GoogleTranslator(source="auto", target="en").translate(chunk) or chunk
#                 translated = True
#                 break
#             except Exception as e:  # noqa: BLE001
#                 LAST_TR_ERROR[0] = f"{type(e).__name__}: {str(e)[:150]}"
#                 time.sleep(0.5)
#         ok = ok and translated
#         parts.append(result)
#     out = "\n".join(parts)
#     if ok:
#         _TR_CACHE[text] = out
#     return out


# def translate_many(texts, deadline=None, on_progress=None):
#     texts = list(texts)
#     out = [None] * len(texts)
#     if not texts:
#         return out
#     with ThreadPoolExecutor(max_workers=16) as ex:
#         futs = {ex.submit(translate_text, t, deadline): i for i, t in enumerate(texts)}
#         n = 0
#         for f in as_completed(futs):
#             out[futs[f]] = f.result()
#             n += 1
#             if on_progress:
#                 on_progress(n, len(texts))
#     return out


# def translate_short(texts, deadline=None):
#     """Fast translation of many short strings (names, titles) using batched requests.
#     Returns dict {original: english}."""
#     uniq = [t for t in dict.fromkeys((x or "").strip() for x in texts) if t]
#     result = {t: _TR_CACHE[t] for t in uniq if t in _TR_CACHE}
#     single = [t for t in uniq if t not in result and "\n" not in t]
#     multi = [t for t in uniq if t not in result and "\n" in t]

#     batches, cur, size = [], [], 0
#     for t in single:
#         if cur and (size + len(t) + 1 > 4000 or len(cur) >= 80):
#             batches.append(cur)
#             cur, size = [], 0
#         cur.append(t)
#         size += len(t) + 1
#     if cur:
#         batches.append(cur)

#     def do(batch):
#         if _expired(deadline):
#             return {b: b for b in batch}
#         try:
#             out = GoogleTranslator(source="auto", target="en").translate("\n".join(batch))
#             lines = (out or "").split("\n")
#             if len(lines) == len(batch):
#                 return {b: (l.strip() or b) for b, l in zip(batch, lines)}
#         except Exception as e:  # noqa: BLE001
#             LAST_TR_ERROR[0] = f"{type(e).__name__}: {str(e)[:150]}"
#         return {b: translate_text(b, deadline) for b in batch}

#     with ThreadPoolExecutor(max_workers=8) as ex:
#         for d in ex.map(do, batches):
#             result.update(d)
#     if not _expired(deadline):
#         for t in single:
#             if t in result:
#                 _TR_CACHE[t] = result[t]
#     for t in multi:
#         result[t] = translate_text(t, deadline)
#     return result


# def clean_img(src):
#     if not src:
#         return ""
#     return "https:" + src if src.startswith("//") else src


# # --------------------------------------------------------------------------
# # Collection discovery
# # --------------------------------------------------------------------------
# def fetch_collections(base: str):
#     collections, page = [], 1
#     try:
#         while True:
#             data = get_json(f"{base}/collections.json", {"limit": PAGE_LIMIT, "page": page})
#             items = data.get("collections", [])
#             if not items:
#                 break
#             for c in items:
#                 collections.append(
#                     {
#                         "handle": c["handle"],
#                         "title": c.get("title") or c["handle"],
#                         "products_count": c.get("products_count"),
#                     }
#                 )
#             if len(items) < PAGE_LIMIT:
#                 break
#             page += 1
#             time.sleep(REQUEST_DELAY)
#     except Exception:  # noqa: BLE001
#         collections = []

#     if collections:
#         return collections

#     # Fallback: collection sitemap
#     try:
#         r = requests.get(f"{base}/sitemap.xml", headers=HEADERS, timeout=30)
#         r.raise_for_status()
#         sitemap_urls = re.findall(r"<loc>([^<]*sitemap_collections[^<]*)</loc>", r.text)
#         handles = []
#         for su in sitemap_urls:
#             sr = requests.get(su, headers=HEADERS, timeout=30)
#             handles += re.findall(r"/collections/([^<\s/]+)</loc>", sr.text)
#         for h in dict.fromkeys(handles):
#             collections.append({"handle": h, "title": h.replace("-", " ").title(), "products_count": None})
#     except Exception:  # noqa: BLE001
#         pass
#     return collections


# # --------------------------------------------------------------------------
# # Product export
# # --------------------------------------------------------------------------
# def fetch_collection_products(base, handle):
#     products, page = [], 1
#     while True:
#         data = get_json(
#             f"{base}/collections/{handle}/products.json",
#             {"limit": PAGE_LIMIT, "page": page},
#         )
#         items = data.get("products", [])
#         if not items:
#             break
#         products += items
#         if len(items) < PAGE_LIMIT:
#             break
#         page += 1
#         time.sleep(REQUEST_DELAY)
#     return products


# def _style_sheet(sheet, widths):
#     fill = PatternFill("solid", fgColor="1F2937")
#     for c in sheet[1]:
#         c.font = Font(bold=True, color="FFFFFF")
#         c.fill = fill
#     for i, width in enumerate(widths, 1):
#         sheet.column_dimensions[chr(64 + i)].width = width
#     sheet.freeze_panes = "A2"
#     for row in sheet.iter_rows(min_row=2):
#         for c in row:
#             c.alignment = Alignment(wrap_text=True, vertical="top")


# def build_workbook(base, rows, variant_rows, translated=False, variation=False):
#     wb = Workbook()
#     ws = wb.active
#     ws.title = "Products"

#     if variation:
#         # One row per variation, with product data + that variation's images
#         ws.title = "Variations"
#         by_url = {r["url"]: r for r in rows}
#         head = ["Collection(s)", "Product URL", "Product Name"]
#         widths = [28, 50, 40]
#         if translated:
#             head.append("Original Name")
#             widths.append(40)
#         head += ["Variant Title", "Options", "SKU", "Price",
#                  "Description (English)" if translated else "Description",
#                  "Variant Image Count", "Variant Image URLs", "All Product Image URLs"]
#         widths += [28, 36, 18, 12, 60, 12, 80, 80]
#         ws.append(head)
#         for v in variant_rows:
#             r = by_url.get(v[0])
#             if not r:
#                 continue
#             line = [r["collections"], v[0], r["name"]]
#             if translated:
#                 line.append(r.get("name_orig", r["name"]))
#             line += [v[2], v[3], v[4], v[5], r["desc_text"][:32000], len(v[6]),
#                      "\n".join(v[6])[:32000], "\n".join(r["images"])[:32000]]
#             ws.append(line)
#         _style_sheet(ws, widths)
#         buf = io.BytesIO()
#         wb.save(buf)
#         buf.seek(0)
#         return buf

#     if translated:
#         head = ["Collection(s)", "Product URL", "Product Name (English)", "Original Name",
#                 "Description (English)", "Description (HTML, original language)",
#                 "Image Count", "All Image URLs", "Variant-wise Image URLs"]
#         widths = [28, 50, 40, 40, 60, 40, 12, 80, 90]
#     else:
#         head = ["Collection(s)", "Product URL", "Product Name", "Description (text)",
#                 "Description (HTML)", "Image Count", "All Image URLs", "Variant-wise Image URLs"]
#         widths = [28, 50, 40, 60, 40, 12, 80, 90]
#     ws.append(head)
#     for r in rows:
#         line = [r["collections"], r["url"], r["name"]]
#         if translated:
#             line.append(r.get("name_orig", r["name"]))
#         line += [r["desc_text"][:32000], r["desc_html"][:32000], len(r["images"]),
#                  "\n".join(r["images"])[:32000], r.get("variant_images", "")[:32000]]
#         ws.append(line)

#     ws2 = wb.create_sheet("Variants")
#     ws2.append(["Product URL", "Product Name", "Variant Title", "Options", "SKU", "Price",
#                 "Variant Image Count", "Variant Image URLs"])
#     for v in variant_rows:
#         ws2.append([v[0], v[1], v[2], v[3], v[4], v[5], len(v[6]), "\n".join(v[6])])

#     fill = PatternFill("solid", fgColor="1F2937")
#     for sheet, w in ((ws, widths), (ws2, [50, 40, 30, 36, 18, 12, 12, 80])):
#         for c in sheet[1]:
#             c.font = Font(bold=True, color="FFFFFF")
#             c.fill = fill
#         for i, width in enumerate(w, 1):
#             sheet.column_dimensions[chr(64 + i)].width = width
#         sheet.freeze_panes = "A2"
#         for row in sheet.iter_rows(min_row=2):
#             for c in row:
#                 c.alignment = Alignment(wrap_text=True, vertical="top")
#     buf = io.BytesIO()
#     wb.save(buf)
#     buf.seek(0)
#     return buf


# def extract_variant_images(p):
#     """Return {variant_id: [image urls]} using every link Shopify exposes:
#     variant.featured_image, variant.image_id, image.variant_ids, and image alt == option value."""
#     images = p.get("images", [])
#     by_id = {i.get("id"): clean_img(i.get("src")) for i in images}
#     linked = {}
#     for im in images:
#         for vid in im.get("variant_ids") or []:
#             linked.setdefault(vid, []).append(clean_img(im.get("src")))
#     result = {}
#     for v in p.get("variants", []):
#         lst = []
#         fi = v.get("featured_image") or {}
#         if fi.get("src"):
#             lst.append(clean_img(fi["src"]))
#         if v.get("image_id") in by_id:
#             lst.append(by_id[v["image_id"]])
#         lst += linked.get(v["id"], [])
#         vals = {str(x).strip().lower() for x in (v.get("option1"), v.get("option2"), v.get("option3")) if x}
#         for im in images:
#             alt = (im.get("alt") or "").strip().lower()
#             if alt and alt in vals:
#                 lst.append(clean_img(im.get("src")))
#         result[v["id"]] = [u for u in dict.fromkeys(lst) if u]
#     return result


# def fetch_html(url, retries=2):
#     last = None
#     for attempt in range(retries):
#         try:
#             r = requests.get(url, headers={**HEADERS, "Accept": "text/html,*/*"}, timeout=20)
#             r.raise_for_status()
#             return r.text
#         except Exception as e:  # noqa: BLE001
#             last = e
#             time.sleep(0.7)
#     raise RuntimeError(f"Could not load {url}: {last}")


# def find_variation_links(html, cur_handle):
#     """Find swatch/variation links (other products of the same item, e.g. other colours)
#     on a product page. Returns [(handle, label), ...] incl. the current product, or []."""
#     soup = BeautifulSoup(html, "html.parser")

#     def h_of(a):
#         m = re.search(r"/products/([^/?#\"']+)", a.get("href", ""))
#         return m.group(1) if m else None

#     cur_tokens = set(cur_handle.split("-"))

#     def similar(h):
#         t = set(h.split("-"))
#         return len(cur_tokens & t) / max(1, len(cur_tokens | t)) >= 0.5

#     for a in soup.find_all("a", href=True):
#         if h_of(a) != cur_handle:
#             continue
#         node = a.parent
#         for _ in range(5):
#             if node is None or node.name in ("body", "html"):
#                 break
#             found = {}
#             for x in node.find_all("a", href=True):
#                 h = h_of(x)
#                 if h and similar(h) and h not in found:
#                     label = x.get_text(" ", strip=True)
#                     if not label:
#                         img = x.find("img")
#                         label = (img.get("alt") if img else "") or ""
#                     found[h] = label.strip()
#             if len(found) >= 2:
#                 return list(found.items()) if len(found) <= 12 else []
#             node = node.parent
#     return []


# def collect_variations(job, base, rows):
#     """One output row per variation, each with its own description and ALL its images."""
#     by_handle = {r["handle"]: r for r in rows}
#     claimed, out = set(), []
#     total = len(rows)
#     for idx, r in enumerate(rows, 1):
#         if r["handle"] in claimed:
#             continue
#         job["message"] = f"Analyzing variations {idx}/{total}..."
#         job["progress"] = 55 + int(idx / total * 30)
#         try:
#             group = find_variation_links(fetch_html(f"{base}/products/{r['handle']}"), r["handle"])
#         except Exception:  # noqa: BLE001
#             group = []

#         if len(group) >= 2:
#             for h, label in group:
#                 claimed.add(h)
#                 src = by_handle.get(h)
#                 prod = src["raw"] if src else None
#                 if prod is None:
#                     try:
#                         prod = get_json(f"{base}/products/{h}.json").get("product")
#                     except Exception:  # noqa: BLE001
#                         prod = None
#                 if not prod:
#                     continue
#                 v0 = (prod.get("variants") or [{}])[0]
#                 html_desc = prod.get("body_html") or ""
#                 out.append({
#                     "collections": r["collections"], "product_url": r["url"], "name": r["name"],
#                     "variation": label or prod.get("title", h),
#                     "variation_url": f"{base}/products/{h}",
#                     "desc_text": html_to_text(html_desc),
#                     "images": [i for i in dict.fromkeys(
#                         clean_img(im.get("src")) for im in prod.get("images", [])) if i],
#                     "sku": v0.get("sku") or "", "price": v0.get("price", ""),
#                 })
#             time.sleep(REQUEST_DELAY)
#         else:
#             # Normal Shopify variants: one row per first-option value (e.g. colour)
#             claimed.add(r["handle"])
#             prod = r["raw"]
#             vimgs = extract_variant_images(prod)
#             all_imgs = [i for i in dict.fromkeys(
#                 clean_img(im.get("src")) for im in prod.get("images", [])) if i]
#             groups = {}
#             for v in prod.get("variants", []):
#                 key = v.get("option1") or v.get("title") or "Default"
#                 g = groups.setdefault(key, {"imgs": [], "sku": v.get("sku") or "", "price": v.get("price", "")})
#                 g["imgs"] += vimgs.get(v["id"], [])
#             for key, g in groups.items():
#                 imgs = [i for i in dict.fromkeys(g["imgs"]) if i] or all_imgs
#                 out.append({
#                     "collections": r["collections"], "product_url": r["url"], "name": r["name"],
#                     "variation": "Default" if key == "Default Title" else key,
#                     "variation_url": r["url"],
#                     "desc_text": r["desc_text"], "images": imgs,
#                     "sku": g["sku"], "price": g["price"],
#                 })
#     return out


# def build_variation_workbook(vrows, translated=False):
#     wb = Workbook()
#     ws = wb.active
#     ws.title = "Variations"
#     max_imgs = min(max((len(v["images"]) for v in vrows), default=0), 30)
#     head = ["Collection(s)", "Product URL", "Product Name", "Variation #", "Variation Name",
#             "Variation URL", "SKU", "Price", "Description (English)" if translated else "Description",
#             "Image Count", "All Image URLs"] + [f"Image {i}" for i in range(1, max_imgs + 1)]
#     ws.append(head)
#     counter = {}
#     for v in vrows:
#         n = counter[v["product_url"]] = counter.get(v["product_url"], 0) + 1
#         ws.append([v["collections"], v["product_url"], v["name"], n, v["variation"],
#                    v["variation_url"], v["sku"], v["price"], v["desc_text"][:32000],
#                    len(v["images"]), "\n".join(v["images"])[:32000]]
#                   + v["images"][:max_imgs])
#     fill = PatternFill("solid", fgColor="1F2937")
#     for c in ws[1]:
#         c.font = Font(bold=True, color="FFFFFF")
#         c.fill = fill
#     from openpyxl.utils import get_column_letter
#     fixed = [28, 50, 36, 11, 24, 50, 16, 10, 60, 11, 70]
#     for i in range(1, len(head) + 1):
#         ws.column_dimensions[get_column_letter(i)].width = fixed[i - 1] if i <= len(fixed) else 60
#     ws.freeze_panes = "A2"
#     for row in ws.iter_rows(min_row=2):
#         for c in row:
#             c.alignment = Alignment(wrap_text=True, vertical="top")
#     buf = io.BytesIO()
#     wb.save(buf)
#     buf.seek(0)
#     return buf


# def run_export(job_id, base, handles, titles, translate=False, variation=False):
#     job = JOBS[job_id]
    
#     try:
#         total = len(handles)
#         fetched, errors, done = {}, [], 0
#         job["message"] = f"Fetching products from {total} collection(s)..."

#         def fetch(h):
#             try:
#                 return h, fetch_collection_products(base, h), None
#             except Exception as e:  # noqa: BLE001
#                 return h, [], str(e)

#         with ThreadPoolExecutor(max_workers=4) as ex:
#             futs = [ex.submit(fetch, h) for h in handles]
#             for f in as_completed(futs):
#                 h, prods, err = f.result()
#                 fetched[h] = prods
#                 if err:
#                     errors.append(f"{h}: {err}")
#                 done += 1
#                 job["progress"] = int(done / total * 55)
#                 job["message"] = f"Fetched {done}/{total} collections"

#         if errors and not any(fetched.values()):
#             raise RuntimeError(errors[0])

#         seen, variant_rows = {}, []
#         for handle in handles:
#             ctitle = titles.get(handle, handle)
#             for p in fetched.get(handle, []):
#                 pid = p["id"]
#                 if pid in seen:
#                     if ctitle not in seen[pid]["collections"].split(", "):
#                         seen[pid]["collections"] += ", " + ctitle
#                     continue
#                 url = f"{base}/products/{p['handle']}"
#                 images = [clean_img(i.get("src")) for i in p.get("images", [])]
#                 vimgs = extract_variant_images(p)
#                 opt_names = [o.get("name", "") for o in p.get("options", [])]
#                 for v in p.get("variants", []):
#                     imgs = vimgs.get(v["id"], [])
#                     images += imgs
#                     vals = [v.get("option1"), v.get("option2"), v.get("option3")]
#                     options = " | ".join(
#                         f"{n}: {val}" for n, val in zip(opt_names, vals) if val
#                     )
#                     variant_rows.append([
#                         url, p.get("title", ""), v.get("title", ""), options,
#                         v.get("sku", "") or "", v.get("price", ""), imgs,
#                     ])
#                 images = [i for i in dict.fromkeys(images) if i]
#                 seen[pid] = {
#                     "collections": ctitle,
#                     "handle": p["handle"],
#                     "raw": p,
#                     "url": url,
#                     "name": p.get("title", ""),
#                     "desc_html": p.get("body_html") or "",
#                     "desc_text": html_to_text(p.get("body_html") or ""),
#                     "images": images,
#                 }

#         rows = list(seen.values())
#         note = ""
#         if variation:
#             vrows = collect_variations(job, base, rows)
#             if translate and vrows:
#                 LAST_TR_ERROR[0] = ""
#                 deadline = time.time() + TRANSLATE_TIME_LIMIT
#                 job["message"] = "Translating to English..."
#                 job["progress"] = 88
#                 tr = translate_short([v["name"] for v in vrows] + [v["variation"] for v in vrows], deadline)
#                 descs = list({v["desc_text"].strip() for v in vrows if v["desc_text"].strip()})
#                 tr.update(dict(zip(descs, translate_many(descs, deadline))))
#                 for v in vrows:
#                     for k in ("name", "variation", "desc_text"):
#                         v[k] = tr.get((v[k] or "").strip(), v[k])
#                 if _expired(deadline):
#                     note += " Translation time limit reached - some text may remain in the original language."
#                 if LAST_TR_ERROR[0]:
#                     note += f" Translation service error: {LAST_TR_ERROR[0]}"
#             job["message"] = "Building Excel file..."
#             job["progress"] = 98
#             job["file"] = build_variation_workbook(vrows, translate).getvalue()
#             job["count"] = len(vrows)
#             job["progress"] = 100
#             job["status"] = "done"
#             job["message"] = f"Done. {len(rows)} products analyzed, {len(vrows)} variation rows exported." + note
#             return
#         if translate and rows:
#             LAST_TR_ERROR[0] = ""
#             deadline = time.time() + TRANSLATE_TIME_LIMIT
#             job["message"] = f"Translating names ({len(rows)} products)..."
#             job["progress"] = 60
#             short = ([r["name"] for r in rows] + [v[1] for v in variant_rows]
#                      + [v[2] for v in variant_rows] + [v[3] for v in variant_rows])
#             tr = translate_short(short, deadline)

#             descs = list({r["desc_text"].strip() for r in rows if r["desc_text"].strip()})

#             def prog(n, t):
#                 job["progress"] = 60 + int(n / t * 35)
#                 job["message"] = f"Translating descriptions {n}/{t}..."

#             tr.update(dict(zip(descs, translate_many(descs, deadline, prog))))

#             def tg(x):
#                 return tr.get((x or "").strip(), x)

#             for r in rows:
#                 r["name_orig"] = r["name"]
#                 r["name"] = tg(r["name"])
#                 r["desc_text"] = tg(r["desc_text"])
#             for v in variant_rows:
#                 v[1], v[2], v[3] = tg(v[1]), tg(v[2]), tg(v[3])
#             if _expired(deadline):
#                 note += " Translation time limit reached - some text may remain in the original language."
#             if LAST_TR_ERROR[0]:
#                 note += f" Translation service error: {LAST_TR_ERROR[0]}"

#         # variant-wise image summary per product (uses translated variant titles)
#         grouped = {}
#         for v in variant_rows:
#             if v[6]:
#                 label = v[2] or v[3] or "Default"
#                 grouped.setdefault(v[0], []).append(f"{label}: " + ", ".join(v[6]))
#         for r in rows:
#             r["variant_images"] = "\n".join(grouped.get(r["url"], []))

#         job["message"] = "Building Excel file..."
#         job["progress"] = 98
#         job["file"] = build_workbook(base, rows, variant_rows, translate, variation).getvalue()
#         job["count"] = len(rows)
#         job["progress"] = 100
#         job["status"] = "done"
#         job["message"] = (f"Done. {len(rows)} unique products exported"
#                           + (f", {len(variant_rows)} variation rows." if variation else ".") + note)
#         if errors:
#             job["message"] += f" ({len(errors)} collection(s) failed.)"
#     except Exception as e:  # noqa: BLE001
#         job["status"] = "error"
#         job["error"] = str(e)


# # --------------------------------------------------------------------------
# # Routes
# # --------------------------------------------------------------------------
# @app.post("/api/collections")
# def api_collections():
#     try:
#         raw_url = (request.json or {}).get("url")
#         base = normalize_base(raw_url)
#         cols = fetch_collections(base)          # pehle Shopify try
#         if not cols:                            # nahi mila -> generic mode
#             found = gs.discover(raw_url)
#             cols, base = found["collections"], found["base"]
#         if not cols:
#             return jsonify(error="No collections/categories found on this website."), 404
#         return jsonify(base=base, collections=cols)
#     except Exception as e:  # noqa: BLE001
#         return jsonify(error=str(e)), 400


# @app.post("/api/translate_titles")
# def api_translate_titles():
#     titles = (request.json or {}).get("titles", [])
#     return jsonify(translations=translate_short(titles, time.time() + 20))


# @app.post("/api/export")
# def api_export():
#     body = request.json or {}
#     try:
#         base = normalize_base(body.get("url"))
#     except Exception as e:  # noqa: BLE001
#         return jsonify(error=str(e)), 400
#     selected = body.get("collections") or []
#     if not selected:
#         return jsonify(error="Select at least one collection."), 400
#     handles = [c["handle"] for c in selected]
#     titles = {c["handle"]: c.get("title", c["handle"]) for c in selected}
#     translate = bool(body.get("translate", True))
#     variation = bool(body.get("variation_wise", False))
#     job_id = uuid.uuid4().hex
#     JOBS[job_id] = {"status": "running", "progress": 0, "message": "Starting...", "file": None}
#     threading.Thread(target=run_export, args=(job_id, base, handles, titles, translate, variation), daemon=True).start()
#     return jsonify(job_id=job_id)


# @app.get("/api/status/<job_id>")
# def api_status(job_id):
#     j = JOBS.get(job_id)
#     if not j:
#         return jsonify(error="Unknown job"), 404
#     return jsonify({k: j.get(k) for k in ("status", "progress", "message", "error", "count")})


# @app.get("/api/download/<job_id>")
# def api_download(job_id):
#     j = JOBS.get(job_id)
#     if not j or j.get("status") != "done":
#         return jsonify(error="File not ready"), 404
#     return send_file(
#         io.BytesIO(j["file"]),
#         as_attachment=True,
#         download_name="collection_products.xlsx",
#         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
#     )


# @app.get("/")
# def index():
#     return render_template_string(PAGE)


# PAGE = """<!doctype html>
# <html lang="en"><head><meta charset="utf-8">
# <meta name="viewport" content="width=device-width,initial-scale=1">
# <title>Collection Exporter</title>
# <style>
#  body{font-family:system-ui,Arial,sans-serif;background:#f3f4f6;margin:0;color:#111827}
#  .wrap{max-width:860px;margin:30px auto;padding:0 16px}
#  .card{background:#fff;border-radius:12px;padding:20px;margin-bottom:16px;box-shadow:0 1px 3px rgba(0,0,0,.1)}
#  h1{margin:0 0 4px;font-size:24px} h2{margin:0 0 12px;font-size:17px}
#  p.sub{margin:0 0 16px;color:#6b7280}
#  input[type=text]{width:100%;padding:11px;border:1px solid #d1d5db;border-radius:8px;font-size:15px;box-sizing:border-box}
#  button{background:#2563eb;color:#fff;border:0;padding:11px 18px;border-radius:8px;font-size:15px;cursor:pointer}
#  button:disabled{background:#9ca3af;cursor:not-allowed}
#  button.sec{background:#e5e7eb;color:#111827}
#  .row{display:flex;gap:10px;margin-top:10px;flex-wrap:wrap;align-items:center}
#  .list{max-height:380px;overflow:auto;border:1px solid #e5e7eb;border-radius:8px}
#  .item{display:flex;gap:10px;padding:9px 12px;border-bottom:1px solid #f3f4f6;align-items:center}
#  .item small{color:#6b7280;margin-left:auto}
#  .bar{height:10px;background:#e5e7eb;border-radius:6px;overflow:hidden;margin-top:10px}
#  .bar div{height:100%;width:0;background:#16a34a;transition:width .3s}
#  .err{color:#b91c1c;margin-top:10px} .hidden{display:none}
# </style></head><body><div class="wrap">
# <div class="card"><h1>Collection Exporter</h1>
# <p class="sub">Enter a store URL, pick collections, and export all products to Excel.</p>
# <h2>Step 1 - Website URL</h2>
# <input id="url" type="text" placeholder="https://example-store.com">
# <label style="display:block;margin-top:10px"><input type="checkbox" id="tr" checked> Translate everything to English (use this for non-English websites)</label>
# <label style="display:block;margin-top:8px"><input type="checkbox" id="vw"> Export variation-wise data? (one row per variation e.g. White gold / Pink gold, each with its own images)</label>
# <div class="row"><button id="analyze">Analyze Collections</button><span id="s1"></span></div>
# <div id="e1" class="err"></div></div>

# <div id="step2" class="card hidden"><h2>Step 2 - Select collections</h2>
# <div class="row"><input id="filter" type="text" placeholder="Search collections..." style="flex:1">
# <button class="sec" id="all">Select all</button><button class="sec" id="none">Clear</button></div>
# <div class="list" id="list" style="margin-top:10px"></div>
# <div class="row"><button id="export">Export Selected to Excel</button><span id="cnt"></span></div>
# <div class="bar hidden" id="bar"><div id="fill"></div></div>
# <div id="msg" style="margin-top:8px"></div><div id="e2" class="err"></div>
# <div class="row"><a id="dl" class="hidden"><button>Download Excel</button></a></div></div>
# </div>
# <script>
# let BASE="",COLS=[],TITLE_P=Promise.resolve();
# const $=id=>document.getElementById(id);
# async function post(u,b){const r=await fetch(u,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(b)});
#  const j=await r.json();if(!r.ok)throw new Error(j.error||"Request failed");return j;}
# function render(){const f=$("filter").value.toLowerCase();
#  $("list").innerHTML=COLS.map((c,i)=>({c,i})).filter(x=>(x.c.title+" "+(x.c.title_en||"")).toLowerCase().includes(f)||x.c.handle.includes(f))
#  .map(x=>`<label class="item"><input type="checkbox" data-i="${x.i}" ${x.c.sel?"checked":""}>
#  <span>${x.c.title_en||x.c.title}${x.c.title_en&&x.c.title_en!==x.c.title?` <em style="color:#6b7280">(${x.c.title})</em>`:""}</span><small>${x.c.products_count??""} ${x.c.products_count!=null?"products":""}</small></label>`).join("");
#  document.querySelectorAll("#list input").forEach(cb=>cb.onchange=()=>{COLS[cb.dataset.i].sel=cb.checked;count();});count();}
# function count(){$("cnt").textContent=COLS.filter(c=>c.sel).length+" selected of "+COLS.length;}
# $("filter").oninput=render;
# $("all").onclick=()=>{const f=$("filter").value.toLowerCase();COLS.forEach(c=>{if(c.title.toLowerCase().includes(f))c.sel=true});render();};
# $("none").onclick=()=>{COLS.forEach(c=>c.sel=false);render();};
# $("analyze").onclick=async()=>{$("e1").textContent="";$("s1").textContent="Analyzing...";$("analyze").disabled=true;
#  try{const j=await post("/api/collections",{url:$("url").value,translate:$("tr").checked});BASE=j.base;COLS=j.collections.map(c=>({...c,sel:false}));
#   $("step2").classList.remove("hidden");$("s1").textContent=COLS.length+" collections found";render();
#   TITLE_P=$("tr").checked?post("/api/translate_titles",{titles:COLS.map(c=>c.title)}).then(j=>{COLS.forEach(c=>c.title_en=j.translations[c.title]||c.title);render();}).catch(()=>{}):Promise.resolve();}
#  catch(e){$("e1").textContent=e.message;$("s1").textContent="";}$("analyze").disabled=false;};
# $("export").onclick=async()=>{$("e2").textContent="";$("dl").classList.add("hidden");$("export").disabled=true;$("msg").textContent="Preparing...";await Promise.race([TITLE_P,new Promise(r=>setTimeout(r,3000))]);
#  const sel=COLS.filter(c=>c.sel).map(c=>({handle:c.handle,title:c.title_en||c.title}));
#  try{$("export").disabled=true;$("bar").classList.remove("hidden");$("fill").style.width="0";
#   const {job_id}=await post("/api/export",{url:BASE,collections:sel,translate:$("tr").checked,variation_wise:$("vw").checked});
#   const t=setInterval(async()=>{const s=await (await fetch("/api/status/"+job_id)).json();
#    $("fill").style.width=s.progress+"%";$("msg").textContent=s.message||"";
#    if(s.status==="done"){clearInterval(t);$("dl").href="/api/download/"+job_id;$("dl").classList.remove("hidden");$("export").disabled=false;}
#    if(s.status==="error"){clearInterval(t);$("e2").textContent=s.error;$("export").disabled=false;}},1200);
#  }catch(e){$("e2").textContent=e.message;$("export").disabled=false;}};
# </script></body></html>"""


# if __name__ == "__main__":
#     app.run(host="0.0.0.0", port=5000, debug=False)


"""
Collection Exporter
-------------------
Web app: enter a website URL -> analyze all collections -> select collections
-> export every product (URL, name, description, ALL image URLs incl. variant
images) to an Excel sheet.

Works with Shopify-based stores (uses public /collections.json and
/collections/<handle>/products.json endpoints).

Run:  python app.py       ->  http://localhost:5000
"""

import io
import re
import threading
import time
import uuid
from urllib.parse import urlparse

import requests
from concurrent.futures import ThreadPoolExecutor, as_completed
from deep_translator import GoogleTranslator
from bs4 import BeautifulSoup
from flask import Flask, jsonify, render_template_string, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

app = Flask(__name__)

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
}
PAGE_LIMIT = 100
REQUEST_DELAY = 0.15  # seconds between requests, to be polite to the store
JOBS = {}  # job_id -> dict(status, progress, message, file, error)


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------
def normalize_base(url: str) -> str:
    url = (url or "").strip()
    if not url:
        raise ValueError("Please enter a website URL.")
    if not re.match(r"^https?://", url, re.I):
        url = "https://" + url
    p = urlparse(url)
    if not p.netloc:
        raise ValueError("Invalid URL.")
    base = f"{p.scheme}://{p.netloc}"
    first = p.path.strip("/").split("/")[0] if p.path.strip("/") else ""
    if re.fullmatch(r"[a-zA-Z]{2}(-[a-zA-Z]{2,4})?", first or "-"):
        base += "/" + first  # locale prefix, e.g. /en or /en-us
    return base


_SESSION = requests.Session()
_THROTTLE_LOCK = threading.Lock()
_LAST_REQ = [0.0]
MIN_INTERVAL = 0.5  # seconds between ANY two requests to the store (avoids HTTP 429)


class FatalHTTP(Exception):
    pass


def _throttle():
    with _THROTTLE_LOCK:
        wait = MIN_INTERVAL - (time.time() - _LAST_REQ[0])
        if wait > 0:
            time.sleep(wait)
        _LAST_REQ[0] = time.time()


def _http_get(url, params=None, accept=None, retries=6):
    """GET with throttling, Retry-After handling and clear error messages."""
    headers = dict(HEADERS)
    if accept:
        headers["Accept"] = accept
    last = "no response"
    for attempt in range(retries):
        _throttle()
        try:
            r = _SESSION.get(url, params=params, headers=headers, timeout=25)
            if r.status_code in (429, 430, 503):
                last = f"HTTP {r.status_code} (store is rate-limiting requests)"
                try:
                    ra = float(r.headers.get("Retry-After", 0))
                except ValueError:
                    ra = 0
                time.sleep(min(max(ra, 3 * (attempt + 1)), 30))
                continue
            if r.status_code in (401, 403, 404):
                raise FatalHTTP(f"HTTP {r.status_code}")
            r.raise_for_status()
            return r
        except FatalHTTP as e:
            raise RuntimeError(f"Request failed for {url}: {e}")
        except Exception as e:  # noqa: BLE001
            last = f"{type(e).__name__}: {str(e)[:120]}"
            time.sleep(1 + attempt)
    raise RuntimeError(f"Request failed for {url}: {last}")


def get_json(url, params=None, retries=6):
    return _http_get(url, params, "application/json, text/plain, */*", retries).json()


def html_to_text(html: str) -> str:
    if not html:
        return ""
    soup = BeautifulSoup(html, "html.parser")
    for br in soup.find_all("br"):
        br.replace_with("\n")
    for tag in soup.find_all(["p", "li", "div", "h1", "h2", "h3", "h4", "tr"]):
        tag.append("\n")
    text = soup.get_text()
    text = re.sub(r"[ \t\xa0]+", " ", text)
    text = re.sub(r"\n\s*\n+", "\n", text)
    return text.strip()


_TR_CACHE = {}
LAST_TR_ERROR = [""]
TRANSLATE_TIME_LIMIT = 120  # seconds; untranslated text stays in original language


def _split_chunks(text, limit=4500):
    chunks, cur = [], ""
    for line in text.split("\n"):
        while len(line) > limit:  # very long single line
            if cur:
                chunks.append(cur)
                cur = ""
            chunks.append(line[:limit])
            line = line[limit:]
        if len(cur) + len(line) + 1 > limit and cur:
            chunks.append(cur)
            cur = ""
        cur = f"{cur}\n{line}" if cur else line
    if cur:
        chunks.append(cur)
    return chunks


def _expired(deadline):
    return deadline is not None and time.time() > deadline


def translate_text(text, deadline=None):
    """Any language -> English (auto-detect). Returns original text on failure/timeout."""
    text = (text or "").strip()
    if not text:
        return ""
    if text in _TR_CACHE:
        return _TR_CACHE[text]
    parts, ok = [], True
    for chunk in _split_chunks(text):
        result = chunk
        translated = False
        for attempt in range(2):
            if _expired(deadline):
                break
            try:
                result = GoogleTranslator(source="auto", target="en").translate(chunk) or chunk
                translated = True
                break
            except Exception as e:  # noqa: BLE001
                LAST_TR_ERROR[0] = f"{type(e).__name__}: {str(e)[:150]}"
                time.sleep(0.5)
        ok = ok and translated
        parts.append(result)
    out = "\n".join(parts)
    if ok:
        _TR_CACHE[text] = out
    return out


def translate_many(texts, deadline=None, on_progress=None):
    texts = list(texts)
    out = [None] * len(texts)
    if not texts:
        return out
    with ThreadPoolExecutor(max_workers=16) as ex:
        futs = {ex.submit(translate_text, t, deadline): i for i, t in enumerate(texts)}
        n = 0
        for f in as_completed(futs):
            out[futs[f]] = f.result()
            n += 1
            if on_progress:
                on_progress(n, len(texts))
    return out


def translate_short(texts, deadline=None):
    """Fast translation of many short strings (names, titles) using batched requests.
    Returns dict {original: english}."""
    uniq = [t for t in dict.fromkeys((x or "").strip() for x in texts) if t]
    result = {t: _TR_CACHE[t] for t in uniq if t in _TR_CACHE}
    single = [t for t in uniq if t not in result and "\n" not in t]
    multi = [t for t in uniq if t not in result and "\n" in t]

    batches, cur, size = [], [], 0
    for t in single:
        if cur and (size + len(t) + 1 > 4000 or len(cur) >= 80):
            batches.append(cur)
            cur, size = [], 0
        cur.append(t)
        size += len(t) + 1
    if cur:
        batches.append(cur)

    def do(batch):
        if _expired(deadline):
            return {b: b for b in batch}
        try:
            out = GoogleTranslator(source="auto", target="en").translate("\n".join(batch))
            lines = (out or "").split("\n")
            if len(lines) == len(batch):
                return {b: (l.strip() or b) for b, l in zip(batch, lines)}
        except Exception as e:  # noqa: BLE001
            LAST_TR_ERROR[0] = f"{type(e).__name__}: {str(e)[:150]}"
        return {b: translate_text(b, deadline) for b in batch}

    with ThreadPoolExecutor(max_workers=8) as ex:
        for d in ex.map(do, batches):
            result.update(d)
    if not _expired(deadline):
        for t in single:
            if t in result:
                _TR_CACHE[t] = result[t]
    for t in multi:
        result[t] = translate_text(t, deadline)
    return result


def clean_img(src):
    if not src:
        return ""
    return "https:" + src if src.startswith("//") else src


# --------------------------------------------------------------------------
# Collection discovery
# --------------------------------------------------------------------------
def fetch_collections(base: str):
    collections, page = [], 1
    try:
        while True:
            data = get_json(f"{base}/collections.json", {"limit": PAGE_LIMIT, "page": page})
            items = data.get("collections", [])
            if not items:
                break
            for c in items:
                collections.append(
                    {
                        "handle": c["handle"],
                        "title": c.get("title") or c["handle"],
                        "products_count": c.get("products_count"),
                    }
                )
            if len(items) < PAGE_LIMIT:
                break
            page += 1
            time.sleep(REQUEST_DELAY)
    except Exception:  # noqa: BLE001
        collections = []

    if collections:
        return collections

    # Fallback: collection sitemap
    try:
        r = requests.get(f"{base}/sitemap.xml", headers=HEADERS, timeout=30)
        r.raise_for_status()
        sitemap_urls = re.findall(r"<loc>([^<]*sitemap_collections[^<]*)</loc>", r.text)
        handles = []
        for su in sitemap_urls:
            sr = requests.get(su, headers=HEADERS, timeout=30)
            handles += re.findall(r"/collections/([^<\s/]+)</loc>", sr.text)
        for h in dict.fromkeys(handles):
            collections.append({"handle": h, "title": h.replace("-", " ").title(), "products_count": None})
    except Exception:  # noqa: BLE001
        pass
    return collections


# --------------------------------------------------------------------------
# Product export
# --------------------------------------------------------------------------
def fetch_collection_products_json(base, handle):
    products, page = [], 1
    while True:
        data = get_json(
            f"{base}/collections/{handle}/products.json",
            {"limit": PAGE_LIMIT, "page": page},
        )
        items = data.get("products", [])
        if not items:
            break
        products += items
        if len(items) < PAGE_LIMIT:
            break
        page += 1
    return products


def fetch_collection_products_html(base, handle, max_pages=60):
    """Fallback: read product links from the collection pages, then load each product's JSON."""
    handles = []
    for page in range(1, max_pages + 1):
        html = fetch_html(f"{base}/collections/{handle}?page={page}")
        found = list(dict.fromkeys(re.findall(r"/products/([A-Za-z0-9._%\-]+)", html)))
        new = [h for h in found if h not in handles]
        if not new:
            break
        handles += new
    products = []
    for h in handles:
        try:
            prod = get_json(f"{base}/products/{h}.json").get("product")
            if prod:
                products.append(prod)
        except Exception:  # noqa: BLE001
            continue
    if not products:
        raise RuntimeError("no products found on the collection page")
    return products


def fetch_collection_products(base, handle):
    try:
        return fetch_collection_products_json(base, handle)
    except Exception as first:  # noqa: BLE001
        try:
            return fetch_collection_products_html(base, handle)
        except Exception as second:  # noqa: BLE001
            raise RuntimeError(f"{first} | fallback also failed: {second}")


def _style_sheet(sheet, widths):
    fill = PatternFill("solid", fgColor="1F2937")
    for c in sheet[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fill
    for i, width in enumerate(widths, 1):
        sheet.column_dimensions[chr(64 + i)].width = width
    sheet.freeze_panes = "A2"
    for row in sheet.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")


def build_workbook(base, rows, variant_rows, translated=False, variation=False):
    wb = Workbook()
    ws = wb.active
    ws.title = "Products"

    if variation:
        # One row per variation, with product data + that variation's images
        ws.title = "Variations"
        by_url = {r["url"]: r for r in rows}
        head = ["Collection(s)", "Product URL", "Product Name"]
        widths = [28, 50, 40]
        if translated:
            head.append("Original Name")
            widths.append(40)
        head += ["Variant Title", "Options", "SKU", "Price",
                 "Description (English)" if translated else "Description",
                 "Variant Image Count", "Variant Image URLs", "All Product Image URLs"]
        widths += [28, 36, 18, 12, 60, 12, 80, 80]
        ws.append(head)
        for v in variant_rows:
            r = by_url.get(v[0])
            if not r:
                continue
            line = [r["collections"], v[0], r["name"]]
            if translated:
                line.append(r.get("name_orig", r["name"]))
            line += [v[2], v[3], v[4], v[5], r["desc_text"][:32000], len(v[6]),
                     "\n".join(v[6])[:32000], "\n".join(r["images"])[:32000]]
            ws.append(line)
        _style_sheet(ws, widths)
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf

    if translated:
        head = ["Collection(s)", "Product URL", "Product Name (English)", "Original Name",
                "Description (English)", "Description (HTML, original language)",
                "Image Count", "All Image URLs", "Variant-wise Image URLs"]
        widths = [28, 50, 40, 40, 60, 40, 12, 80, 90]
    else:
        head = ["Collection(s)", "Product URL", "Product Name", "Description (text)",
                "Description (HTML)", "Image Count", "All Image URLs", "Variant-wise Image URLs"]
        widths = [28, 50, 40, 60, 40, 12, 80, 90]
    ws.append(head)
    for r in rows:
        line = [r["collections"], r["url"], r["name"]]
        if translated:
            line.append(r.get("name_orig", r["name"]))
        line += [r["desc_text"][:32000], r["desc_html"][:32000], len(r["images"]),
                 "\n".join(r["images"])[:32000], r.get("variant_images", "")[:32000]]
        ws.append(line)

    ws2 = wb.create_sheet("Variants")
    ws2.append(["Product URL", "Product Name", "Variant Title", "Options", "SKU", "Price",
                "Variant Image Count", "Variant Image URLs"])
    for v in variant_rows:
        ws2.append([v[0], v[1], v[2], v[3], v[4], v[5], len(v[6]), "\n".join(v[6])])

    fill = PatternFill("solid", fgColor="1F2937")
    for sheet, w in ((ws, widths), (ws2, [50, 40, 30, 36, 18, 12, 12, 80])):
        for c in sheet[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = fill
        for i, width in enumerate(w, 1):
            sheet.column_dimensions[chr(64 + i)].width = width
        sheet.freeze_panes = "A2"
        for row in sheet.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def extract_variant_images(p):
    """Return {variant_id: [image urls]} using every link Shopify exposes:
    variant.featured_image, variant.image_id, image.variant_ids, and image alt == option value."""
    images = p.get("images", [])
    by_id = {i.get("id"): clean_img(i.get("src")) for i in images}
    linked = {}
    for im in images:
        for vid in im.get("variant_ids") or []:
            linked.setdefault(vid, []).append(clean_img(im.get("src")))
    result = {}
    for v in p.get("variants", []):
        lst = []
        fi = v.get("featured_image") or {}
        if fi.get("src"):
            lst.append(clean_img(fi["src"]))
        if v.get("image_id") in by_id:
            lst.append(by_id[v["image_id"]])
        lst += linked.get(v["id"], [])
        vals = {str(x).strip().lower() for x in (v.get("option1"), v.get("option2"), v.get("option3")) if x}
        for im in images:
            alt = (im.get("alt") or "").strip().lower()
            if alt and alt in vals:
                lst.append(clean_img(im.get("src")))
        result[v["id"]] = [u for u in dict.fromkeys(lst) if u]
    return result


def fetch_html(url, retries=4):
    return _http_get(url, None, "text/html,*/*", retries).text


def find_variation_links(html, cur_handle):
    """Find swatch/variation links (other products of the same item, e.g. other colours)
    on a product page. Returns [(handle, label), ...] incl. the current product, or []."""
    soup = BeautifulSoup(html, "html.parser")

    def h_of(a):
        m = re.search(r"/products/([^/?#\"']+)", a.get("href", ""))
        return m.group(1) if m else None

    cur_tokens = set(cur_handle.split("-"))

    def similar(h):
        t = set(h.split("-"))
        return len(cur_tokens & t) / max(1, len(cur_tokens | t)) >= 0.5

    for a in soup.find_all("a", href=True):
        if h_of(a) != cur_handle:
            continue
        node = a.parent
        for _ in range(5):
            if node is None or node.name in ("body", "html"):
                break
            found = {}
            for x in node.find_all("a", href=True):
                h = h_of(x)
                if h and similar(h) and h not in found:
                    label = x.get_text(" ", strip=True)
                    if not label:
                        img = x.find("img")
                        label = (img.get("alt") if img else "") or ""
                    found[h] = label.strip()
            if len(found) >= 2:
                return list(found.items()) if len(found) <= 12 else []
            node = node.parent
    return []


def collect_variations(job, base, rows):
    """One output row per variation, each with its own description and ALL its images."""
    by_handle = {r["handle"]: r for r in rows}
    claimed, out = set(), []
    total = len(rows)
    for idx, r in enumerate(rows, 1):
        if r["handle"] in claimed:
            continue
        job["message"] = f"Analyzing variations {idx}/{total}..."
        job["progress"] = 55 + int(idx / total * 30)
        try:
            group = find_variation_links(fetch_html(f"{base}/products/{r['handle']}"), r["handle"])
        except Exception:  # noqa: BLE001
            group = []

        if len(group) >= 2:
            for h, label in group:
                claimed.add(h)
                src = by_handle.get(h)
                prod = src["raw"] if src else None
                if prod is None:
                    try:
                        prod = get_json(f"{base}/products/{h}.json").get("product")
                    except Exception:  # noqa: BLE001
                        prod = None
                if not prod:
                    continue
                v0 = (prod.get("variants") or [{}])[0]
                html_desc = prod.get("body_html") or ""
                out.append({
                    "collections": r["collections"], "product_url": r["url"], "name": r["name"],
                    "variation": label or prod.get("title", h),
                    "variation_url": f"{base}/products/{h}",
                    "desc_text": html_to_text(html_desc),
                    "images": [i for i in dict.fromkeys(
                        clean_img(im.get("src")) for im in prod.get("images", [])) if i],
                    "sku": v0.get("sku") or "", "price": v0.get("price", ""),
                })
            time.sleep(REQUEST_DELAY)
        else:
            # Normal Shopify variants: one row per first-option value (e.g. colour)
            claimed.add(r["handle"])
            prod = r["raw"]
            vimgs = extract_variant_images(prod)
            all_imgs = [i for i in dict.fromkeys(
                clean_img(im.get("src")) for im in prod.get("images", [])) if i]
            groups = {}
            for v in prod.get("variants", []):
                key = v.get("option1") or v.get("title") or "Default"
                g = groups.setdefault(key, {"imgs": [], "sku": v.get("sku") or "", "price": v.get("price", "")})
                g["imgs"] += vimgs.get(v["id"], [])
            for key, g in groups.items():
                imgs = [i for i in dict.fromkeys(g["imgs"]) if i] or all_imgs
                out.append({
                    "collections": r["collections"], "product_url": r["url"], "name": r["name"],
                    "variation": "Default" if key == "Default Title" else key,
                    "variation_url": r["url"],
                    "desc_text": r["desc_text"], "images": imgs,
                    "sku": g["sku"], "price": g["price"],
                })
    return out


def build_variation_workbook(vrows, translated=False):
    wb = Workbook()
    ws = wb.active
    ws.title = "Variations"
    max_imgs = min(max((len(v["images"]) for v in vrows), default=0), 30)
    head = ["Collection(s)", "Product URL", "Product Name", "Variation #", "Variation Name",
            "Variation URL", "SKU", "Price", "Description (English)" if translated else "Description",
            "Image Count", "All Image URLs"] + [f"Image {i}" for i in range(1, max_imgs + 1)]
    ws.append(head)
    counter = {}
    for v in vrows:
        n = counter[v["product_url"]] = counter.get(v["product_url"], 0) + 1
        ws.append([v["collections"], v["product_url"], v["name"], n, v["variation"],
                   v["variation_url"], v["sku"], v["price"], v["desc_text"][:32000],
                   len(v["images"]), "\n".join(v["images"])[:32000]]
                  + v["images"][:max_imgs])
    fill = PatternFill("solid", fgColor="1F2937")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fill
    from openpyxl.utils import get_column_letter
    fixed = [28, 50, 36, 11, 24, 50, 16, 10, 60, 11, 70]
    for i in range(1, len(head) + 1):
        ws.column_dimensions[get_column_letter(i)].width = fixed[i - 1] if i <= len(fixed) else 60
    ws.freeze_panes = "A2"
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def run_export(job_id, base, handles, titles, translate=False, variation=False):
    job = JOBS[job_id]
    try:
        total = len(handles)
        fetched, errors, done = {}, [], 0
        job["message"] = f"Fetching products from {total} collection(s)..."

        def fetch(h):
            try:
                return h, fetch_collection_products(base, h), None
            except Exception as e:  # noqa: BLE001
                return h, [], str(e)

        with ThreadPoolExecutor(max_workers=2) as ex:
            futs = [ex.submit(fetch, h) for h in handles]
            for f in as_completed(futs):
                h, prods, err = f.result()
                fetched[h] = prods
                if err:
                    errors.append(f"{h}: {err}")
                done += 1
                job["progress"] = int(done / total * 55)
                job["message"] = f"Fetched {done}/{total} collections"

        if errors and not any(fetched.values()):
            raise RuntimeError(errors[0])

        seen, variant_rows = {}, []
        for handle in handles:
            ctitle = titles.get(handle, handle)
            for p in fetched.get(handle, []):
                pid = p["id"]
                if pid in seen:
                    if ctitle not in seen[pid]["collections"].split(", "):
                        seen[pid]["collections"] += ", " + ctitle
                    continue
                url = f"{base}/products/{p['handle']}"
                images = [clean_img(i.get("src")) for i in p.get("images", [])]
                vimgs = extract_variant_images(p)
                opt_names = [o.get("name", "") for o in p.get("options", [])]
                for v in p.get("variants", []):
                    imgs = vimgs.get(v["id"], [])
                    images += imgs
                    vals = [v.get("option1"), v.get("option2"), v.get("option3")]
                    options = " | ".join(
                        f"{n}: {val}" for n, val in zip(opt_names, vals) if val
                    )
                    variant_rows.append([
                        url, p.get("title", ""), v.get("title", ""), options,
                        v.get("sku", "") or "", v.get("price", ""), imgs,
                    ])
                images = [i for i in dict.fromkeys(images) if i]
                seen[pid] = {
                    "collections": ctitle,
                    "handle": p["handle"],
                    "raw": p,
                    "url": url,
                    "name": p.get("title", ""),
                    "desc_html": p.get("body_html") or "",
                    "desc_text": html_to_text(p.get("body_html") or ""),
                    "images": images,
                }

        rows = list(seen.values())
        note = ""
        if variation:
            vrows = collect_variations(job, base, rows)
            if translate and vrows:
                LAST_TR_ERROR[0] = ""
                deadline = time.time() + TRANSLATE_TIME_LIMIT
                job["message"] = "Translating to English..."
                job["progress"] = 88
                tr = translate_short([v["name"] for v in vrows] + [v["variation"] for v in vrows], deadline)
                descs = list({v["desc_text"].strip() for v in vrows if v["desc_text"].strip()})
                tr.update(dict(zip(descs, translate_many(descs, deadline))))
                for v in vrows:
                    for k in ("name", "variation", "desc_text"):
                        v[k] = tr.get((v[k] or "").strip(), v[k])
                if _expired(deadline):
                    note += " Translation time limit reached - some text may remain in the original language."
                if LAST_TR_ERROR[0]:
                    note += f" Translation service error: {LAST_TR_ERROR[0]}"
            job["message"] = "Building Excel file..."
            job["progress"] = 98
            job["file"] = build_variation_workbook(vrows, translate).getvalue()
            job["count"] = len(vrows)
            job["progress"] = 100
            job["status"] = "done"
            job["message"] = (f"Done. {len(rows)} products analyzed, {len(vrows)} variation rows exported." + note
                              + (f" ({len(errors)} collection(s) failed: {errors[0][:200]})" if errors else ""))
            return
        if translate and rows:
            LAST_TR_ERROR[0] = ""
            deadline = time.time() + TRANSLATE_TIME_LIMIT
            job["message"] = f"Translating names ({len(rows)} products)..."
            job["progress"] = 60
            short = ([r["name"] for r in rows] + [v[1] for v in variant_rows]
                     + [v[2] for v in variant_rows] + [v[3] for v in variant_rows])
            tr = translate_short(short, deadline)

            descs = list({r["desc_text"].strip() for r in rows if r["desc_text"].strip()})

            def prog(n, t):
                job["progress"] = 60 + int(n / t * 35)
                job["message"] = f"Translating descriptions {n}/{t}..."

            tr.update(dict(zip(descs, translate_many(descs, deadline, prog))))

            def tg(x):
                return tr.get((x or "").strip(), x)

            for r in rows:
                r["name_orig"] = r["name"]
                r["name"] = tg(r["name"])
                r["desc_text"] = tg(r["desc_text"])
            for v in variant_rows:
                v[1], v[2], v[3] = tg(v[1]), tg(v[2]), tg(v[3])
            if _expired(deadline):
                note += " Translation time limit reached - some text may remain in the original language."
            if LAST_TR_ERROR[0]:
                note += f" Translation service error: {LAST_TR_ERROR[0]}"

        # variant-wise image summary per product (uses translated variant titles)
        grouped = {}
        for v in variant_rows:
            if v[6]:
                label = v[2] or v[3] or "Default"
                grouped.setdefault(v[0], []).append(f"{label}: " + ", ".join(v[6]))
        for r in rows:
            r["variant_images"] = "\n".join(grouped.get(r["url"], []))

        job["message"] = "Building Excel file..."
        job["progress"] = 98
        job["file"] = build_workbook(base, rows, variant_rows, translate, variation).getvalue()
        job["count"] = len(rows)
        job["progress"] = 100
        job["status"] = "done"
        job["message"] = (f"Done. {len(rows)} unique products exported"
                          + (f", {len(variant_rows)} variation rows." if variation else ".") + note)
        if errors:
            job["message"] += f" ({len(errors)} collection(s) failed: {errors[0][:200]})"
    except Exception as e:  # noqa: BLE001
        job["status"] = "error"
        job["error"] = str(e)


# --------------------------------------------------------------------------
# Routes
# --------------------------------------------------------------------------
@app.post("/api/collections")
def api_collections():
    try:
        base = normalize_base((request.json or {}).get("url"))
        cols = fetch_collections(base)
        if not cols:
            return jsonify(error=(
                "No collections found. This tool supports Shopify-based stores "
                "that expose /collections.json."
            )), 404
        return jsonify(base=base, collections=cols)
    except Exception as e:  # noqa: BLE001
        return jsonify(error=str(e)), 400


@app.post("/api/translate_titles")
def api_translate_titles():
    titles = (request.json or {}).get("titles", [])
    return jsonify(translations=translate_short(titles, time.time() + 20))


@app.post("/api/export")
def api_export():
    body = request.json or {}
    try:
        base = normalize_base(body.get("url"))
    except Exception as e:  # noqa: BLE001
        return jsonify(error=str(e)), 400
    selected = body.get("collections") or []
    if not selected:
        return jsonify(error="Select at least one collection."), 400
    handles = [c["handle"] for c in selected]
    titles = {c["handle"]: c.get("title", c["handle"]) for c in selected}
    translate = bool(body.get("translate", True))
    variation = bool(body.get("variation_wise", False))
    job_id = uuid.uuid4().hex
    JOBS[job_id] = {"status": "running", "progress": 0, "message": "Starting...", "file": None}
    threading.Thread(target=run_export, args=(job_id, base, handles, titles, translate, variation), daemon=True).start()
    return jsonify(job_id=job_id)


@app.get("/api/status/<job_id>")
def api_status(job_id):
    j = JOBS.get(job_id)
    if not j:
        return jsonify(error="Unknown job"), 404
    return jsonify({k: j.get(k) for k in ("status", "progress", "message", "error", "count")})


@app.get("/api/download/<job_id>")
def api_download(job_id):
    j = JOBS.get(job_id)
    if not j or j.get("status") != "done":
        return jsonify(error="File not ready"), 404
    return send_file(
        io.BytesIO(j["file"]),
        as_attachment=True,
        download_name="collection_products.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/")
def index():
    return render_template_string(PAGE)


PAGE = """<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Collection Exporter</title>
<style>
 body{font-family:system-ui,Arial,sans-serif;background:#f3f4f6;margin:0;color:#111827}
 .wrap{max-width:860px;margin:30px auto;padding:0 16px}
 .card{background:#fff;border-radius:12px;padding:20px;margin-bottom:16px;box-shadow:0 1px 3px rgba(0,0,0,.1)}
 h1{margin:0 0 4px;font-size:24px} h2{margin:0 0 12px;font-size:17px}
 p.sub{margin:0 0 16px;color:#6b7280}
 input[type=text]{width:100%;padding:11px;border:1px solid #d1d5db;border-radius:8px;font-size:15px;box-sizing:border-box}
 button{background:#2563eb;color:#fff;border:0;padding:11px 18px;border-radius:8px;font-size:15px;cursor:pointer}
 button:disabled{background:#9ca3af;cursor:not-allowed}
 button.sec{background:#e5e7eb;color:#111827}
 .row{display:flex;gap:10px;margin-top:10px;flex-wrap:wrap;align-items:center}
 .list{max-height:380px;overflow:auto;border:1px solid #e5e7eb;border-radius:8px}
 .item{display:flex;gap:10px;padding:9px 12px;border-bottom:1px solid #f3f4f6;align-items:center}
 .item small{color:#6b7280;margin-left:auto}
 .bar{height:10px;background:#e5e7eb;border-radius:6px;overflow:hidden;margin-top:10px}
 .bar div{height:100%;width:0;background:#16a34a;transition:width .3s}
 .err{color:#b91c1c;margin-top:10px} .hidden{display:none}
</style></head><body><div class="wrap">
<div class="card"><h1>Collection Exporter</h1>
<p class="sub">Enter a store URL, pick collections, and export all products to Excel.</p>
<h2>Step 1 - Website URL</h2>
<input id="url" type="text" placeholder="https://example-store.com">
<label style="display:block;margin-top:10px"><input type="checkbox" id="tr" checked> Translate everything to English (use this for non-English websites)</label>
<label style="display:block;margin-top:8px"><input type="checkbox" id="vw"> Export variation-wise data? (one row per variation e.g. White gold / Pink gold, each with its own images)</label>
<div class="row"><button id="analyze">Analyze Collections</button><span id="s1"></span></div>
<div id="e1" class="err"></div></div>

<div id="step2" class="card hidden"><h2>Step 2 - Select collections</h2>
<div class="row"><input id="filter" type="text" placeholder="Search collections..." style="flex:1">
<button class="sec" id="all">Select all</button><button class="sec" id="none">Clear</button></div>
<div class="list" id="list" style="margin-top:10px"></div>
<div class="row"><button id="export">Export Selected to Excel</button><span id="cnt"></span></div>
<div class="bar hidden" id="bar"><div id="fill"></div></div>
<div id="msg" style="margin-top:8px"></div><div id="e2" class="err"></div>
<div class="row"><a id="dl" class="hidden"><button>Download Excel</button></a></div></div>
</div>
<script>
let BASE="",COLS=[],TITLE_P=Promise.resolve();
const $=id=>document.getElementById(id);
async function post(u,b){const r=await fetch(u,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(b)});
 const j=await r.json();if(!r.ok)throw new Error(j.error||"Request failed");return j;}
function render(){const f=$("filter").value.toLowerCase();
 $("list").innerHTML=COLS.map((c,i)=>({c,i})).filter(x=>(x.c.title+" "+(x.c.title_en||"")).toLowerCase().includes(f)||x.c.handle.includes(f))
 .map(x=>`<label class="item"><input type="checkbox" data-i="${x.i}" ${x.c.sel?"checked":""}>
 <span>${x.c.title_en||x.c.title}${x.c.title_en&&x.c.title_en!==x.c.title?` <em style="color:#6b7280">(${x.c.title})</em>`:""}</span><small>${x.c.products_count??""} ${x.c.products_count!=null?"products":""}</small></label>`).join("");
 document.querySelectorAll("#list input").forEach(cb=>cb.onchange=()=>{COLS[cb.dataset.i].sel=cb.checked;count();});count();}
function count(){$("cnt").textContent=COLS.filter(c=>c.sel).length+" selected of "+COLS.length;}
$("filter").oninput=render;
$("all").onclick=()=>{const f=$("filter").value.toLowerCase();COLS.forEach(c=>{if(c.title.toLowerCase().includes(f))c.sel=true});render();};
$("none").onclick=()=>{COLS.forEach(c=>c.sel=false);render();};
$("analyze").onclick=async()=>{$("e1").textContent="";$("s1").textContent="Analyzing...";$("analyze").disabled=true;
 try{const j=await post("/api/collections",{url:$("url").value,translate:$("tr").checked});BASE=j.base;COLS=j.collections.map(c=>({...c,sel:false}));
  $("step2").classList.remove("hidden");$("s1").textContent=COLS.length+" collections found";render();
  TITLE_P=$("tr").checked?post("/api/translate_titles",{titles:COLS.map(c=>c.title)}).then(j=>{COLS.forEach(c=>c.title_en=j.translations[c.title]||c.title);render();}).catch(()=>{}):Promise.resolve();}
 catch(e){$("e1").textContent=e.message;$("s1").textContent="";}$("analyze").disabled=false;};
$("export").onclick=async()=>{$("e2").textContent="";$("dl").classList.add("hidden");$("export").disabled=true;$("msg").textContent="Preparing...";await Promise.race([TITLE_P,new Promise(r=>setTimeout(r,3000))]);
 const sel=COLS.filter(c=>c.sel).map(c=>({handle:c.handle,title:c.title_en||c.title}));
 try{$("export").disabled=true;$("bar").classList.remove("hidden");$("fill").style.width="0";
  const {job_id}=await post("/api/export",{url:BASE,collections:sel,translate:$("tr").checked,variation_wise:$("vw").checked});
  const t=setInterval(async()=>{const s=await (await fetch("/api/status/"+job_id)).json();
   $("fill").style.width=s.progress+"%";$("msg").textContent=s.message||"";
   if(s.status==="done"){clearInterval(t);$("dl").href="/api/download/"+job_id;$("dl").classList.remove("hidden");$("export").disabled=false;}
   if(s.status==="error"){clearInterval(t);$("e2").textContent=s.error;$("export").disabled=false;}},1200);
 }catch(e){$("e2").textContent=e.message;$("export").disabled=false;}};
</script></body></html>"""


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)