#!/usr/bin/env python3
"""
Shopify Product Details Capture

Web UI and CLI exporter for Shopify public product data or Admin API data.
"""

import argparse
import csv
import io
import json
import sys
import time
from urllib.parse import urlparse

import requests
from flask import Flask, jsonify, render_template_string, request, send_file


API_VERSION = "2025-01"
HEADERS = {"User-Agent": "Mozilla/5.0 (ShopifyExporter)"}
PRODUCT_COLS = [
    "id", "handle", "title", "body_html", "vendor", "product_type", "tags",
    "status", "created_at", "updated_at", "published_at", "options", "image_urls",
]
VARIANT_COLS = [
    "variant_id", "variant_title", "variant_sku", "variant_price",
    "variant_compare_at_price", "variant_barcode", "variant_available",
    "variant_inventory_quantity", "variant_weight", "variant_option1",
    "variant_option2", "variant_option3", "variant_image",
]
MANDATORY = ["handle", "title"]

app = Flask(__name__)


def clean_store(store):
    store = (store or "").strip()
    if not store:
        raise ValueError("Store domain is required")
    if not store.startswith(("http://", "https://")):
        store = "https://" + store
    domain = urlparse(store).netloc
    if not domain:
        raise ValueError("Enter a valid store domain")
    return domain


def fetch_public(domain, limit=None):
    products, page = [], 1
    while True:
        url = f"https://{domain}/products.json?limit=250&page={page}"
        response = requests.get(url, headers=HEADERS, timeout=30)
        if response.status_code == 429:
            time.sleep(3)
            continue
        if response.status_code != 200:
            raise RuntimeError(
                f"HTTP {response.status_code}: products.json is unavailable "
                "(the store may be password-protected)"
            )
        batch = response.json().get("products", [])
        if not batch:
            break
        products.extend(batch)
        if limit and len(products) >= limit:
            return products[:limit]
        page += 1
        time.sleep(0.5)
    return products


def normalize_public(product):
    images = {item["id"]: item["src"] for item in product.get("images", [])}
    prod = {
        "id": product.get("id"),
        "handle": product.get("handle"),
        "title": product.get("title"),
        "body_html": product.get("body_html"),
        "vendor": product.get("vendor"),
        "product_type": product.get("product_type"),
        "tags": ", ".join(product["tags"]) if isinstance(product.get("tags"), list) else product.get("tags", ""),
        "status": "active",
        "created_at": product.get("created_at"),
        "updated_at": product.get("updated_at"),
        "published_at": product.get("published_at"),
        "options": " | ".join(
            f'{option["name"]}: {", ".join(option["values"])}'
            for option in product.get("options", [])
        ),
        "image_urls": " | ".join(item["src"] for item in product.get("images", [])),
    }
    variants = []
    for variant in product.get("variants", []):
        variants.append({
            "variant_id": variant.get("id"),
            "variant_title": variant.get("title"),
            "variant_sku": variant.get("sku"),
            "variant_price": variant.get("price"),
            "variant_compare_at_price": variant.get("compare_at_price"),
            "variant_barcode": variant.get("barcode"),
            "variant_available": variant.get("available"),
            "variant_inventory_quantity": variant.get("inventory_quantity", ""),
            "variant_weight": f'{variant.get("grams", "")} g',
            "variant_option1": variant.get("option1"),
            "variant_option2": variant.get("option2"),
            "variant_option3": variant.get("option3"),
            "variant_image": images.get(variant.get("image_id"), ""),
        })
    return prod, variants, {}


GQL = """
query($after: String) {
  products(first: 50, after: $after) {
    pageInfo { hasNextPage endCursor }
    nodes {
      id handle title descriptionHtml vendor productType tags status
      createdAt updatedAt publishedAt
      options { name values }
      images(first: 50) { nodes { url } }
      metafields(first: 100) { nodes { namespace key value type } }
      variants(first: 100) { nodes {
        id title sku price compareAtPrice barcode inventoryQuantity availableForSale
        weight weightUnit selectedOptions { name value } image { url }
      } }
    }
  }
}
"""


def fetch_admin(domain, token, limit=None):
    url = f"https://{domain}/admin/api/{API_VERSION}/graphql.json"
    headers = {"X-Shopify-Access-Token": token, "Content-Type": "application/json"}
    products, after = [], None
    while True:
        response = requests.post(
            url, headers=headers,
            json={"query": GQL, "variables": {"after": after}},
            timeout=60,
        )
        if response.status_code == 429:
            time.sleep(2)
            continue
        if response.status_code != 200:
            raise RuntimeError(
                f"HTTP {response.status_code}: use a .myshopify.com domain "
                "and verify the Admin API token"
            )
        data = response.json()
        if "errors" in data:
            if any("THROTTLED" in str(error) for error in data["errors"]):
                time.sleep(2)
                continue
            raise RuntimeError(str(data["errors"]))
        block = data["data"]["products"]
        products.extend(block["nodes"])
        if limit and len(products) >= limit:
            return products[:limit]
        if not block["pageInfo"]["hasNextPage"]:
            break
        after = block["pageInfo"]["endCursor"]
        time.sleep(0.5)
    return products


def normalize_admin(product):
    prod = {
        "id": product["id"].split("/")[-1],
        "handle": product["handle"],
        "title": product["title"],
        "body_html": product.get("descriptionHtml"),
        "vendor": product.get("vendor"),
        "product_type": product.get("productType"),
        "tags": ", ".join(product.get("tags", [])),
        "status": product.get("status"),
        "created_at": product.get("createdAt"),
        "updated_at": product.get("updatedAt"),
        "published_at": product.get("publishedAt"),
        "options": " | ".join(
            f'{option["name"]}: {", ".join(option["values"])}'
            for option in product.get("options", [])
        ),
        "image_urls": " | ".join(
            image["url"] for image in product["images"]["nodes"]
        ),
    }
    variants = []
    for variant in product["variants"]["nodes"]:
        selected = [option["value"] for option in variant.get("selectedOptions", [])] + ["", "", ""]
        variants.append({
            "variant_id": variant["id"].split("/")[-1],
            "variant_title": variant.get("title"),
            "variant_sku": variant.get("sku"),
            "variant_price": variant.get("price"),
            "variant_compare_at_price": variant.get("compareAtPrice"),
            "variant_barcode": variant.get("barcode"),
            "variant_available": variant.get("availableForSale"),
            "variant_inventory_quantity": variant.get("inventoryQuantity"),
            "variant_weight": f'{variant.get("weight", "")} {variant.get("weightUnit", "")}'.strip(),
            "variant_option1": selected[0],
            "variant_option2": selected[1],
            "variant_option3": selected[2],
            "variant_image": (variant.get("image") or {}).get("url", ""),
        })
    metafields = {
        f'metafield.{item["namespace"]}.{item["key"]}': item["value"]
        for item in product["metafields"]["nodes"]
    }
    return prod, variants, metafields


def build_rows(products, normalize, per_product):
    rows = []
    for product in products:
        prod, variants, metafields = normalize(product)
        base = {**prod, **metafields}
        if per_product or not variants:
            row = dict(base)
            for column in VARIANT_COLS:
                row[column] = " | ".join(str(variant.get(column, "")) for variant in variants)
            rows.append(row)
        else:
            for variant in variants:
                rows.append({**base, **variant})
    return rows


def available_metafields(rows):
    result = []
    for row in rows:
        for key in row:
            if key.startswith("metafield.") and key not in result:
                result.append(key)
    return result


def pick_columns(rows, fields, metafields, has_meta):
    all_meta = available_metafields(rows)
    if fields is None:
        columns = [column for column in PRODUCT_COLS + VARIANT_COLS if column not in MANDATORY]
    elif fields == ["none"]:
        columns = []
    else:
        columns = [column for column in fields if column not in MANDATORY]
        bad = [column for column in columns if column not in PRODUCT_COLS + VARIANT_COLS]
        if bad:
            raise ValueError(f"Invalid fields: {', '.join(bad)}")

    if metafields is None:
        meta_columns = all_meta if has_meta and fields is None else []
    elif metafields == ["all"]:
        meta_columns = all_meta
    elif metafields == ["none"]:
        meta_columns = []
    else:
        meta_columns = [
            item if item.startswith("metafield.") else f"metafield.{item}"
            for item in metafields
        ]
    return MANDATORY + columns + meta_columns


def make_export(rows, columns, fmt):
    data = [{column: row.get(column, "") for column in columns} for row in rows]
    if fmt == "json":
        return io.BytesIO(json.dumps(data, ensure_ascii=False, indent=2, default=str).encode("utf-8")), "application/json"
    if fmt == "xlsx":
        try:
            from openpyxl import Workbook
        except ImportError:
            raise RuntimeError("openpyxl is not installed")
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(columns)
        for item in data:
            sheet.append(["" if item[column] is None else str(item[column])[:32000] for column in columns])
        output = io.BytesIO()
        workbook.save(output)
        output.seek(0)
        return output, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    output = io.StringIO(newline="")
    writer = csv.DictWriter(output, fieldnames=columns)
    writer.writeheader()
    writer.writerows(data)
    return io.BytesIO(output.getvalue().encode("utf-8-sig")), "text/csv"


def fetch_products(domain, token, limit):
    if token:
        return fetch_admin(domain, token, limit), normalize_admin, True
    return fetch_public(domain, limit), normalize_public, False


@app.route("/")
def index():
    return render_template_string(PAGE)


@app.route("/preview", methods=["POST"])
def preview():
    try:
        data = request.get_json(force=True)
        domain = clean_store(data.get("store"))
        token = (data.get("token") or "").strip() or None
        limit = min(max(int(data.get("limit") or 25), 1), 250)
        products, normalize, has_meta = fetch_products(domain, token, limit)
        rows = build_rows(products, normalize, bool(data.get("per_product")))
        metafields = available_metafields(rows)
        preview_rows = []
        for row in rows[:10]:
            preview_rows.append({key: row.get(key, "") for key in MANDATORY if key in row})
        return jsonify(
            domain=domain,
            count=len(rows),
            products=len(products),
            has_metafields=has_meta,
            metafields=[item.replace("metafield.", "", 1) for item in metafields],
            preview=preview_rows,
        )
    except Exception as error:
        return jsonify(error=str(error)), 400


@app.route("/export", methods=["POST"])
def export():
    try:
        data = request.get_json(force=True)
        domain = clean_store(data.get("store"))
        token = (data.get("token") or "").strip() or None
        limit = int(data.get("limit") or 0) or None
        if limit:
            limit = max(1, limit)
        products, normalize, has_meta = fetch_products(domain, token, limit)
        if not products:
            raise RuntimeError("No products found")

        per_product = bool(data.get("per_product"))
        rows = build_rows(products, normalize, per_product)
        field_list = data.get("fields")
        fields = None if not field_list or "all" in field_list else field_list
        if fields == []:
            fields = ["none"]
        meta_list = data.get("metafields")
        metafields = None if not meta_list else meta_list
        if metafields and meta_list[0] in ("all", "none"):
            metafields = [meta_list[0]]

        columns = pick_columns(rows, fields, metafields, has_meta)
        fmt = data.get("format", "xlsx")
        if fmt not in ("csv", "xlsx", "json"):
            fmt = "csv"
        output, mimetype = make_export(rows, columns, fmt)
        extension = "xlsx" if fmt == "xlsx" else fmt
        return send_file(
            output,
            mimetype=mimetype,
            as_attachment=True,
            download_name=f"{domain.split('.')[0]}_products.{extension}",
        )
    except Exception as error:
        return jsonify(error=str(error)), 400


PAGE = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Shopify Product Details Capture // Anaria Hub</title>
  <style>
    :root { --bg:#030705; --panel:#07130d; --line:#12402c; --green:#00ff9c; --green2:#00b36e; --text:#d6ffe9; --muted:#79a990; --danger:#ff5577; }
    * { box-sizing:border-box; }
    body { margin:0; min-height:100vh; background:var(--bg); color:var(--text); font-family:"Cascadia Mono",Consolas,"Courier New",monospace; }
    body:after { content:""; position:fixed; inset:0; pointer-events:none; background:repeating-linear-gradient(0deg,rgba(0,0,0,.16) 0 1px,transparent 1px 3px); }
    .shell { position:relative; z-index:1; max-width:980px; margin:0 auto; padding:42px 18px; }
    .header { border:1px solid var(--line); border-radius:14px; padding:24px; background:linear-gradient(135deg,rgba(0,255,156,.06),rgba(7,19,13,.96)); margin-bottom:18px; }
    h1 { margin:0 0 6px; color:var(--green); font-size:22px; letter-spacing:.5px; }
    .sub { color:var(--muted); font-size:12px; }
    .grid { display:grid; grid-template-columns:1fr 1fr; gap:18px; }
    .card { border:1px solid var(--line); border-radius:14px; background:rgba(7,19,13,.96); padding:20px; }
    .card h2 { margin:0 0 14px; color:var(--green); font-size:13px; text-transform:uppercase; letter-spacing:1.4px; }
    label { display:block; color:var(--muted); font-size:11px; margin:12px 0 6px; text-transform:uppercase; }
    input, select { width:100%; border:1px solid var(--line); background:#020806; color:var(--text); border-radius:8px; padding:11px 12px; outline:none; font:13px inherit; }
    input:focus, select:focus { border-color:var(--green2); box-shadow:0 0 0 3px rgba(0,255,156,.07); }
    .fields { display:grid; grid-template-columns:1fr 1fr; gap:7px 12px; max-height:290px; overflow:auto; padding-right:4px; }
    .check { display:flex; align-items:center; gap:8px; color:var(--text); font-size:12px; margin:0; text-transform:none; }
    .check input { width:15px; height:15px; accent-color:var(--green); }
    .actions { display:flex; gap:10px; margin-top:16px; }
    button { border:0; border-radius:8px; padding:11px 16px; font:700 12px inherit; cursor:pointer; }
    .primary { background:var(--green); color:#00150d; }
    .secondary { background:transparent; color:var(--green); border:1px solid var(--green2); }
    button:disabled { opacity:.55; cursor:not-allowed; }
    #status { min-height:20px; margin-top:12px; color:var(--muted); font-size:12px; white-space:pre-wrap; }
    #status.error { color:var(--danger); }
    .table-wrap { margin-top:18px; overflow:auto; border:1px solid var(--line); border-radius:10px; }
    table { width:100%; border-collapse:collapse; font-size:12px; }
    th, td { padding:9px 10px; text-align:left; border-bottom:1px solid rgba(18,64,44,.7); }
    th { color:var(--green); background:#09170f; }
    @media(max-width:760px) { .grid { grid-template-columns:1fr; } .fields { grid-template-columns:1fr; } }
  </style>
</head>
<body>
  <main class="shell">
    <header class="header">
      <h1>▸ Shopify Product Details Capture</h1>
      <div class="sub">Public store export or Admin API export with metafields</div>
    </header>
    <div class="grid">
      <section class="card">
        <h2>01 / Store Connection</h2>
        <label for="store">Store domain</label>
        <input id="store" placeholder="mystore.com">
        <label for="token">Admin API token <span>(optional)</span></label>
        <input id="token" type="password" placeholder="shpat_xxxxx">
        <div class="grid" style="grid-template-columns:1fr 1fr;gap:10px">
          <div><label for="limit">Product limit</label><input id="limit" type="number" value="250" min="1"></div>
          <div><label for="format">Export format</label><select id="format"><option value="xlsx">Excel (.xlsx)</option><option value="csv">CSV</option><option value="json">JSON</option></select></div>
        </div>
        <label class="check"><input id="perProduct" type="checkbox"> One product per row (join variants)</label>
        <div class="actions">
          <button class="secondary" id="previewBtn" type="button">Preview</button>
          <button class="primary" id="exportBtn" type="button">Export File</button>
        </div>
        <div id="status"></div>
      </section>
      <section class="card">
        <h2>02 / Fields</h2>
        <label class="check"><input id="allFields" type="checkbox" checked> Export all fields</label>
        <div class="fields" id="fields"></div>
        <label for="metafields">Metafields <span>(comma separated namespace.key)</span></label>
        <input id="metafields" placeholder="custom.fabric, custom.care">
        <label class="check"><input id="allMetafields" type="checkbox"> Export all available metafields</label>
      </section>
    </div>
    <div class="table-wrap" id="previewWrap" style="display:none">
      <table><thead id="previewHead"></thead><tbody id="previewBody"></tbody></table>
    </div>
  </main>
  <script>
    const PRODUCT_FIELDS = "__PRODUCT_FIELDS__";
    const VARIANT_FIELDS = "__VARIANT_FIELDS__";
    const fieldsEl = document.getElementById("fields");
    const allFields = document.getElementById("allFields");
    [...PRODUCT_FIELDS, ...VARIANT_FIELDS].forEach(field => {
      const label = document.createElement("label");
      label.className = "check";
      label.innerHTML = `<input type="checkbox" class="field" value="${field}"> ${field}`;
      fieldsEl.appendChild(label);
    });
    allFields.addEventListener("change", () => {
      document.querySelectorAll(".field").forEach(input => input.disabled = allFields.checked);
    });
    document.querySelectorAll(".field").forEach(input => input.disabled = true);

    function setStatus(text, isError=false) {
      const status = document.getElementById("status");
      status.textContent = text;
      status.className = isError ? "error" : "";
    }
    function payload() {
      return {
        store: document.getElementById("store").value,
        token: document.getElementById("token").value,
        limit: Number(document.getElementById("limit").value || 250),
        per_product: document.getElementById("perProduct").checked
      };
    }

    document.getElementById("previewBtn").addEventListener("click", async () => {
      setStatus("Fetching preview...");
      try {
        const response = await fetch("/preview", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify(payload())});
        const data = await response.json();
        if (!response.ok) throw new Error(data.error || "Preview failed");
        setStatus(`Found ${data.products} products (${data.count} export rows).`);
        const wrap = document.getElementById("previewWrap");
        const head = document.getElementById("previewHead");
        const body = document.getElementById("previewBody");
        if (data.preview.length) {
          const keys = Object.keys(data.preview[0]);
          head.innerHTML = "<tr>" + keys.map(k => `<th>${k}</th>`).join("") + "</tr>";
          body.innerHTML = data.preview.map(row => "<tr>" + keys.map(k => `<td>${String(row[k] ?? "").replace(/[&<>]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]))}</td>`).join("") + "</tr>").join("");
          wrap.style.display = "block";
        } else {
          wrap.style.display = "none";
        }
      } catch (error) {
        setStatus(error.message, true);
      }
    });

    document.getElementById("exportBtn").addEventListener("click", async () => {
      setStatus("Preparing export...");
      const selected = [...document.querySelectorAll(".field:checked")].map(input => input.value);
      const metaText = document.getElementById("metafields").value.trim();
      const metaFields = document.getElementById("allMetafields").checked ? ["all"] : (metaText ? metaText.split(",").map(v => v.trim()).filter(Boolean) : null);
      const body = {...payload(),
        format: document.getElementById("format").value,
        fields: allFields.checked ? ["all"] : (selected.length ? selected : ["none"]),
        metafields: metaFields
      };
      try {
        const response = await fetch("/export", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify(body)});
        if (!response.ok) {
          const data = await response.json();
          throw new Error(data.error || "Export failed");
        }
        const blob = await response.blob();
        const disposition = response.headers.get("Content-Disposition") || "";
        const match = disposition.match(/filename=\"?([^\";]+)/);
        const link = document.createElement("a");
        link.href = URL.createObjectURL(blob);
        link.download = match ? match[1] : "shopify_products";
        document.body.appendChild(link); link.click(); link.remove();
        setStatus("Download ready.");
      } catch (error) {
        setStatus(error.message, true);
      }
    });
  </script>
</body>
</html>"""

PAGE = PAGE.replace('"__PRODUCT_FIELDS__"', json.dumps(PRODUCT_COLS))
PAGE = PAGE.replace('"__VARIANT_FIELDS__"', json.dumps(VARIANT_COLS))


def ask(prompt, default=""):
    value = input(f"{prompt}" + (f" [{default}]" if default else "") + ": ").strip()
    return value or default


def main():
    parser = argparse.ArgumentParser(description="Shopify product details exporter")
    parser.add_argument("--store")
    parser.add_argument("--token")
    parser.add_argument("--fields")
    parser.add_argument("--metafields")
    parser.add_argument("--format", choices=["csv", "xlsx", "json"])
    parser.add_argument("--output")
    parser.add_argument("--per-product", action="store_true")
    parser.add_argument("--limit", type=int)
    parser.add_argument("--list-fields", action="store_true")
    args = parser.parse_args()

    if not args.store:
        print("=== Shopify Product Details Capture ===")
        args.store = ask("Store domain")
        args.token = ask("Admin API token (optional)") or None
        args.fields = ask("Fields (comma separated / all / none)", "all")
        if args.fields.lower() == "all":
            args.fields = None
        if args.token:
            args.metafields = ask("Metafields (namespace.key / all / none)", "all")
        args.format = ask("Format (csv/xlsx/json)", "xlsx")
        args.per_product = ask("One product per row? (y/n)", "n").lower() == "y"

    domain = clean_store(args.store)
    products, normalize, has_meta = fetch_products(domain, args.token, args.limit)
    if not products:
        raise RuntimeError("No products found")
    rows = build_rows(products, normalize, args.per_product)

    fields = None if not args.fields or args.fields.lower() == "all" else [
        item.strip() for item in args.fields.split(",") if item.strip()
    ]
    metafields = None if not args.metafields else [
        item.strip() for item in args.metafields.split(",") if item.strip()
    ]
    if metafields and len(metafields) == 1 and metafields[0].lower() in ("all", "none"):
        metafields = [metafields[0].lower()]
    columns = pick_columns(rows, fields, metafields, has_meta)
    fmt = args.format or "xlsx"
    output, mimetype = make_export(rows, columns, fmt)
    path = args.output or f"{domain.split('.')[0]}_products.{fmt}"
    with open(path, "wb") as file:
        file.write(output.read())
    print(f"Done! {len(rows)} rows, {len(columns)} columns -> {path}")


if __name__ == "__main__":
    if len(sys.argv) > 1:
        main()
    else:
        app.run(host="127.0.0.1", port=5103, debug=False)
