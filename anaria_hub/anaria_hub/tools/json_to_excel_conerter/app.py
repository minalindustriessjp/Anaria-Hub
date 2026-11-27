"""
JSON -> Excel Converter (Pure Python + Tkinter)
------------------------------------------------
Install:  pip install pandas openpyxl
Run:      python json_to_excel.py

Kya karta hai:
  * .json (ya .jsonl / ndjson) file upload karo
  * Tool khud dhundta hai ki records kahan hain (root list, ya "products", "data.items" jaisi key)
  * Nested JSON ko seedhe padhne layak TEXT me badal deta hai - Excel me { } [ ] jaisa JSON code nahi aata
        {"address": {"city": "Mumbai"}}         ->  column "address.city" = Mumbai
        {"tags": ["a", "b"]}                    ->  column "tags" = a, b
        {"variants": [{"sku":"X","price":5}]}   ->  column "variants" = sku: X; price: 5
  * Nested list of objects (variants jaisi) ke 3 tareeke:
        1) Ek cell me readable text
        2) Alag-alag columns me expand (variants.1.sku, variants.2.sku ...)
        3) Alag sheet me (Parent Row se link ke saath)
"""

import io
import json
import os
import re
import tempfile
import traceback
import uuid
from collections import defaultdict
from decimal import Decimal

import pandas as pd
from flask import Flask, jsonify, render_template_string, request, send_file

ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
MAX_CELL = 32000  # Excel cell limit 32767
MAX_ROWS = 1_048_575
NUM_RE = re.compile(r"^-?(0|[1-9]\d*)(\.\d+)?$")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024
SESSIONS = {}


# ----------------------------------------------------------------------------
# Loading
# ----------------------------------------------------------------------------
def load_json(path):
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
        try:
            with open(path, "r", encoding=enc) as f:
                text = f.read()
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("File ki encoding read nahi ho payi")
    try:
        return json.loads(text)
    except json.JSONDecodeError as first_error:
        # JSON Lines (har line ek JSON object) try karo
        rows = []
        for line in text.splitlines():
            line = line.strip()
            if not line:
                continue
            try:
                rows.append(json.loads(line))
            except json.JSONDecodeError:
                raise ValueError(f"Ye valid JSON file nahi lag rahi: {first_error}")
        if rows:
            return rows
        raise ValueError("File khali hai")


# ----------------------------------------------------------------------------
# Value -> readable text
# ----------------------------------------------------------------------------
def is_scalar(v):
    return not isinstance(v, (dict, list))


def scalar_text(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        if v.is_integer() and abs(v) < 1e15:
            return str(int(v))
        s = repr(v)
        if "e" in s or "E" in s:
            s = format(Decimal(s), "f")
        return s
    return str(v)


def to_text(v):
    """Kisi bhi value (dict/list/scalar) ko padhne layak text me badlo."""
    if isinstance(v, dict):
        parts = []
        for k, x in v.items():
            t = to_text(x)
            if isinstance(x, dict) and t:
                t = f"({t})"
            parts.append(f"{k}: {t}")
        return "; ".join(parts)
    if isinstance(v, list):
        if all(is_scalar(x) for x in v):
            return ", ".join(scalar_text(x) for x in v)
        return " | ".join(to_text(x) for x in v)
    return scalar_text(v)


def flatten(obj, prefix, out, sep, mode, children=None, parent_id=None):
    for k, v in obj.items():
        key = f"{prefix}{sep}{k}" if prefix else str(k)
        if isinstance(v, dict):
            if v:
                flatten(v, key, out, sep, mode, children, parent_id)
            # khali dict {} ke liye koi column nahi banta (warna faltu khali column aata)
        elif isinstance(v, list):
            if all(is_scalar(x) for x in v):
                out[key] = ", ".join(scalar_text(x) for x in v)
            elif mode == "text":
                out[key] = to_text(v)
            elif mode == "expand":
                for i, item in enumerate(v, 1):
                    item_key = f"{key}{sep}{i}"
                    if isinstance(item, dict):
                        flatten(item, item_key, out, sep, mode, children, parent_id)
                    else:
                        out[item_key] = to_text(item)
            else:  # mode == "sheet"
                for item in v:
                    row = {"Parent Row": parent_id}
                    if isinstance(item, dict):
                        flatten(item, "", row, sep, "text")
                    else:
                        row["value"] = to_text(item)
                    children[key].append(row)
                out[key] = f"{len(v)} items (alag sheet '{key}' me)"
        else:
            out[key] = scalar_text(v)


# ----------------------------------------------------------------------------
# Records dhundna
# ----------------------------------------------------------------------------
def find_candidates(data):
    """Wo jagah dhundo jahan records (rows) ho sakte hain."""
    cands = []

    def walk(node, path, depth):
        if isinstance(node, list):
            if node and (all(isinstance(x, dict) for x in node) or not path):
                cands.append({"path": path, "kind": "list", "count": len(node)})
            return
        if isinstance(node, dict):
            if len(node) > 1 and all(isinstance(x, dict) for x in node.values()):
                cands.append({"path": path, "kind": "dictmap", "count": len(node)})
            if depth < 4:
                for k, v in node.items():
                    walk(v, path + (str(k),), depth + 1)

    if isinstance(data, dict):
        cands.append({"path": (), "kind": "single", "count": 1})
    walk(data, (), 0)
    if not cands:  # scalar root etc.
        cands.append({"path": (), "kind": "single", "count": 1})

    kind_text = {"list": "list", "dictmap": "dict of records", "single": "single record"}
    for c in cands:
        name = ".".join(c["path"]) or "root"
        c["label"] = f"{name}  -  {c['count']} records ({kind_text[c['kind']]})"
    return cands


def default_candidate(cands):
    def score(c):
        return (c["kind"] in ("list", "dictmap"), c["count"])
    return max(range(len(cands)), key=lambda i: score(cands[i]))


def get_records(data, cand):
    node = data
    for key in cand["path"]:
        node = node[key]
    if cand["kind"] == "list":
        return [x if isinstance(x, dict) else {"value": x} for x in node]
    if cand["kind"] == "dictmap":
        return [{"_key": k, **v} for k, v in node.items()]
    return [node if isinstance(node, dict) else {"value": node}]


# ----------------------------------------------------------------------------
# Tables
# ----------------------------------------------------------------------------
def clean_cell(x):
    if isinstance(x, str):
        x = ILLEGAL.sub("", x)
        if len(x) > MAX_CELL:
            x = x[:MAX_CELL]
    return x


def clean_df(df):
    return df.apply(lambda col: col.map(clean_cell))


def numbers_to_numeric(df):
    for col in df.columns:
        series = df[col]
        vals = [x for x in series if x != ""]
        if vals and all(
            isinstance(x, str) and NUM_RE.match(x) and len(x.replace("-", "").replace(".", "")) <= 15
            for x in vals
        ):
            df[col] = pd.to_numeric(series.replace("", float("nan")))
    return df


def build_tables(records, sep, mode, make_numbers=False):
    rows = []
    children = defaultdict(list)
    for i, rec in enumerate(records, 1):
        out = {}
        if mode == "sheet":
            out["Row No"] = i
        flatten(rec, "", out, sep, mode, children, i)
        rows.append(out)
    main = pd.DataFrame(rows).fillna("")
    main = clean_df(main)
    if make_numbers:
        main = numbers_to_numeric(main)

    child_dfs = {}
    for key, child_rows in children.items():
        df = pd.DataFrame(child_rows).fillna("")
        cols = ["Parent Row"] + [c for c in df.columns if c != "Parent Row"]
        df = clean_df(df[cols])
        if make_numbers:
            df = numbers_to_numeric(df)
        child_dfs[key] = df
    return main, child_dfs


def safe_sheet_name(name, taken):
    name = re.sub(r"[\[\]:*?/\\]", "-", str(name)).strip() or "Sheet"
    name = name[:31]
    base, n = name, 2
    while name.lower() in taken:
        suffix = f"_{n}"
        name = base[: 31 - len(suffix)] + suffix
        n += 1
    taken.add(name.lower())
    return name


def write_excel(path, main, children):
    if len(main) > MAX_ROWS:
        raise ValueError(f"Rows {len(main)} hain, Excel ek sheet me {MAX_ROWS} se zyada rows nahi rakh sakta.")
    from openpyxl.styles import Font

    taken = {"data"}
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        main.to_excel(w, sheet_name="Data", index=False)
        for key, df in children.items():
            df.to_excel(w, sheet_name=safe_sheet_name(key, taken), index=False)
        for ws in w.book.worksheets:
            for cell in ws[1]:
                cell.font = Font(bold=True)
            for col in ws.columns:
                width = max((len(str(c.value)) if c.value is not None else 0) for c in col[:200])
                ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 10), 60)
            ws.freeze_panes = "A2"


# ----------------------------------------------------------------------------
# Web routes
# ----------------------------------------------------------------------------
def session_payload(sid):
    session = SESSIONS.get(sid)
    if not session:
        raise ValueError("Session expired. Please upload the JSON file again.")
    return session


def selected_records(session, candidate_index, limit=None):
    candidates = session["candidates"]
    candidate = candidates[int(candidate_index)]
    records = get_records(session["data"], candidate)
    return records[:limit] if limit else records


@app.route("/")
def index():
    return render_template_string(PAGE)


@app.route("/upload", methods=["POST"])
def upload():
    uploaded = request.files.get("file")
    if not uploaded or not uploaded.filename:
        return jsonify(error="Please select a JSON file."), 400
    if not uploaded.filename.lower().endswith((".json", ".jsonl", ".ndjson", ".txt")):
        return jsonify(error="Only JSON, JSONL, NDJSON or TXT files are allowed."), 400

    suffix = os.path.splitext(uploaded.filename)[1].lower() or ".json"
    fd, path = tempfile.mkstemp(suffix=suffix)
    os.close(fd)
    try:
        uploaded.save(path)
        data = load_json(path)
        candidates = find_candidates(data)
    except Exception as error:
        try:
            os.unlink(path)
        except OSError:
            pass
        return jsonify(error=str(error)), 400
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass

    sid = uuid.uuid4().hex
    SESSIONS[sid] = {
        "data": data,
        "candidates": candidates,
        "filename": os.path.splitext(uploaded.filename)[0],
    }
    if len(SESSIONS) > 20:
        oldest = next(iter(SESSIONS))
        SESSIONS.pop(oldest, None)
    return jsonify(
        sid=sid,
        filename=uploaded.filename,
        candidates=[candidate["label"] for candidate in candidates],
        selected=default_candidate(candidates),
    )


@app.route("/preview", methods=["POST"])
def preview():
    try:
        body = request.get_json(force=True)
        session = session_payload(body["sid"])
        records = selected_records(session, body.get("candidate", 0), limit=30)
        main, children = build_tables(
            records,
            body.get("separator", "."),
            body.get("mode", "text"),
            bool(body.get("numbers")),
        )
        columns = list(main.columns)[:40]
        rows = []
        for _, row in main.iterrows():
            rows.append({column: "" if row[column] is None else str(row[column])[:120] for column in columns})
        return jsonify(
            columns=columns,
            rows=rows,
            row_count=len(main),
            child_sheets=list(children),
        )
    except Exception as error:
        return jsonify(error=str(error)), 400


@app.route("/export", methods=["POST"])
def export():
    try:
        body = request.get_json(force=True)
        session = session_payload(body["sid"])
        records = selected_records(session, body.get("candidate", 0))
        main, children = build_tables(
            records,
            body.get("separator", "."),
            body.get("mode", "text"),
            bool(body.get("numbers")),
        )
        output = io.BytesIO()
        write_excel(output, main, children)
        output.seek(0)
        filename = f"{session['filename']}.xlsx"
        return send_file(
            output,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=filename,
        )
    except Exception as error:
        return jsonify(error=str(error)), 400


PAGE = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>JSON to Excel Converter // Anaria Hub</title>
  <style>
    :root { --bg:#030705; --panel:#07130d; --line:#12402c; --green:#00ff9c; --green2:#00b36e; --text:#d6ffe9; --muted:#79a990; --danger:#ff5577; }
    * { box-sizing:border-box; }
    body { margin:0; min-height:100vh; background:var(--bg); color:var(--text); font-family:"Cascadia Mono",Consolas,"Courier New",monospace; }
    body:after { content:""; position:fixed; inset:0; pointer-events:none; background:repeating-linear-gradient(0deg,rgba(0,0,0,.16) 0 1px,transparent 1px 3px); }
    .shell { position:relative; z-index:1; max-width:980px; margin:0 auto; padding:42px 18px; }
    .header { border:1px solid var(--line); border-radius:14px; padding:24px; background:linear-gradient(135deg,rgba(0,255,156,.06),rgba(7,19,13,.96)); margin-bottom:18px; }
    h1 { margin:0 0 6px; color:var(--green); font-size:22px; }
    .sub { color:var(--muted); font-size:12px; }
    .grid { display:grid; grid-template-columns:1fr 1fr; gap:18px; }
    .card { border:1px solid var(--line); border-radius:14px; background:rgba(7,19,13,.96); padding:20px; }
    .card h2 { margin:0 0 14px; color:var(--green); font-size:13px; text-transform:uppercase; letter-spacing:1.4px; }
    label { display:block; color:var(--muted); font-size:11px; margin:12px 0 6px; text-transform:uppercase; }
    input, select { width:100%; border:1px solid var(--line); background:#020806; color:var(--text); border-radius:8px; padding:11px 12px; outline:none; font:13px inherit; }
    input:focus, select:focus { border-color:var(--green2); box-shadow:0 0 0 3px rgba(0,255,156,.07); }
    input[type=file] { padding:8px; }
    .radio, .check { display:flex; align-items:center; gap:8px; color:var(--text); font-size:12px; margin:8px 0; text-transform:none; }
    .radio input, .check input { width:15px; height:15px; accent-color:var(--green); }
    .actions { display:flex; gap:10px; margin-top:16px; }
    button { border:0; border-radius:8px; padding:11px 16px; font:700 12px inherit; cursor:pointer; }
    .primary { background:var(--green); color:#00150d; }
    .secondary { background:transparent; color:var(--green); border:1px solid var(--green2); }
    button:disabled { opacity:.55; cursor:not-allowed; }
    #status { min-height:20px; margin-top:12px; color:var(--muted); font-size:12px; white-space:pre-wrap; }
    #status.error { color:var(--danger); }
    .table-wrap { margin-top:18px; overflow:auto; border:1px solid var(--line); border-radius:10px; }
    table { width:100%; border-collapse:collapse; font-size:12px; }
    th, td { padding:9px 10px; text-align:left; border-bottom:1px solid rgba(18,64,44,.7); white-space:nowrap; }
    th { color:var(--green); background:#09170f; position:sticky; top:0; }
    @media(max-width:760px) { .grid { grid-template-columns:1fr; } }
  </style>
</head>
<body>
  <main class="shell">
    <header class="header">
      <h1>▸ JSON to Excel Converter</h1>
      <div class="sub">Flatten nested JSON and export structured Excel sheets</div>
    </header>
    <div class="grid">
      <section class="card">
        <h2>01 / JSON File</h2>
        <label for="file">Select file</label>
        <input id="file" type="file" accept=".json,.jsonl,.ndjson,.txt,application/json">
        <button class="secondary" id="uploadBtn" type="button" style="width:100%;margin-top:10px">Upload & Detect Records</button>
        <label for="candidate">Records source</label>
        <select id="candidate" disabled></select>
        <div id="status"></div>
      </section>
      <section class="card">
        <h2>02 / Conversion Options</h2>
        <label for="separator">Nested key separator</label>
        <select id="separator"><option value=".">Dot (.): address.city</option><option value=" > ">Arrow ( > )</option><option value="_">Underscore (_)</option><option value=" / ">Slash ( / )</option></select>
        <label>Nested object list</label>
        <label class="radio"><input type="radio" name="mode" value="text" checked> Readable text in one cell</label>
        <label class="radio"><input type="radio" name="mode" value="expand"> Expand into separate columns</label>
        <label class="radio"><input type="radio" name="mode" value="sheet"> Create separate linked sheets</label>
        <label class="check"><input id="numbers" type="checkbox"> Convert pure numbers to Excel numbers</label>
        <div class="actions">
          <button class="secondary" id="previewBtn" type="button" disabled>Preview</button>
          <button class="primary" id="exportBtn" type="button" disabled>Export Excel</button>
        </div>
      </section>
    </div>
    <div class="table-wrap" id="previewWrap" style="display:none">
      <table><thead id="previewHead"></thead><tbody id="previewBody"></tbody></table>
    </div>
  </main>
  <script>
    let sid = null;
    function setStatus(text, error=false) {
      const status = document.getElementById("status");
      status.textContent = text;
      status.className = error ? "error" : "";
    }
    function options() {
      return {
        sid,
        candidate: document.getElementById("candidate").value,
        separator: document.getElementById("separator").value,
        mode: document.querySelector('input[name="mode"]:checked').value,
        numbers: document.getElementById("numbers").checked
      };
    }
    function escapeHtml(value) {
      return String(value).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
    }

    document.getElementById("uploadBtn").addEventListener("click", async () => {
      const file = document.getElementById("file").files[0];
      if (!file) return setStatus("Please select a JSON file.", true);
      setStatus("Uploading and detecting records...");
      const form = new FormData();
      form.append("file", file);
      try {
        const response = await fetch("/upload", {method:"POST", body:form});
        const data = await response.json();
        if (!response.ok) throw new Error(data.error || "Upload failed");
        sid = data.sid;
        const candidate = document.getElementById("candidate");
        candidate.innerHTML = data.candidates.map((label, index) => `<option value="${index}">${escapeHtml(label)}</option>`).join("");
        candidate.value = String(data.selected);
        candidate.disabled = false;
        document.getElementById("previewBtn").disabled = false;
        document.getElementById("exportBtn").disabled = false;
        setStatus(`Loaded ${escapeHtml(data.filename)}. ${data.candidates.length} record source(s) detected.`);
      } catch (error) { setStatus(error.message, true); }
    });

    document.getElementById("previewBtn").addEventListener("click", async () => {
      setStatus("Building preview...");
      try {
        const response = await fetch("/preview", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify(options())});
        const data = await response.json();
        if (!response.ok) throw new Error(data.error || "Preview failed");
        document.getElementById("previewHead").innerHTML = "<tr>" + data.columns.map(column => `<th>${escapeHtml(column)}</th>`).join("") + "</tr>";
        document.getElementById("previewBody").innerHTML = data.rows.map(row => "<tr>" + data.columns.map(column => `<td>${escapeHtml(row[column])}</td>`).join("") + "</tr>").join("");
        document.getElementById("previewWrap").style.display = "block";
        setStatus(`Preview: ${data.row_count} rows, ${data.columns.length} columns${data.child_sheets.length ? "; child sheets: " + data.child_sheets.join(", ") : ""}.`);
      } catch (error) { setStatus(error.message, true); }
    });

    document.getElementById("exportBtn").addEventListener("click", async () => {
      setStatus("Preparing Excel file...");
      try {
        const response = await fetch("/export", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify(options())});
        if (!response.ok) {
          const data = await response.json();
          throw new Error(data.error || "Export failed");
        }
        const blob = await response.blob();
        const disposition = response.headers.get("Content-Disposition") || "";
        const match = disposition.match(/filename=\"?([^\";]+)/);
        const link = document.createElement("a");
        link.href = URL.createObjectURL(blob);
        link.download = match ? match[1] : "converted.json.xlsx";
        document.body.appendChild(link); link.click(); link.remove();
        setStatus("Excel download ready.");
      } catch (error) { setStatus(error.message, true); }
    });
  </script>
</body>
</html>"""


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5110, debug=False)