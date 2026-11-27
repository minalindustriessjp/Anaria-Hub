"""Compare SKU columns across two Excel or CSV files and export the results."""
import io
import json
import re
import threading
import time
import uuid
from collections import defaultdict

import pandas as pd
from flask import Flask, jsonify, render_template_string, request, send_file

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024
ALLOWED_EXTENSIONS = (".csv", ".txt", ".xlsx", ".xlsm", ".xls")
MAX_SESSION_AGE = 6 * 60 * 60
SESSIONS = {}
SESSIONS_LOCK = threading.Lock()


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------
def normalize(value):
    """Uppercase + sirf letters/digits rakho (space, -, _, / , . sab hata do)."""
    return re.sub(r"[^A-Z0-9]", "", str(value).upper())


def read_csv_any(content, **kw):
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
        try:
            return pd.read_csv(
                io.BytesIO(content), dtype=str, keep_default_na=False, encoding=enc, **kw
            )
        except UnicodeDecodeError:
            continue
    raise ValueError("CSV encoding read nahi ho payi")


def list_sheets_and_columns(filename, content):
    """Return {sheet_name: [columns]} ; CSV ke liye sheet name 'CSV'."""
    if filename.lower().endswith((".csv", ".txt")):
        df = read_csv_any(content, nrows=0)
        return {"CSV": [str(c) for c in df.columns]}
    with pd.ExcelFile(io.BytesIO(content)) as xl:
        return {
            sheet: [
                str(column)
                for column in pd.read_excel(xl, sheet_name=sheet, nrows=0, dtype=str).columns
            ]
            for sheet in xl.sheet_names
        }


def load_records(content, filename, selections, tag):
    """selections = [(sheet, column)] -> list of record dicts."""
    records = []
    is_csv = filename.lower().endswith((".csv", ".txt"))
    for sheet, col in selections:
        if is_csv:
            df = read_csv_any(content)
        else:
            df = pd.read_excel(
                io.BytesIO(content), sheet_name=sheet, dtype=str, keep_default_na=False
            )
        df.columns = [str(c) for c in df.columns]
        for i, row in enumerate(df.to_dict("records")):
            sku = str(row.get(col, "")).strip()
            if not sku:
                continue
            records.append(
                {
                    "sheet": sheet,
                    "row_no": i + 2,  # Excel row number (header = row 1)
                    "col": col,
                    "sku": sku,
                    "up": sku.upper(),
                    "norm": normalize(sku),
                    "data": {f"{tag} | {k}": v for k, v in row.items()},
                }
            )
    return records


def partial_check(short, long_, min_len):
    """short, long_ normalized strings. Prefix/suffix match ho to basis text, warna None."""
    if len(short) < min_len or len(short) >= len(long_):
        return None
    if not any(ch.isdigit() for ch in short):
        return None  # sirf letters wale chhote codes se galat match na ho
    if long_.startswith(short):
        extra = long_[len(short):]
        if short[-1].isdigit() and extra[0].isdigit():
            return None  # R456 vs R4565 jaisa galat match reject
        return "prefix", extra
    if long_.endswith(short):
        extra = long_[: -len(short)]
        if short[0].isdigit() and extra[-1].isdigit():
            return None
        return "suffix", extra
    return None


# ----------------------------------------------------------------------------
# Matching engine
# ----------------------------------------------------------------------------
def run_matching(recs1, recs2, use_norm=True, use_partial=True, min_len=4, progress=None):
    exact2 = defaultdict(list)
    norm2 = defaultdict(list)
    for j, r in enumerate(recs2):
        exact2[r["up"]].append(j)
        norm2[r["norm"]].append(j)

    # partial index: har File2 norm ke saare prefixes/suffixes
    affix2 = defaultdict(set)
    if use_partial:
        for n in norm2:
            for L in range(min_len, len(n)):
                affix2[n[:L]].add(n)
                affix2[n[-L:]].add(n)

    matches = []  # (i, j, type, basis)
    matched1, matched2 = set(), set()
    total = len(recs1)

    for i, a in enumerate(recs1):
        if progress and i % 500 == 0:
            progress(i, total)
        found = []

        # 1) Exact (case-insensitive)
        for j in exact2.get(a["up"], []):
            found.append((j, "Exact", f"SKU bilkul same hai: '{a['sku']}'"))

        # 2) Normalized (space / - / _ / case ignore)
        if not found and use_norm and a["norm"]:
            for j in norm2.get(a["norm"], []):
                found.append(
                    (j, "Normalized",
                     f"Case/space/symbol hatane ke baad same: '{a['sku']}' ~ '{recs2[j]['sku']}' -> '{a['norm']}'")
                )

        # 3) Partial prefix/suffix (CMR4565 ~ R4565)
        if not found and use_partial and a["norm"]:
            an = a["norm"]
            cand_norms = set()
            # File1 SKU, File2 SKU ka chhota hissa (prefix/suffix)
            for nb in affix2.get(an, ()):
                cand_norms.add(nb)
            # File2 SKU, File1 SKU ka chhota hissa
            for L in range(min_len, len(an)):
                for sub in (an[:L], an[-L:]):
                    if sub in norm2:
                        cand_norms.add(sub)
            for nb in cand_norms:
                if nb == an:
                    continue
                short, long_ = (an, nb) if len(an) < len(nb) else (nb, an)
                res = partial_check(short, long_, min_len)
                if not res:
                    continue
                kind, extra = res
                who_short = "File1" if short == an else "File2"
                who_long = "File2" if short == an else "File1"
                for j in norm2[nb]:
                    sku1, sku2 = a["sku"], recs2[j]["sku"]
                    short_sku = sku1 if who_short == "File1" else sku2
                    long_sku = sku2 if who_short == "File1" else sku1
                    found.append(
                        (j, "Partial",
                         f"{who_short} ka '{short_sku}' ({short}), {who_long} ke '{long_sku}' ({long_}) ka "
                         f"{kind} hai; extra hissa = '{extra}'")
                    )

        for j, mtype, basis in found:
            matches.append((i, j, mtype, basis))
            matched1.add(i)
            matched2.add(j)

    if progress:
        progress(total, total)
    return matches, matched1, matched2


def build_output(recs1, recs2, matches, matched1, matched2, info1, info2):
    rows = []
    for i, j, mtype, basis in matches:
        a, b = recs1[i], recs2[j]
        row = {
            "Match Type": mtype,
            "Match Basis (kis base pe match hua)": basis,
            "File1 Sheet": a["sheet"],
            "File1 Row": a["row_no"],
            "File1 SKU": a["sku"],
            "File2 Sheet": b["sheet"],
            "File2 Row": b["row_no"],
            "File2 SKU": b["sku"],
        }
        row.update(a["data"])
        row.update(b["data"])
        rows.append(row)
    df_match = pd.DataFrame(rows)

    def not_found(recs, matched, tag):
        out = []
        for k, r in enumerate(recs):
            if k in matched:
                continue
            row = {f"{tag} Sheet": r["sheet"], f"{tag} Row": r["row_no"], f"{tag} SKU": r["sku"]}
            row.update(r["data"])
            out.append(row)
        return pd.DataFrame(out)

    df_nf1 = not_found(recs1, matched1, "File1")
    df_nf2 = not_found(recs2, matched2, "File2")

    counts = df_match["Match Type"].value_counts().to_dict() if len(df_match) else {}
    summary = pd.DataFrame(
        {
            "Item": [
                "File1 scanned", "File2 scanned",
                "File1 total SKU rows", "File2 total SKU rows",
                "File1 rows matched", "File2 rows matched",
                "File1 NOT found in File2", "File2 NOT found in File1",
                "Match pairs - Exact", "Match pairs - Normalized", "Match pairs - Partial",
            ],
            "Value": [
                info1, info2,
                len(recs1), len(recs2),
                len(matched1), len(matched2),
                len(recs1) - len(matched1), len(recs2) - len(matched2),
                counts.get("Exact", 0), counts.get("Normalized", 0), counts.get("Partial", 0),
            ],
        }
    )

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as w:
        summary.to_excel(w, sheet_name="Summary", index=False)
        (df_match if len(df_match) else pd.DataFrame({"Info": ["Koi match nahi mila"]})).to_excel(
            w, sheet_name="Matched", index=False)
        (df_nf1 if len(df_nf1) else pd.DataFrame({"Info": ["Sab match ho gaye"]})).to_excel(
            w, sheet_name="Not Found in File1", index=False)
        (df_nf2 if len(df_nf2) else pd.DataFrame({"Info": ["Sab match ho gaye"]})).to_excel(
            w, sheet_name="Not Found in File2", index=False)
        for ws in w.book.worksheets:
            for col in ws.columns:
                width = max((len(str(c.value)) if c.value is not None else 0) for c in col[:200])
                ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 10), 60)
            ws.freeze_panes = "A2"

    return output.getvalue(), len(df_match), len(df_nf1), len(df_nf2)


def cleanup_sessions():
    cutoff = time.time() - MAX_SESSION_AGE
    with SESSIONS_LOCK:
        expired = [sid for sid, state in SESSIONS.items() if state["created_at"] < cutoff]
        for sid in expired:
            del SESSIONS[sid]


def get_uploaded_file(field):
    uploaded = request.files.get(field)
    if uploaded is None or not uploaded.filename:
        raise ValueError(f"Please choose {field.replace('_', ' ')}.")
    filename = uploaded.filename
    if not filename.lower().endswith(ALLOWED_EXTENSIONS):
        raise ValueError("Supported formats: XLS, XLSX, XLSM, CSV, and TXT.")
    content = uploaded.read()
    if not content:
        raise ValueError(f"{filename} is empty.")
    return filename, content


def inspect_uploaded_file(filename, content):
    sheets = list_sheets_and_columns(filename, content)
    if not any(columns for columns in sheets.values()):
        raise ValueError(f"{filename} does not contain any column headers.")
    return {
        "filename": filename,
        "sheets": [{"name": sheet, "columns": columns} for sheet, columns in sheets.items()],
    }


def parse_selections(value, available):
    try:
        selections = json.loads(value)
    except (TypeError, json.JSONDecodeError) as error:
        raise ValueError("Please select at least one sheet and SKU column.") from error
    if not isinstance(selections, list):
        raise ValueError("Invalid sheet and column selection.")

    valid = []
    seen = set()
    for selection in selections:
        if not isinstance(selection, dict):
            raise ValueError("Invalid sheet and column selection.")
        sheet, column = selection.get("sheet"), selection.get("column")
        if not isinstance(sheet, str) or not isinstance(column, str):
            raise ValueError("Invalid sheet and column selection.")
        if sheet not in available or column not in available[sheet]:
            raise ValueError("A selected sheet or column is no longer available.")
        if (sheet, column) not in seen:
            valid.append((sheet, column))
            seen.add((sheet, column))
    if not valid:
        raise ValueError("Select at least one sheet with a column in each file.")
    return valid


@app.get("/")
def index():
    return render_template_string(PAGE)


@app.post("/inspect")
def inspect():
    try:
        source_name, source_content = get_uploaded_file("source")
        target_name, target_content = get_uploaded_file("target")
        cleanup_sessions()
        source = inspect_uploaded_file(source_name, source_content)
        target = inspect_uploaded_file(target_name, target_content)
    except ValueError as error:
        return jsonify(error=str(error)), 400
    except Exception as error:
        app.logger.exception("Could not inspect uploaded spreadsheets")
        return jsonify(error=f"Could not read the uploaded files: {error}"), 400

    sid = str(uuid.uuid4())
    with SESSIONS_LOCK:
        SESSIONS[sid] = {
            "created_at": time.time(),
            "source_name": source_name,
            "source_content": source_content,
            "source_sheets": {sheet["name"]: sheet["columns"] for sheet in source["sheets"]},
            "target_name": target_name,
            "target_content": target_content,
            "target_sheets": {sheet["name"]: sheet["columns"] for sheet in target["sheets"]},
        }
    return jsonify(sid=sid, source=source, target=target)


@app.post("/match")
def match():
    sid = request.form.get("sid", "")
    try:
        uuid.UUID(sid)
    except (ValueError, TypeError, AttributeError):
        return jsonify(error="Please upload and inspect both files again."), 400
    with SESSIONS_LOCK:
        session = SESSIONS.get(sid)
    if session is None:
        return jsonify(error="This upload session has expired. Please upload the files again."), 400
    if time.time() - session["created_at"] > MAX_SESSION_AGE:
        with SESSIONS_LOCK:
            SESSIONS.pop(sid, None)
        return jsonify(error="This upload session has expired. Please upload the files again."), 400

    try:
        source_selections = parse_selections(
            request.form.get("source_selections"), session["source_sheets"]
        )
        target_selections = parse_selections(
            request.form.get("target_selections"), session["target_sheets"]
        )
        options = json.loads(request.form.get("options", "{}"))
        if not isinstance(options, dict):
            raise ValueError("Invalid matching options.")
        use_norm = options.get("use_norm", True)
        use_partial = options.get("use_partial", True)
        if not isinstance(use_norm, bool) or not isinstance(use_partial, bool):
            raise ValueError("Invalid matching options.")
        min_len = int(options.get("min_len", 4))
        if min_len < 2 or min_len > 15:
            raise ValueError("Minimum partial-match length must be between 2 and 15.")

        source_records = load_records(
            session["source_content"], session["source_name"], source_selections, "F1"
        )
        target_records = load_records(
            session["target_content"], session["target_name"], target_selections, "F2"
        )
        matches, matched_source, matched_target = run_matching(
            source_records, target_records, use_norm, use_partial, min_len
        )
        info1 = ", ".join(f"{sheet} [{column}]" for sheet, column in source_selections)
        info2 = ", ".join(f"{sheet} [{column}]" for sheet, column in target_selections)
        output, pair_count, source_missing, target_missing = build_output(
            source_records,
            target_records,
            matches,
            matched_source,
            matched_target,
            info1,
            info2,
        )
    except (ValueError, TypeError, KeyError, json.JSONDecodeError) as error:
        return jsonify(error=str(error)), 400
    except Exception as error:
        app.logger.exception("Could not match uploaded spreadsheets")
        return jsonify(error=f"Could not process the uploaded files: {error}"), 400

    response = send_file(
        io.BytesIO(output),
        as_attachment=True,
        download_name="excel_match_result.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response.headers["X-Match-Pairs"] = str(pair_count)
    response.headers["X-Source-Not-Found"] = str(source_missing)
    response.headers["X-Target-Not-Found"] = str(target_missing)
    return response


PAGE = r"""
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Excel Matcher // Anaria Hub</title>
<style>
  :root{--bg:#030705;--card:#07120d;--ink:#d6ffe9;--muted:#4c7a66;--brand:#00ff9c;--brand2:#00b36e;--bad:#ff4d6d;--line:#12402c}
  *{box-sizing:border-box}
  html,body{margin:0;min-height:100%;background:var(--bg);color:var(--ink)}
  body{font:14px/1.6 "Cascadia Mono",Consolas,"Courier New",monospace;overflow-x:hidden}
  body::after{content:"";position:fixed;inset:0;z-index:5;pointer-events:none;background:repeating-linear-gradient(0deg,rgba(0,0,0,.16) 0 1px,transparent 1px 3px)}
  header,main{position:relative;z-index:1;max-width:1120px;margin:0 auto}
  header{padding:30px 20px 10px;color:var(--brand)}
  header h1{margin:0;font-size:clamp(26px,5vw,40px);letter-spacing:.04em;text-shadow:0 0 16px rgba(0,255,156,.45)}
  header p{margin:5px 0 0;color:var(--muted)}
  header p::before{content:"> ";color:var(--brand)}
  main{padding:10px 20px 48px}
  .card{background:rgba(7,18,13,.94);border:1px solid var(--line);padding:20px;margin-bottom:16px}
  .card:hover{border-color:var(--brand2)}
  .card h2{margin:0 0 14px;font-size:16px;color:var(--brand)}
  .step{display:inline-block;width:24px;height:24px;margin-right:8px;border:1px solid var(--brand2);border-radius:50%;color:var(--brand);text-align:center;line-height:22px}
  .grid{display:grid;grid-template-columns:1fr 1fr;gap:16px}
  label{display:block;margin:10px 0 4px;color:var(--muted);font-size:13px}
  input[type=file],select,input[type=number]{width:100%;padding:9px;border:1px solid var(--line);font:inherit;color:var(--brand);background:#04100a}
  input:focus,select:focus,button:focus-visible{outline:2px solid var(--brand);outline-offset:2px}
  input[type=checkbox]{accent-color:var(--brand)}
  button{padding:10px 16px;border:1px solid var(--brand2);background:transparent;color:var(--brand);font:inherit;cursor:pointer;transition:.15s}
  button:hover:not(:disabled){background:var(--brand);color:#031008;box-shadow:0 0 14px rgba(0,255,156,.35)}
  button:disabled{opacity:.5;cursor:not-allowed}
  .sheet-list{max-height:300px;overflow:auto;border:1px solid var(--line);padding:8px;margin-top:8px}
  .sheet-row{display:grid;grid-template-columns:26px minmax(100px,1fr) minmax(140px,1.3fr);gap:10px;align-items:center;padding:7px;border-bottom:1px solid rgba(18,64,44,.6)}
  .sheet-row:last-child{border-bottom:0}
  .sheet-row label{margin:0;color:var(--ink);overflow-wrap:anywhere}
  .sheet-row select{padding:6px}
  .options{display:flex;flex-wrap:wrap;gap:14px 28px;align-items:center}
  .options label{display:flex;gap:8px;align-items:center;margin:0;color:var(--ink)}
  .min-option{display:flex;gap:8px;align-items:center;color:var(--muted)}
  .min-option input{width:72px}
  .msg{display:none;margin-top:12px;padding:10px 12px;border:1px solid var(--line);font-size:13px}
  .msg.err{display:block;border-color:var(--bad);color:var(--bad);background:rgba(255,77,109,.08)}
  .msg.ok{display:block;border-color:var(--brand2);color:var(--brand);background:rgba(0,255,156,.06)}
  .hidden{display:none!important}
  .actions{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
  .meta,.hint{color:var(--muted);font-size:12px}
  .hint{margin:6px 0}
  @media(max-width:680px){.grid{grid-template-columns:1fr}.sheet-row{grid-template-columns:24px minmax(70px,1fr) minmax(120px,1.2fr)}main{padding:0 12px 32px}header{padding:24px 12px 10px}.card{padding:16px}}
  @media(prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}
</style>
</head>
<body>
<header><h1>EXCEL//MATCHER</h1><p>Compare SKU columns across Excel and CSV files, then export a match report.</p></header>
<main>
  <section class="card">
    <h2><span class="step">1</span>Upload files</h2>
    <div class="grid">
      <div><label for="sourceFile">File 1</label><input id="sourceFile" type="file" accept=".xlsx,.xlsm,.xls,.csv,.txt"></div>
      <div><label for="targetFile">File 2</label><input id="targetFile" type="file" accept=".xlsx,.xlsm,.xls,.csv,.txt"></div>
    </div>
    <p class="hint">Supported: XLS, XLSX, XLSM, CSV, TXT. Maximum combined upload: 100 MB.</p>
    <div class="actions"><button id="inspectBtn" type="button">Inspect files</button><span class="meta">Choose a sheet and SKU column after inspection.</span></div>
    <div id="uploadMessage" class="msg" role="status" aria-live="polite"></div>
  </section>

  <section id="selectionSection" class="hidden">
    <div class="card">
      <h2><span class="step">2</span>Choose sheets and SKU columns</h2>
      <div class="grid">
        <div><div id="sourceTitle" class="meta"></div><div id="sourceSheets" class="sheet-list"></div></div>
        <div><div id="targetTitle" class="meta"></div><div id="targetSheets" class="sheet-list"></div></div>
      </div>
    </div>
    <div class="card">
      <h2><span class="step">3</span>Matching options</h2>
      <div class="options">
        <label><input id="useNorm" type="checkbox" checked> Ignore case, spaces and symbols (AB-12 = AB12)</label>
        <label><input id="usePartial" type="checkbox" checked> Allow prefix/suffix partial matches (CMR4565 ~ R4565)</label>
        <label class="min-option" for="minLength">Minimum partial SKU length
          <input id="minLength" type="number" min="2" max="15" value="4">
        </label>
      </div>
      <p class="hint">Exact matches are always checked first. Partial matches require a number to reduce accidental matches.</p>
      <div class="actions"><button id="matchBtn" type="button">Match and download Excel</button></div>
      <div id="matchMessage" class="msg" role="status" aria-live="polite"></div>
    </div>
  </section>
</main>
<script>
const $ = id => document.getElementById(id);
let sessionId = null;

function showMessage(element, text, isError=false) {
  element.textContent = text;
  element.className = `msg ${isError ? 'err' : 'ok'}`;
}

function renderFile(file, prefix) {
  $(`${prefix}Title`).textContent = file.filename;
  const list = $(`${prefix}Sheets`);
  list.replaceChildren();
  file.sheets.forEach(sheet => {
    const row = document.createElement('div');
    row.className = 'sheet-row';
    const check = document.createElement('input');
    check.type = 'checkbox';
    check.checked = true;
    check.setAttribute('aria-label', `Scan ${sheet.name}`);
    const name = document.createElement('label');
    name.textContent = sheet.name;
    const column = document.createElement('select');
    column.setAttribute('aria-label', `SKU column in ${sheet.name}`);
    sheet.columns.forEach(value => {
      const option = document.createElement('option');
      option.value = value;
      option.textContent = value;
      column.appendChild(option);
    });
    const guessed = sheet.columns.find(value => value.toLowerCase().includes('sku'));
    if (guessed) column.value = guessed;
    row.append(check, name, column);
    list.appendChild(row);
  });
}

function selections(prefix) {
  return [...$(`${prefix}Sheets`).querySelectorAll('.sheet-row')]
    .filter(row => row.querySelector('input').checked)
    .map(row => ({
      sheet: row.querySelector('label').textContent,
      column: row.querySelector('select').value
    }));
}

async function errorMessage(response) {
  const body = await response.json().catch(() => ({}));
  return body.error || `Request failed (${response.status}).`;
}

async function inspectFiles() {
  const source = $('sourceFile').files[0];
  const target = $('targetFile').files[0];
  if (!source || !target) {
    showMessage($('uploadMessage'), 'Please choose both files first.', true);
    return;
  }
  const form = new FormData();
  form.append('source', source);
  form.append('target', target);
  $('inspectBtn').disabled = true;
  $('inspectBtn').textContent = 'Inspecting...';
  $('uploadMessage').className = 'msg';
  $('selectionSection').classList.add('hidden');
  try {
    const response = await fetch('/inspect', {method: 'POST', body: form});
    if (!response.ok) throw new Error(await errorMessage(response));
    const data = await response.json();
    sessionId = data.sid;
    renderFile(data.source, 'source');
    renderFile(data.target, 'target');
    $('selectionSection').classList.remove('hidden');
    showMessage($('uploadMessage'), 'Both files are ready. Choose the sheets and columns to scan.');
  } catch (error) {
    showMessage($('uploadMessage'), error.message, true);
  } finally {
    $('inspectBtn').disabled = false;
    $('inspectBtn').textContent = 'Inspect files';
  }
}

async function matchFiles() {
  const sourceSelections = selections('source');
  const targetSelections = selections('target');
  if (!sourceSelections.length || !targetSelections.length) {
    showMessage($('matchMessage'), 'Select at least one sheet for each file.', true);
    return;
  }
  const minLength = Number($('minLength').value);
  if (!Number.isInteger(minLength) || minLength < 2 || minLength > 15) {
    showMessage($('matchMessage'), 'Minimum partial SKU length must be between 2 and 15.', true);
    return;
  }

  const form = new FormData();
  form.append('sid', sessionId);
  form.append('source_selections', JSON.stringify(sourceSelections));
  form.append('target_selections', JSON.stringify(targetSelections));
  form.append('options', JSON.stringify({
    use_norm: $('useNorm').checked,
    use_partial: $('usePartial').checked,
    min_len: minLength
  }));
  $('matchBtn').disabled = true;
  $('matchBtn').textContent = 'Matching...';
  $('matchMessage').className = 'msg';
  try {
    const response = await fetch('/match', {method: 'POST', body: form});
    if (!response.ok) throw new Error(await errorMessage(response));
    const blob = await response.blob();
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = 'excel_match_result.xlsx';
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    showMessage(
      $('matchMessage'),
      `Done. Match pairs: ${response.headers.get('X-Match-Pairs') || 0} | ` +
      `File 1 not found: ${response.headers.get('X-Source-Not-Found') || 0} | ` +
      `File 2 not found: ${response.headers.get('X-Target-Not-Found') || 0}. Download started.`
    );
  } catch (error) {
    showMessage($('matchMessage'), error.message, true);
  } finally {
    $('matchBtn').disabled = false;
    $('matchBtn').textContent = 'Match and download Excel';
  }
}

$('inspectBtn').addEventListener('click', inspectFiles);
$('matchBtn').addEventListener('click', matchFiles);
['sourceFile', 'targetFile'].forEach(id => $(id).addEventListener('change', () => {
  sessionId = null;
  $('selectionSection').classList.add('hidden');
  $('uploadMessage').className = 'msg';
  $('matchMessage').className = 'msg';
}));
</script>
</body>
</html>
"""
