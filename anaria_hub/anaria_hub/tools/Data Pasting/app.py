"""
Excel Column Mapper - Web Tool
------------------------------
Copies data (and floating images) from selected columns of Excel 1 (Source) into
selected columns of Excel 2 (Target) and lets you download the updated Excel 2.

Run:
    pip install flask openpyxl
    python app.py
Then open in browser:  http://127.0.0.1:5108
"""
import io
import os
import shutil
import tempfile
import uuid
from datetime import datetime

from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from flask import Flask, jsonify, render_template_string, request, send_file
from openpyxl import load_workbook

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB

WORK_DIR = os.path.join(tempfile.gettempdir(), "excel_mapper_sessions")
os.makedirs(WORK_DIR, exist_ok=True)
ALLOWED = (".xlsx", ".xlsm")


# ----------------------------------------------------------------- helpers
def session_dir(sid):
    # allow only a UUID (prevents path traversal)
    try:
        uuid.UUID(sid)
    except (ValueError, TypeError):
        raise ValueError("Invalid session")
    return os.path.join(WORK_DIR, sid)


def read_headers(ws, header_row):
    """Returns {column_index: header_name} from the header row."""
    headers = {}
    for cell in ws[header_row]:
        if cell.value is not None and str(cell.value).strip() != "":
            headers[cell.column] = str(cell.value).strip()
    return headers


def last_data_row(ws, header_row, cols):
    """Last row that actually contains data in the given columns."""
    last = header_row
    for r in range(ws.max_row, header_row, -1):
        if any(ws.cell(row=r, column=c).value not in (None, "") for c in cols):
            last = r
            break
    return last


def load_ws(path, sheet, keep_vba=False, data_only=False):
    wb = load_workbook(path, data_only=data_only, keep_vba=keep_vba)
    ws = wb[sheet] if sheet in wb.sheetnames else wb.worksheets[0]
    return wb, ws


def image_cell(img):
    """(row, col), 1-based, of the cell the image is anchored to; None if unknown."""
    a = getattr(img, "anchor", None)
    m = getattr(a, "_from", None)
    if m is None:  # AbsoluteAnchor / string anchor
        return None
    return m.row + 1, m.col + 1


def cleanup_old_sessions(max_age_hours=6):
    now = datetime.now().timestamp()
    for name in os.listdir(WORK_DIR):
        p = os.path.join(WORK_DIR, name)
        try:
            if now - os.path.getmtime(p) > max_age_hours * 3600:
                shutil.rmtree(p, ignore_errors=True)
        except OSError:
            pass


# ------------------------------------------------------------------ routes
@app.route("/")
def index():
    return render_template_string(PAGE)


@app.route("/upload", methods=["POST"])
def upload():
    """Saves both files and returns their sheet names."""
    cleanup_old_sessions()
    src, tgt = request.files.get("source"), request.files.get("target")
    if not src or not tgt or not src.filename or not tgt.filename:
        return jsonify(error="Please upload both Excel files."), 400
    for f in (src, tgt):
        if not f.filename.lower().endswith(ALLOWED):
            return jsonify(error="Only .xlsx / .xlsm files are allowed."), 400

    sid = str(uuid.uuid4())
    d = session_dir(sid)
    os.makedirs(d)
    src_ext = os.path.splitext(src.filename)[1].lower()
    tgt_ext = os.path.splitext(tgt.filename)[1].lower()
    src_path = os.path.join(d, "source" + src_ext)
    tgt_path = os.path.join(d, "target" + tgt_ext)
    src.save(src_path)
    tgt.save(tgt_path)

    try:
        wb1 = load_workbook(src_path, read_only=True)
        wb2 = load_workbook(tgt_path, read_only=True)
        out = dict(
            sid=sid,
            source_name=src.filename,
            target_name=tgt.filename,
            source_sheets=wb1.sheetnames,
            target_sheets=wb2.sheetnames,
        )
        wb1.close()
        wb2.close()
    except Exception as e:  # corrupt / password protected etc.
        shutil.rmtree(d, ignore_errors=True)
        return jsonify(error=f"Could not read the file: {e}"), 400
    return jsonify(out)


@app.route("/columns", methods=["POST"])
def columns():
    """Returns columns for the selected sheet and header row."""
    j = request.get_json(force=True)
    try:
        d = session_dir(j["sid"])
        src_path = next(os.path.join(d, f) for f in os.listdir(d) if f.startswith("source"))
        tgt_path = next(os.path.join(d, f) for f in os.listdir(d) if f.startswith("target"))
        sh, th = int(j.get("source_header", 1)), int(j.get("target_header", 1))
        _, ws1 = load_ws(src_path, j["source_sheet"], data_only=True)
        _, ws2 = load_ws(tgt_path, j["target_sheet"], keep_vba=tgt_path.endswith(".xlsm"))
        h1, h2 = read_headers(ws1, sh), read_headers(ws2, th)
        rows = max(ws1.max_row - sh, 0)
    except Exception as e:
        return jsonify(error=str(e)), 400
    return jsonify(
        source_columns=[{"index": k, "name": v} for k, v in h1.items()],
        target_columns=[{"index": k, "name": v} for k, v in h2.items()],
        source_rows=rows,
    )


@app.route("/generate", methods=["POST"])
def generate():
    """Copies data per the mapping and returns the updated Excel 2."""
    j = request.get_json(force=True)
    try:
        d = session_dir(j["sid"])
        src_path = next(os.path.join(d, f) for f in os.listdir(d) if f.startswith("source"))
        tgt_path = next(os.path.join(d, f) for f in os.listdir(d) if f.startswith("target"))
        sh, th = int(j.get("source_header", 1)), int(j.get("target_header", 1))
        mode = j.get("mode", "append")  # append | overwrite
        # mapping: {source_col_index: target_col_index}
        mapping = {int(k): int(v) for k, v in j["mapping"].items() if v not in ("", None)}
        if not mapping:
            return jsonify(error="Please map at least one column."), 400
        if len(set(mapping.values())) != len(mapping):
            return jsonify(error="Two source columns cannot be mapped to the same target column."), 400

        is_vba = tgt_path.endswith(".xlsm")
        _, ws1 = load_ws(src_path, j["source_sheet"], data_only=True)
        wb2, ws2 = load_ws(tgt_path, j["target_sheet"], keep_vba=is_vba)

        # Source images: {source_row: [(source_col, image), ...]} (mapped columns only)
        img_by_row, skipped_imgs = {}, 0
        for img in getattr(ws1, "_images", []):
            pos = image_cell(img)
            if pos is None:
                skipped_imgs += 1
                continue
            r, c = pos
            if r > sh and c in mapping:
                img_by_row.setdefault(r, []).append((c, img))

        # Source data rows (fully empty rows are skipped, rows with an image are kept)
        data_rows = []  # (source_row, values)
        for r in range(sh + 1, max(ws1.max_row, max(img_by_row, default=0)) + 1):
            vals = {sc: ws1.cell(row=r, column=sc).value for sc in mapping}
            if any(v not in (None, "") for v in vals.values()) or r in img_by_row:
                data_rows.append((r, vals))

        tcols = list(mapping.values())
        if mode == "overwrite":
            # clear old data and images in the mapped target columns
            for r in range(th + 1, ws2.max_row + 1):
                for c in tcols:
                    ws2.cell(row=r, column=c).value = None
            ws2._images = [
                i for i in ws2._images
                if not (image_cell(i) and image_cell(i)[0] > th and image_cell(i)[1] in tcols)
            ]
            start = th + 1
        else:
            last = last_data_row(ws2, th, list(read_headers(ws2, th).keys()))
            # if the target already has an image further down, start after it
            last = max([last] + [image_cell(i)[0] for i in ws2._images if image_cell(i)])
            start = last + 1

        new_row_of = {}  # source_row -> target_row
        for i, (src_row, vals) in enumerate(data_rows):
            new_row_of[src_row] = start + i
            for sc, tc in mapping.items():
                ws2.cell(row=start + i, column=tc).value = vals[sc]

        # Copy images
        copied_imgs = 0
        for src_row, items in img_by_row.items():
            trow = new_row_of[src_row]
            for sc, img in items:
                new_img = XLImage(io.BytesIO(img._data()))
                new_img.width, new_img.height = img.width, img.height
                new_img.anchor = f"{get_column_letter(mapping[sc])}{trow}"
                ws2.add_image(new_img)
                copied_imgs += 1
                # enlarge row height / column width so the whole image is visible
                need_h = img.height * 0.75 + 4  # pixels -> points
                cur_h = ws2.row_dimensions[trow].height or 15
                if need_h > cur_h:
                    ws2.row_dimensions[trow].height = need_h
                col_letter = get_column_letter(mapping[sc])
                need_w = img.width / 7 + 1  # pixels -> excel char width
                cur_w = ws2.column_dimensions[col_letter].width or 8.43
                if need_w > cur_w:
                    ws2.column_dimensions[col_letter].width = need_w

        buf = io.BytesIO()
        wb2.save(buf)
        buf.seek(0)
    except Exception as e:
        return jsonify(error=str(e)), 400

    ext = ".xlsm" if is_vba else ".xlsx"
    mime = (
        "application/vnd.ms-excel.sheet.macroEnabled.12"
        if is_vba
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    name = f"excel2_updated_{datetime.now():%Y%m%d_%H%M%S}{ext}"
    resp = send_file(buf, as_attachment=True, download_name=name, mimetype=mime)
    resp.headers["X-Images-Copied"] = str(copied_imgs)
    resp.headers["X-Images-Skipped"] = str(skipped_imgs)
    return resp


# -------------------------------------------------------------------- UI
PAGE = r"""
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Data Pasting // Anaria Hub</title>
<style>
  :root{--bg:#030705;--card:#07120d;--ink:#d6ffe9;--muted:#4c7a66;--brand:#00ff9c;--brand2:#00b36e;--ok:#00ff9c;--bad:#ff4d6d;--line:#12402c}
  *{box-sizing:border-box}
  html,body{margin:0;min-height:100%;background:var(--bg);color:var(--ink)}
  body{font:14px/1.6 "Cascadia Mono",Consolas,"Courier New",monospace;overflow-x:hidden}
  body::after{content:"";position:fixed;inset:0;z-index:5;pointer-events:none;background:repeating-linear-gradient(0deg,rgba(0,0,0,.18) 0 1px,transparent 1px 3px)}
  #rain{position:fixed;inset:0;z-index:0;opacity:.18}
  header{position:relative;z-index:1;max-width:1120px;margin:0 auto;padding:30px 20px 10px;color:var(--brand)}
  header h1{display:inline-block;margin:0;font-size:clamp(26px,5vw,40px);letter-spacing:.04em;text-shadow:0 0 16px rgba(0,255,156,.45)}
  header p{margin:5px 0 0;font-size:13px;color:var(--muted)}
  header p::before{content:"> ";color:var(--brand)}
  main{position:relative;z-index:1;max-width:1120px;margin:10px auto;padding:0 20px 48px}
  .card{position:relative;background:rgba(7,18,13,.94);border:1px solid var(--line);padding:20px;margin-bottom:16px}
  .card:hover{border-color:var(--brand2)}
  .card h2{margin:0 0 14px;font-size:16px;color:var(--brand)}
  .step{display:inline-block;background:transparent;color:var(--brand);border:1px solid var(--brand2);border-radius:50%;width:24px;height:24px;text-align:center;line-height:22px;font-size:13px;margin-right:8px}
  .grid{display:grid;grid-template-columns:1fr 1fr;gap:16px}
  @media(max-width:640px){.grid{grid-template-columns:1fr}main{padding:0 12px 32px}header{padding:24px 12px 10px}.card{padding:16px}}
  label{display:block;font-size:13px;color:var(--muted);margin:10px 0 4px}
  input[type=file],select,input[type=number]{width:100%;padding:9px;border:1px solid var(--line);font:inherit;color:var(--brand);background:#04100a}
  input:focus,select:focus{outline:2px solid var(--brand);outline-offset:2px}
  input[type=checkbox],input[type=radio]{accent-color:var(--brand)}
  button{background:transparent;color:var(--brand);border:1px solid var(--brand2);padding:10px 16px;font:inherit;cursor:pointer;transition:.15s}
  button:hover:not(:disabled){background:var(--brand);color:#031008;box-shadow:0 0 14px rgba(0,255,156,.35)}
  button:disabled{opacity:.5;cursor:not-allowed}
  button.sec{background:transparent;color:var(--muted);border-color:var(--line)}
  table{width:100%;border-collapse:collapse;font-size:13px}
  th,td{padding:9px;border-bottom:1px solid var(--line);text-align:left}
  th{background:#07120d;font-size:12px;color:var(--muted)}
  .msg{padding:10px 12px;border:1px solid var(--line);font-size:13px;margin-top:12px;display:none}
  .msg.err{display:block;background:rgba(255,77,109,.08);color:var(--bad);border-color:var(--bad)}
  .msg.ok{display:block;background:rgba(0,255,156,.06);color:var(--ok);border-color:var(--brand2)}
  .hidden{display:none}
  .row{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
  .radio label{display:inline;color:var(--ink);font-size:14px;margin-right:16px}
  .tag{background:#04100a;color:var(--brand);padding:2px 8px;border:1px solid var(--line);font-size:12px}
  @media(prefers-reduced-motion:reduce){ #rain{display:none} *{animation:none!important;transition:none!important} }
</style>
</head>
<body>
<canvas id="rain" aria-hidden="true"></canvas>
<header><h1>DATA//PASTING</h1><p>Copy selected data and images from one Excel sheet to another.</p></header>
<main>

<div class="card">
  <h2><span class="step">1</span>Upload files</h2>
  <div class="grid">
    <div><label>Excel 1 (Source - data is taken from here)</label><input type="file" id="src" accept=".xlsx,.xlsm"></div>
    <div><label>Excel 2 (Target - data is put here)</label><input type="file" id="tgt" accept=".xlsx,.xlsm"></div>
  </div>
  <div style="margin-top:14px"><button id="btnUpload">Upload</button></div>
  <div id="m1" class="msg"></div>
</div>

<div class="card hidden" id="c2">
  <h2><span class="step">2</span>Choose sheet and header row</h2>
  <div class="grid">
    <div>
      <label>Excel 1 - Sheet</label><select id="ss"></select>
      <label>Excel 1 - Header row number</label><input type="number" id="sh" min="1" value="1">
    </div>
    <div>
      <label>Excel 2 - Sheet</label><select id="ts"></select>
      <label>Excel 2 - Header row number</label><input type="number" id="th" min="1" value="1">
    </div>
  </div>
  <div style="margin-top:14px"><button id="btnCols">Load columns</button></div>
  <div id="m2" class="msg"></div>
</div>

<div class="card hidden" id="c3">
  <h2><span class="step">3</span>Column mapping</h2>
  <p style="font-size:13px;color:var(--muted);margin-top:0">For each Excel 1 column, choose the Excel 2 column its data should go into. Leave "-- Skip --" for columns you don't need.
     <span class="tag" id="rowsTag"></span></p>
  <table><thead><tr><th>Excel 1 column</th><th>→</th><th>Excel 2 column</th></tr></thead><tbody id="mapBody"></tbody></table>
  <div class="row" style="margin-top:12px"><button class="sec" id="btnAuto">Auto-match columns with the same name</button></div>

  <div class="radio" style="margin-top:16px">
    <label><input type="radio" name="mode" value="append" checked> Add below the existing data in Excel 2</label>
    <label><input type="radio" name="mode" value="overwrite"> Replace old data in the mapped columns</label>
  </div>
  <div style="margin-top:16px"><button id="btnGen">Generate &amp; Download Excel 2</button></div>
  <div id="m3" class="msg"></div>
</div>

</main>
<script>
(()=>{const c=document.getElementById('rain'),x=c.getContext('2d');let w,h,d;
 const ch='01ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿ#$%&<>/{}[]=+*'.split('');
 function size(){w=c.width=innerWidth;h=c.height=innerHeight;d=Array.from({length:Math.floor(w/16)},()=>Math.random()*-50)}
 size();addEventListener('resize',size);
 setInterval(()=>{x.fillStyle='rgba(3,7,5,.1)';x.fillRect(0,0,w,h);x.fillStyle='#00ff9c';x.font='14px monospace';
  d.forEach((y,i)=>{x.fillText(ch[Math.random()*ch.length|0],i*16,y*16);d[i]=(y*16>h&&Math.random()>.97)?0:y+1})},55)})();
const $ = id => document.getElementById(id);
let sid = null, tcols = [], scols = [];

function show(el, text, ok){ el.className = 'msg ' + (ok ? 'ok' : 'err'); el.textContent = text; }
function fill(sel, items){ sel.innerHTML = items.map(x => `<option>${x.replace(/</g,'&lt;')}</option>`).join(''); }

$('btnUpload').onclick = async () => {
  const f1 = $('src').files[0], f2 = $('tgt').files[0];
  if(!f1 || !f2) return show($('m1'), 'Please choose both files.', false);
  const fd = new FormData(); fd.append('source', f1); fd.append('target', f2);
  $('btnUpload').disabled = true;
  try{
    const r = await fetch('/upload', {method:'POST', body:fd}); const j = await r.json();
    if(!r.ok) throw new Error(j.error);
    sid = j.sid; fill($('ss'), j.source_sheets); fill($('ts'), j.target_sheets);
    show($('m1'), `Uploaded: ${j.source_name} + ${j.target_name}`, true);
    $('c2').classList.remove('hidden'); $('c3').classList.add('hidden');
  }catch(e){ show($('m1'), e.message, false); }
  $('btnUpload').disabled = false;
};

function payload(){ return {sid, source_sheet:$('ss').value, target_sheet:$('ts').value,
                            source_header:$('sh').value, target_header:$('th').value}; }

$('btnCols').onclick = async () => {
  try{
    const r = await fetch('/columns', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(payload())});
    const j = await r.json(); if(!r.ok) throw new Error(j.error);
    scols = j.source_columns; tcols = j.target_columns;
    if(!scols.length || !tcols.length) throw new Error('No columns found in the header row. Please check the header row number.');
    $('rowsTag').textContent = `Excel 1 has ${j.source_rows} data rows`;
    const opts = '<option value="">-- Skip --</option>' + tcols.map(c => `<option value="${c.index}">${c.name.replace(/</g,'&lt;')}</option>`).join('');
    $('mapBody').innerHTML = scols.map(c => `<tr><td><b>${c.name.replace(/</g,'&lt;')}</b></td><td>→</td>
        <td><select data-src="${c.index}">${opts}</select></td></tr>`).join('');
    $('m2').className = 'msg'; $('c3').classList.remove('hidden');
  }catch(e){ show($('m2'), e.message, false); }
};

$('btnAuto').onclick = () => {
  document.querySelectorAll('#mapBody select').forEach(sel => {
    const s = scols.find(c => c.index == sel.dataset.src);
    const t = tcols.find(c => c.name.toLowerCase() === s.name.toLowerCase());
    if(t) sel.value = t.index;
  });
};

$('btnGen').onclick = async () => {
  const mapping = {}; const used = new Set();
  for(const sel of document.querySelectorAll('#mapBody select')){
    if(!sel.value) continue;
    if(used.has(sel.value)) return show($('m3'), 'The same target column is selected twice.', false);
    used.add(sel.value); mapping[sel.dataset.src] = sel.value;
  }
  if(!Object.keys(mapping).length) return show($('m3'), 'Please map at least one column.', false);
  const body = {...payload(), mapping, mode: document.querySelector('input[name=mode]:checked').value};
  $('btnGen').disabled = true;
  try{
    const r = await fetch('/generate', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(body)});
    if(!r.ok){ const j = await r.json(); throw new Error(j.error); }
    const blob = await r.blob();
    const cd = r.headers.get('Content-Disposition') || ''; const m = /filename\*?=(?:UTF-8'')?"?([^";]+)/i.exec(cd);
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = m ? m[1] : 'excel2_updated.xlsx';
    document.body.appendChild(a); a.click(); a.remove();
    const ic = r.headers.get('X-Images-Copied'), isk = r.headers.get('X-Images-Skipped');
    let msg = 'Excel 2 generated and download started.';
    if(ic && ic !== '0') msg += ` ${ic} image(s) copied.`;
    if(isk && isk !== '0') msg += ` ${isk} image(s) skipped (their cell position could not be determined).`;
    show($('m3'), msg, true);
  }catch(e){ show($('m3'), e.message, false); }
  $('btnGen').disabled = false;
};
</script>
</body>
</html>
"""

if __name__ == "__main__":
    # host="0.0.0.0" lets other devices on the same network open it too
    app.run(host="0.0.0.0", port=5108, debug=False)