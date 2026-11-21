"""Convert a SKU and image-URL sheet into previews and downloadable files."""

import io
import threading
import time
import uuid
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime

import pandas as pd
import requests
from flask import Flask, jsonify, render_template_string, request, send_file
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image as PILImage

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/120 Safari/537.36"
    )
}
PAGE_SIZE = 50
THUMB = 150
MAX_SESSION_AGE = 6 * 60 * 60

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

SESSIONS = {}
SESSIONS_LOCK = threading.Lock()


def read_sheet(file):
    """Read an uploaded CSV or Excel file as strings."""
    name = (file.filename or "").lower()
    content = file.read()
    if name.endswith(".csv"):
        try:
            data = pd.read_csv(io.BytesIO(content), dtype=str, encoding="utf-8-sig")
        except UnicodeDecodeError:
            data = pd.read_csv(io.BytesIO(content), dtype=str, encoding="latin-1")
    else:
        data = pd.read_excel(io.BytesIO(content), dtype=str)
    data = data.fillna("")
    data.columns = [str(column) for column in data.columns]
    return data


def guess(columns, keywords, default):
    for column in columns:
        if any(keyword in str(column).lower() for keyword in keywords):
            return str(column)
    return str(columns[min(default, len(columns) - 1)]) if columns else ""


def clean_url(value):
    value = str(value).strip()
    if not value:
        return ""
    for separator in ["\n", ",", " ", "|", ";"]:
        if separator in value:
            value = value.split(separator)[0].strip()
    if value.startswith("//"):
        return "https:" + value
    if not value.lower().startswith(("http://", "https://")):
        return "https://" + value
    return value


def fetch_image(url):
    if not url:
        return None
    try:
        response = requests.get(url, headers=HEADERS, timeout=20)
        response.raise_for_status()
        PILImage.open(io.BytesIO(response.content)).verify()
        return response.content
    except Exception:
        return None


def cleanup_old_sessions():
    cutoff = time.time() - MAX_SESSION_AGE
    with SESSIONS_LOCK:
        stale = [
            sid for sid, state in SESSIONS.items()
            if state["created_at"] < cutoff and not state["running"]
        ]
        for sid in stale:
            del SESSIONS[sid]


def get_session(sid):
    try:
        uuid.UUID(str(sid))
    except (ValueError, TypeError, AttributeError):
        raise ValueError("Invalid or expired session.")
    with SESSIONS_LOCK:
        state = SESSIONS.get(sid)
    if state is None:
        raise ValueError("This session has expired. Upload the sheet again.")
    return state


def download_images(sid, job_id, urls):
    with SESSIONS_LOCK:
        state = SESSIONS.get(sid)
    if state is None:
        return

    try:
        with ThreadPoolExecutor(max_workers=min(16, len(urls))) as pool:
            futures = {pool.submit(fetch_image, url): url for url in urls}
            for future in as_completed(futures):
                url = futures[future]
                try:
                    image = future.result()
                except Exception:
                    image = None
                with state["lock"]:
                    if state["job_id"] != job_id:
                        return
                    state["cache"][url] = image
                    state["done"] += 1
    finally:
        with state["lock"]:
            if state["job_id"] == job_id:
                state["running"] = False


def make_excel(data, cache, image_size):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "SKU Images"
    for column, heading in enumerate(["SKU", "Image", "Image URL", "Status"], start=1):
        cell = sheet.cell(row=1, column=column, value=heading)
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    sheet.column_dimensions["A"].width = 26
    sheet.column_dimensions["B"].width = image_size / 7 + 2
    sheet.column_dimensions["C"].width = 60
    sheet.column_dimensions["D"].width = 16

    for row_index, (sku, url) in enumerate(
        zip(data["SKU"], data["Image URL"]), start=2
    ):
        sheet.row_dimensions[row_index].height = image_size * 0.75 + 6
        sku_cell = sheet.cell(row=row_index, column=1, value=sku)
        sku_cell.font = Font(name="Arial", size=10)
        sku_cell.alignment = Alignment(vertical="center", wrap_text=True)
        url_cell = sheet.cell(row=row_index, column=3, value=url)
        url_cell.font = Font(name="Arial", size=9, color="0563C1", underline="single")
        url_cell.alignment = Alignment(vertical="center", wrap_text=True)
        if url:
            url_cell.hyperlink = url

        status = "OK"
        image_data = cache.get(url)
        if image_data:
            try:
                image = PILImage.open(io.BytesIO(image_data))
                if image.mode not in ("RGB", "RGBA"):
                    image = image.convert("RGBA")
                image.thumbnail((image_size, image_size))
                image_buffer = io.BytesIO()
                image.save(image_buffer, format="PNG")
                image_buffer.seek(0)
                sheet.add_image(XLImage(image_buffer), f"B{row_index}")
            except Exception:
                status = "Image error"
        else:
            status = "Load nahi hui" if url else "URL missing"
        status_cell = sheet.cell(row=row_index, column=4, value=status)
        status_cell.font = Font(
            name="Arial", size=10, color="008000" if status == "OK" else "C00000"
        )
        status_cell.alignment = Alignment(horizontal="center", vertical="center")

    sheet.freeze_panes = "A2"
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


@app.get("/")
def index():
    return render_template_string(PAGE)


@app.post("/upload")
def upload():
    file = request.files.get("sheet")
    if file is None or not file.filename:
        return jsonify(error="Choose a CSV or Excel file to upload."), 400
    if not file.filename.lower().endswith((".csv", ".xlsx", ".xls", ".xlsm")):
        return jsonify(error="Only CSV, XLS, XLSX, and XLSM files are supported."), 400

    try:
        data = read_sheet(file)
    except Exception as error:
        return jsonify(error=f"Could not read the file: {error}"), 400
    if len(data.columns) == 0:
        return jsonify(error="The uploaded sheet has no columns."), 400

    cleanup_old_sessions()
    sid = str(uuid.uuid4())
    state = {
        "created_at": time.time(),
        "filename": file.filename,
        "raw": data,
        "data": None,
        "cache": {},
        "done": 0,
        "total": 0,
        "running": False,
        "job_id": None,
        "image_size": 120,
        "lock": threading.Lock(),
    }
    with SESSIONS_LOCK:
        SESSIONS[sid] = state
    columns = list(data.columns)
    return jsonify(
        sid=sid,
        filename=file.filename,
        columns=columns,
        rows=len(data),
        sku_column=guess(columns, ["sku", "item", "product", "code", "id"], 0),
        url_column=guess(columns, ["image", "img", "url", "link", "photo", "picture"], 1),
    )


@app.post("/generate")
def generate():
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        return jsonify(error="Invalid request data."), 400
    try:
        state = get_session(payload.get("sid"))
    except ValueError as error:
        return jsonify(error=str(error)), 404

    sku_column = payload.get("sku_column")
    url_column = payload.get("url_column")
    if sku_column not in state["raw"].columns or url_column not in state["raw"].columns:
        return jsonify(error="Choose valid SKU and image URL columns."), 400
    try:
        image_size = int(payload.get("image_size", 120))
    except (ValueError, TypeError):
        return jsonify(error="Image size must be a number from 60 to 300."), 400
    if not 60 <= image_size <= 300:
        return jsonify(error="Image size must be between 60 and 300 pixels."), 400

    with state["lock"]:
        if state["running"]:
            return jsonify(error="Image downloads are already running."), 409
        data = pd.DataFrame({
            "SKU": state["raw"][sku_column].astype(str).str.strip(),
            "Image URL": state["raw"][url_column].apply(clean_url),
        })
        data = data[(data["SKU"] != "") | (data["Image URL"] != "")].reset_index(drop=True)
        if data.empty:
            return jsonify(error="No SKU or image URL data was found in the selected columns."), 400

        urls = [url for url in dict.fromkeys(data["Image URL"]) if url]
        for url in urls:
            if state["cache"].get(url, True) is None:
                state["cache"].pop(url, None)
        pending = [url for url in urls if url not in state["cache"]]
        job_id = str(uuid.uuid4())
        state.update(
            data=data,
            done=len(urls) - len(pending),
            total=len(urls),
            running=bool(pending),
            job_id=job_id,
            image_size=image_size,
        )

    if pending:
        threading.Thread(
            target=download_images,
            args=(payload["sid"], job_id, pending),
            daemon=True,
        ).start()
    return jsonify(
        rows=len(data),
        total_images=len(urls),
        complete=not bool(pending),
        message="Image processing started." if pending else "Ready to download.",
    )


@app.get("/api/status/<sid>")
def status(sid):
    try:
        state = get_session(sid)
    except ValueError as error:
        return jsonify(error=str(error)), 404
    with state["lock"]:
        urls = set(state["data"]["Image URL"]) if state["data"] is not None else set()
        urls.discard("")
        successful = sum(1 for url in urls if state["cache"].get(url))
        failed = sum(
            1 for url in urls if url in state["cache"] and state["cache"][url] is None
        )
        return jsonify(
            done=state["done"],
            total=state["total"],
            running=state["running"],
            complete=not state["running"],
            successful=successful,
            failed=failed,
            rows=len(state["data"]) if state["data"] is not None else 0,
        )


@app.get("/api/rows/<sid>")
def rows(sid):
    try:
        state = get_session(sid)
    except ValueError as error:
        return jsonify(error=str(error)), 404
    if state["data"] is None:
        return jsonify(error="Generate image previews first."), 409
    try:
        page = max(0, int(request.args.get("page", 0)))
    except ValueError:
        return jsonify(error="Page must be a number."), 400

    data = state["data"]
    start = page * PAGE_SIZE
    selected = data.iloc[start:start + PAGE_SIZE]
    result = []
    with state["lock"]:
        for index, (_, row) in enumerate(selected.iterrows(), start=start):
            url = row["Image URL"]
            if not url:
                image_status = "missing"
            elif url not in state["cache"]:
                image_status = "loading"
            elif state["cache"][url] is None:
                image_status = "failed"
            else:
                image_status = "ready"
            result.append({
                "index": index,
                "sku": row["SKU"],
                "url": url,
                "status": image_status,
            })
    pages = max(1, (len(data) + PAGE_SIZE - 1) // PAGE_SIZE)
    return jsonify(
        rows=result,
        page=page,
        pages=pages,
        total=len(data),
        complete=not state["running"],
    )


@app.get("/image/<sid>/<int:index>")
def image_preview(sid, index):
    try:
        state = get_session(sid)
    except ValueError:
        return jsonify(error="This session has expired."), 404
    if state["data"] is None or index < 0 or index >= len(state["data"]):
        return jsonify(error="Image not found."), 404
    with state["lock"]:
        url = state["data"].iloc[index]["Image URL"]
        image_data = state["cache"].get(url)
    if not image_data:
        return jsonify(error="Image is not available."), 404
    try:
        image = PILImage.open(io.BytesIO(image_data))
        if image.mode not in ("RGB", "RGBA"):
            image = image.convert("RGBA")
        image.thumbnail((THUMB, THUMB))
        output = io.BytesIO()
        image.save(output, format="PNG")
        output.seek(0)
    except Exception:
        return jsonify(error="Could not create image preview."), 415
    return send_file(output, mimetype="image/png", max_age=3600)


@app.get("/download/csv/<sid>")
def download_csv(sid):
    try:
        state = get_session(sid)
    except ValueError as error:
        return jsonify(error=str(error)), 404
    with state["lock"]:
        if state["data"] is None or state["running"]:
            return jsonify(error="Wait for image processing to finish first."), 409
        data = state["data"][["SKU", "Image URL"]].copy()
    data["Image Formula (Excel 365)"] = data["Image URL"].apply(
        lambda url: f'=IMAGE("{url.replace(chr(34), chr(34) * 2)}")' if url else ""
    )
    output = io.BytesIO(data.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig"))
    filename = f"sku_with_images_{datetime.now():%Y%m%d_%H%M%S}.csv"
    return send_file(output, as_attachment=True, download_name=filename, mimetype="text/csv")


@app.get("/download/excel/<sid>")
def download_excel(sid):
    try:
        state = get_session(sid)
    except ValueError as error:
        return jsonify(error=str(error)), 404
    with state["lock"]:
        if state["data"] is None or state["running"]:
            return jsonify(error="Wait for image processing to finish first."), 409
        data = state["data"].copy()
        cache = dict(state["cache"])
        image_size = state["image_size"]
    try:
        output = make_excel(data, cache, image_size)
    except Exception as error:
        return jsonify(error=f"Could not create the Excel file: {error}"), 500
    filename = f"sku_with_images_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


PAGE = r"""
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Image URL to Image // Anaria Hub</title>
<style>
:root{--bg:#030705;--panel:#07120d;--line:#12402c;--g:#00ff9c;--g2:#00b36e;--dim:#4c7a66;--txt:#d6ffe9;--red:#ff4d6d;--amb:#ffb020}
*{box-sizing:border-box}
html,body{margin:0;min-height:100%;background:var(--bg);color:var(--txt)}
body{font:14px/1.6 "Cascadia Mono",Consolas,"Courier New",monospace;overflow-x:hidden}
body::after{content:"";position:fixed;inset:0;z-index:5;pointer-events:none;background:repeating-linear-gradient(0deg,rgba(0,0,0,.18) 0 1px,transparent 1px 3px)}
#rain{position:fixed;inset:0;z-index:0;opacity:.18}
.wrap{position:relative;z-index:1;max-width:1120px;margin:auto;padding:30px 20px 50px}
.topline{color:var(--dim);font-size:12px;border-bottom:1px solid var(--line);padding-bottom:8px;margin-bottom:24px}
h1{margin:0;color:var(--g);font-size:clamp(28px,5vw,46px);letter-spacing:.04em;text-shadow:0 0 16px rgba(0,255,156,.45)}
.sub{margin:5px 0 22px;color:var(--dim);font-size:13px}
.sub::before{content:"> ";color:var(--g)}
.card{background:rgba(7,18,13,.94);border:1px solid var(--line);padding:20px;margin:16px 0}
.card h2{color:var(--g);font-size:16px;margin:0 0 14px}
.step{display:inline-block;width:26px;height:26px;margin-right:8px;border:1px solid var(--g2);border-radius:50%;color:var(--g);text-align:center;line-height:24px}
.row{display:flex;gap:12px;align-items:end;flex-wrap:wrap}
.field{flex:1;min-width:190px}
label{display:block;color:var(--dim);font-size:12px;margin:8px 0 5px}
input[type=file],select,input[type=number]{width:100%;padding:10px;background:#04100a;color:var(--g);border:1px solid var(--line);font:inherit}
input:focus,select:focus{outline:2px solid var(--g);outline-offset:2px}
input[type=checkbox]{accent-color:var(--g)}
button{font:inherit;background:transparent;color:var(--g);border:1px solid var(--g2);padding:10px 16px;cursor:pointer;transition:.15s}
button:hover:not(:disabled){background:var(--g);color:#031008;box-shadow:0 0 14px rgba(0,255,156,.35)}
button:disabled{opacity:.45;cursor:not-allowed}
.actions{display:flex;gap:10px;flex-wrap:wrap;margin-top:16px}
.msg{min-height:22px;margin-top:12px;color:var(--g2);word-break:break-word}
.msg.err{color:var(--red)}
.hidden{display:none!important}
.progress{width:100%;height:8px;margin-top:12px;background:#0a1f16;border:1px solid var(--line)}
.progress::-webkit-progress-bar{background:#0a1f16}
.progress::-webkit-progress-value{background:var(--g);box-shadow:0 0 10px var(--g)}
.progress::-moz-progress-bar{background:var(--g)}
.gallery{display:grid;grid-template-columns:repeat(auto-fill,minmax(170px,1fr));gap:12px}
.image-card{min-width:0;background:#050f0a;border:1px solid var(--line);padding:10px}
.image-card:hover{border-color:var(--g2);box-shadow:0 0 12px rgba(0,255,156,.16)}
.sku{color:var(--txt);font-weight:700;overflow-wrap:anywhere;min-height:2.6em}
.preview{height:160px;margin:8px 0;background:#04100a;border:1px dashed var(--line);display:flex;align-items:center;justify-content:center;color:var(--dim);overflow:hidden}
.preview img{max-width:100%;max-height:100%;object-fit:contain}
.status{color:var(--dim);font-size:11px}
.status.failed{color:var(--red)}
.url{display:block;color:var(--g2);font-size:11px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;margin-top:5px}
.pager{display:flex;align-items:center;justify-content:center;gap:12px;margin-top:16px}
.pager span{color:var(--dim)}
@media(max-width:640px){.wrap{padding:24px 12px 36px}.card{padding:15px}.field{min-width:100%}.row>button{width:100%}}
@media(prefers-reduced-motion:reduce){ #rain{display:none} *{animation:none!important;transition:none!important} }
</style>
</head>
<body>
<canvas id="rain" aria-hidden="true"></canvas>
<main class="wrap">
  <div class="topline">root@Anaria:~# image-url --ready</div>
  <h1>IMAGE//URL TO IMAGE</h1>
  <p class="sub">Upload a SKU sheet, preview linked images, and export Excel or CSV.</p>

  <section class="card">
    <h2><span class="step">01</span>Upload sheet</h2>
    <div class="row">
      <div class="field"><label for="file">CSV or Excel file</label><input id="file" type="file" accept=".csv,.xlsx,.xls,.xlsm"></div>
      <button id="upload">Choose and upload</button>
    </div>
    <div id="uploadMsg" class="msg" aria-live="polite"></div>
  </section>

  <section id="options" class="card hidden">
    <h2><span class="step">02</span>Choose columns</h2>
    <div class="row">
      <div class="field"><label for="skuColumn">SKU column</label><select id="skuColumn"></select></div>
      <div class="field"><label for="urlColumn">Image URL column</label><select id="urlColumn"></select></div>
      <div class="field"><label for="imageSize">Excel image size (pixels)</label><input id="imageSize" type="number" min="60" max="300" step="10" value="120"></div>
    </div>
    <div class="actions"><button id="generate">&gt; Generate previews</button></div>
  </section>

  <section id="results" class="card hidden">
    <h2><span class="step">03</span>Image gallery</h2>
    <progress id="progress" class="progress" max="1" value="0"></progress>
    <div id="statusMsg" class="msg" aria-live="polite">Waiting for image processing.</div>
    <div class="actions">
      <button id="downloadExcel" disabled>Download Excel with images</button>
      <button id="downloadCsv" disabled>Download CSV with IMAGE formula</button>
    </div>
    <div id="gallery" class="gallery" style="margin-top:16px"></div>
    <div class="pager">
      <button id="prev" disabled>◀ Previous</button>
      <span id="pageLabel">Page - / -</span>
      <button id="next" disabled>Next ▶</button>
    </div>
  </section>
</main>
<script>
(()=>{const c=document.getElementById('rain'),x=c.getContext('2d');let w,h,d;
 const ch='01ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿ#$%&<>/{}[]=+*'.split('');
 function size(){w=c.width=innerWidth;h=c.height=innerHeight;d=Array.from({length:Math.floor(w/16)},()=>Math.random()*-50)}
 size();addEventListener('resize',size);
 setInterval(()=>{x.fillStyle='rgba(3,7,5,.1)';x.fillRect(0,0,w,h);x.fillStyle='#00ff9c';x.font='14px monospace';
  d.forEach((y,i)=>{x.fillText(ch[Math.random()*ch.length|0],i*16,y*16);d[i]=(y*16>h&&Math.random()>.97)?0:y+1})},55)})();
const $=id=>document.getElementById(id);
let sid=null,page=0,pages=1,pollTimer=null;

function message(el,text,error=false){el.textContent=text;el.classList.toggle('err',error)}
async function jsonRequest(url,options){
  const response=await fetch(url,options);
  const result=await response.json();
  if(!response.ok)throw new Error(result.error||'Request failed.');
  return result;
}

$('upload').onclick=async()=>{
  const file=$('file').files[0];
  if(!file)return message($('uploadMsg'),'Choose a CSV or Excel file first.',true);
  $('upload').disabled=true;
  message($('uploadMsg'),'Reading sheet...');
  try{
    const form=new FormData();form.append('sheet',file);
    const result=await jsonRequest('/upload',{method:'POST',body:form});
    sid=result.sid;
    for(const id of ['skuColumn','urlColumn']){
      const select=$(id);select.replaceChildren();
      result.columns.forEach(column=>select.add(new Option(column,column)));
    }
    $('skuColumn').value=result.sku_column;
    $('urlColumn').value=result.url_column;
    $('options').classList.remove('hidden');
    $('results').classList.add('hidden');
    message($('uploadMsg'),`Loaded ${result.filename} · ${result.rows} row(s).`);
  }catch(error){message($('uploadMsg'),error.message,true)}
  $('upload').disabled=false;
};

function renderRows(rows){
  const gallery=$('gallery');gallery.replaceChildren();
  rows.forEach(row=>{
    const card=document.createElement('article');card.className='image-card';
    const sku=document.createElement('div');sku.className='sku';sku.textContent=row.sku||'(SKU missing)';
    const preview=document.createElement('div');preview.className='preview';
    if(row.status==='ready'){
      const image=document.createElement('img');image.src=`/image/${encodeURIComponent(sid)}/${row.index}`;
      image.alt=`Image for ${row.sku||'SKU'}`;preview.appendChild(image);
    }else{
      preview.textContent={loading:'Loading...',failed:'Image unavailable',missing:'URL missing'}[row.status]||'';
    }
    const status=document.createElement('div');status.className='status'+(row.status==='failed'?' failed':'');
    status.textContent=row.status;
    card.append(sku,preview,status);
    if(row.url){
      const link=document.createElement('a');link.className='url';link.href=row.url;
      link.target='_blank';link.rel='noopener noreferrer';link.textContent='Open image URL';
      card.appendChild(link);
    }
    gallery.appendChild(card);
  });
}

async function loadRows(){
  const result=await jsonRequest(`/api/rows/${encodeURIComponent(sid)}?page=${page}`);
  pages=result.pages;
  $('pageLabel').textContent=`Page ${page+1} / ${pages} · ${result.total} row(s)`;
  $('prev').disabled=page===0;
  $('next').disabled=page>=pages-1;
  renderRows(result.rows);
}

async function poll(){
  if(!sid)return;
  try{
    const result=await jsonRequest(`/api/status/${encodeURIComponent(sid)}`);
    $('progress').max=result.total||1;
    $('progress').value=result.done;
    message($('statusMsg'),result.running
      ?`Downloading images · ${result.done}/${result.total}`
      :`Complete · ${result.successful} image(s) loaded · ${result.failed} failed`);
    await loadRows();
    if(result.complete){
      clearInterval(pollTimer);pollTimer=null;
      $('generate').disabled=false;
      $('downloadExcel').disabled=false;
      $('downloadCsv').disabled=false;
    }
  }catch(error){
    clearInterval(pollTimer);pollTimer=null;
    message($('statusMsg'),error.message,true);
    $('generate').disabled=false;
  }
}

$('generate').onclick=async()=>{
  if(!sid)return;
  $('generate').disabled=true;
  $('downloadExcel').disabled=true;$('downloadCsv').disabled=true;
  $('results').classList.remove('hidden');
  $('progress').value=0;
  message($('statusMsg'),'Preparing image downloads...');
  try{
    const result=await jsonRequest('/generate',{method:'POST',headers:{'Content-Type':'application/json'},
      body:JSON.stringify({sid,sku_column:$('skuColumn').value,url_column:$('urlColumn').value,
                           image_size:$('imageSize').value})});
    page=0;
    await loadRows();
    if(result.complete){
      $('progress').max=1;$('progress').value=1;
      message($('statusMsg'),'Complete · no image downloads were needed.');
      $('generate').disabled=false;
      $('downloadExcel').disabled=false;$('downloadCsv').disabled=false;
    }else{
      if(pollTimer)clearInterval(pollTimer);
      pollTimer=setInterval(poll,800);
      await poll();
    }
  }catch(error){
    message($('statusMsg'),error.message,true);
    $('generate').disabled=false;
  }
};

$('prev').onclick=async()=>{if(page>0){page--;await loadRows()}};
$('next').onclick=async()=>{if(page<pages-1){page++;await loadRows()}};
$('downloadExcel').onclick=()=>{location.href=`/download/excel/${encodeURIComponent(sid)}`};
$('downloadCsv').onclick=()=>{location.href=`/download/csv/${encodeURIComponent(sid)}`};
</script>
</body>
</html>
"""


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5109, debug=False, threaded=True)
