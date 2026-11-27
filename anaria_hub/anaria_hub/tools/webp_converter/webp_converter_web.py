# """
# webp_converter_web.py
# ---------------------
# Browser me chalne wala Image -> PNG/JPG converter (Python + Flask + Pillow).
# WebP, JPG, PNG, GIF, BMP, TIFF, AVIF sab ko asli PNG/JPG me convert karta hai.
# File ka naam galat ho (jaise WebP par .jpg likha ho) tab bhi chalega.

# Install:  pip install flask pillow
# Run:      python webp_converter_web.py
# Open:     http://127.0.0.1:5000
# """

# import io
# import os
# import zipfile
# import uuid
# import posixpath
# from collections import OrderedDict

# from flask import Flask, request, jsonify, render_template_string, abort, send_file
# from PIL import Image, ImageOps

# app = Flask(__name__)
# app.config["MAX_CONTENT_LENGTH"] = 1024 * 1024 * 1024
# app.config["MAX_FORM_PARTS"] = 1_000_000
# app.config["MAX_FORM_MEMORY_SIZE"] = 1024 * 1024 * 1024

# JOBS = OrderedDict()   # job_id -> {"fmt": str, "files": [(name, bytes), ...]}
# MAX_JOBS = 3           # memory bachane ke liye sirf last 3 jobs rakhte hain

# IMG_EXTS = {".webp", ".jpg", ".jpeg", ".jfif", ".png", ".gif", ".bmp", ".tif", ".tiff", ".avif"}


# def convert_bytes(data: bytes, fmt: str = "png", quality: int = 95) -> bytes:
#     """Kisi bhi image bytes ko asli JPG/PNG bytes me convert karta hai (content se pehchanta hai)."""
#     fmt = fmt.lower()
#     out = io.BytesIO()
#     with Image.open(io.BytesIO(data)) as im:
#         im.seek(0)  # animated ho to pehla frame
#         im = ImageOps.exif_transpose(im)  # rotation sahi karo
#         if fmt in ("jpg", "jpeg"):
#             if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
#                 rgba = im.convert("RGBA")
#                 bg = Image.new("RGB", rgba.size, (255, 255, 255))
#                 bg.paste(rgba, mask=rgba.split()[-1])
#                 bg.save(out, "JPEG", quality=quality, optimize=True)
#             else:
#                 im.convert("RGB").save(out, "JPEG", quality=quality, optimize=True)
#         elif fmt == "png":
#             img = im if im.mode in ("RGB", "RGBA", "L", "LA", "P") else im.convert("RGBA")
#             img.save(out, "PNG", optimize=True)
#         else:
#             raise ValueError("format 'jpg' ya 'png' hona chahiye")
#     return out.getvalue()


# def _safe_rel_path(path: str) -> str:
#     path = path.replace("\\", "/")
#     parts = [p for p in path.split("/") if p not in ("", ".", "..")]
#     return "/".join(parts) or "image"


# @app.route("/")
# def index():
#     return render_template_string(PAGE)


# @app.route("/convert", methods=["POST"])
# def convert():
#     fmt = request.form.get("format", "png").lower()
#     keep_structure = request.form.get("keep_structure") == "1"
#     quality = int(request.form.get("quality", 95))
#     files = request.files.getlist("files")
#     paths = request.form.getlist("paths")

#     if fmt not in ("png", "jpg"):
#         return jsonify(error="Invalid format"), 400
#     if not files:
#         return jsonify(error="Koi file nahi mili"), 400

#     ext = ".jpg" if fmt == "jpg" else ".png"
#     used = set()
#     results, failed = [], []

#     for i, f in enumerate(files):
#         rel = _safe_rel_path(paths[i] if i < len(paths) else f.filename)
#         e0 = os.path.splitext(rel)[1].lower()
#         if e0 not in IMG_EXTS and e0 != "":
#             continue

#         name = rel if keep_structure else posixpath.basename(rel)
#         name = os.path.splitext(name)[0] + ext

#         base, e = os.path.splitext(name)
#         n = 1
#         while name.lower() in used:
#             name = f"{base}_{n}{e}"
#             n += 1
#         used.add(name.lower())

#         try:
#             results.append((name, convert_bytes(f.read(), fmt, quality)))
#         except Exception as ex:
#             failed.append(f"{rel}: {ex}")

#     if not results:
#         return jsonify(error="Koi valid image convert nahi hui", failed=failed), 400

#     job_id = uuid.uuid4().hex
#     JOBS[job_id] = {"fmt": fmt, "files": results, "failed": failed}
#     while len(JOBS) > MAX_JOBS:
#         JOBS.popitem(last=False)

#     return jsonify(
#         id=job_id,
#         converted=len(results),
#         failed=failed,
#         files=[n for n, _ in results],
#     )


# def _get_item(job_id, idx):
#     job = JOBS.get(job_id)
#     if not job or idx < 0 or idx >= len(job["files"]):
#         abort(404)
#     return job, job["files"][idx]


# @app.route("/preview/<job_id>/<int:idx>")
# def preview(job_id, idx):
#     """Chhota thumbnail (gallery ke liye). ?full=1 de to poori image."""
#     job, (name, data) = _get_item(job_id, idx)
#     mimetype = "image/jpeg" if job["fmt"] == "jpg" else "image/png"
#     if request.args.get("full") == "1":
#         resp = send_file(io.BytesIO(data), mimetype=mimetype)
#         if request.args.get("dl") == "1":
#             resp.headers["Content-Disposition"] = f'attachment; filename="{posixpath.basename(name)}"'
#         return resp
#     with Image.open(io.BytesIO(data)) as im:
#         im.thumbnail((320, 320))
#         buf = io.BytesIO()
#         if im.mode not in ("RGB", "RGBA", "L", "LA", "P"):
#             im = im.convert("RGBA")
#         im.save(buf, "PNG")
#     return send_file(io.BytesIO(buf.getvalue()), mimetype="image/png")


# @app.route("/download/<job_id>")
# def download(job_id):
#     job = JOBS.get(job_id)
#     if not job:
#         abort(404)
#     zbuf = io.BytesIO()
#     with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
#         for name, data in job["files"]:
#             zf.writestr(name, data)
#         if job["failed"]:
#             zf.writestr("_errors.txt", "\n".join(job["failed"]))
#     zbuf.seek(0)
#     return send_file(zbuf, mimetype="application/zip", as_attachment=True,
#                      download_name=f"converted_{job['fmt']}.zip")


# # NOTE: ye string Jinja se render hoti hai -> isme double-curly / curly-percent / curly-hash mat likhna
# PAGE = """<!doctype html>
# <html lang="hi">
# <head>
# <meta charset="utf-8">
# <meta name="viewport" content="width=device-width, initial-scale=1">
# <title>Image Converter // Anaria Hub</title>
# <style>
#   :root { --bg:#030705; --line:#12402c; --g:#00ff9c; --g2:#00b36e; --dim:#4c7a66; --txt:#d6ffe9; --red:#ff4d6d; --amb:#ffb020; }
#   * { box-sizing:border-box; }
#   html, body { margin:0; min-height:100%; }
#   body { background:var(--bg); color:var(--txt); display:flex; justify-content:center; padding:64px 16px 40px;
#          font:14px/1.6 "Cascadia Mono",Consolas,"Courier New",monospace; overflow-x:hidden; }
#   body::after { content:""; position:fixed; inset:0; z-index:5; pointer-events:none;
#          background:repeating-linear-gradient(0deg,rgba(0,0,0,.18) 0 1px,transparent 1px 3px); }
#   #rain { position:fixed; inset:0; z-index:0; opacity:.2; }
#   .card { position:relative; z-index:2; width:100%; max-width:760px; background:rgba(7,18,13,.94);
#           border:1px solid var(--line); padding:26px; height:fit-content; }
#   .card::before, .card::after { content:""; position:absolute; width:14px; height:14px; border:2px solid var(--g); }
#   .card::before { top:-2px; left:-2px; border-right:0; border-bottom:0; }
#   .card::after { bottom:-2px; right:-2px; border-left:0; border-top:0; }
#   h1 { position:relative; display:inline-block; margin:0 0 4px; font-size:30px; letter-spacing:.04em; color:var(--g);
#        text-shadow:0 0 16px rgba(0,255,156,.55); }
#   h1::before, h1::after { content:attr(data-t); position:absolute; left:0; top:0; width:100%; overflow:hidden; }
#   h1::before { color:#00e5ff; transform:translate(2px,0); clip-path:inset(0 0 100% 0); animation:gl 5s infinite steps(1); }
#   h1::after { color:var(--red); transform:translate(-2px,0); clip-path:inset(0 0 100% 0); animation:gl 5s infinite steps(1) .15s; }
#   @keyframes gl { 0%,92% { clip-path:inset(0 0 100% 0); } 93% { clip-path:inset(10% 0 55% 0); }
#                   95% { clip-path:inset(60% 0 12% 0); } 97% { clip-path:inset(30% 0 40% 0); } 100% { clip-path:inset(0 0 100% 0); } }
#   p.sub { margin:0 0 22px; color:var(--dim); font-size:13px; }
#   p.sub::before { content:"> "; color:var(--g); }
#   .drop { border:1px dashed var(--g2); padding:26px; text-align:center; cursor:pointer; color:var(--dim); transition:.15s; }
#   .drop:hover { border-color:var(--g); color:var(--g); box-shadow:0 0 18px rgba(0,255,156,.2); background:rgba(0,255,156,.04); }
#   .row { display:flex; gap:10px; margin:16px 0 8px; }
#   .opt { flex:1; }
#   .opt input { display:none; }
#   .opt span { display:block; text-align:center; padding:10px; border:1px solid var(--line); cursor:pointer; font-weight:700; color:var(--dim); transition:.15s; }
#   .opt span:hover { border-color:var(--g2); color:var(--g); }
#   .opt input:checked + span { background:var(--g); color:#031008; border-color:var(--g); box-shadow:0 0 14px rgba(0,255,156,.45); }
#   label.chk { display:flex; align-items:center; gap:8px; font-size:13px; margin:12px 0; color:#8fb9a4; cursor:pointer; }
#   input[type=checkbox], input[type=range] { accent-color:var(--g); }
#   .q { display:none; align-items:center; gap:10px; font-size:13px; margin:10px 0; color:#8fb9a4; }
#   .q input { flex:1; }
#   .q b { color:var(--g); min-width:26px; }
#   button { width:100%; margin-top:14px; padding:12px; font:inherit; font-size:15px; font-weight:700; background:transparent;
#            color:var(--g); border:1px solid var(--g2); cursor:pointer; transition:.15s; }
#   button:hover:not(:disabled) { background:var(--g); color:#031008; box-shadow:0 0 16px rgba(0,255,156,.5); }
#   button:disabled { opacity:.4; cursor:not-allowed; }
#   button:focus-visible, .drop:focus-visible { outline:2px solid var(--g); outline-offset:2px; }
#   #status { margin-top:14px; font-size:13px; color:var(--g2); min-height:20px; }
#   #status.err { color:var(--red); }
#   .bar { height:8px; background:#0a1f16; border:1px solid var(--line); overflow:hidden; margin-top:14px; display:none; }
#   .bar div { height:100%; width:0; background:var(--g); box-shadow:0 0 10px var(--g); transition:width .3s; }
#   #result { display:none; margin-top:18px; border-top:1px solid var(--line); padding-top:16px; }
#   #result h2 { margin:0 0 12px; font-size:14px; color:var(--g); font-weight:700; }
#   #result h2::before { content:"> "; }
#   .grid { display:grid; grid-template-columns:repeat(auto-fill,minmax(140px,1fr)); gap:10px; }
#   .item { border:1px solid var(--line); background:#050f0a; padding:6px; display:flex; flex-direction:column; gap:6px; }
#   .item:hover { border-color:var(--g2); box-shadow:0 0 12px rgba(0,255,156,.2); }
#   .item .th { height:110px; display:flex; align-items:center; justify-content:center; overflow:hidden;
#               background:repeating-conic-gradient(#0a1f16 0 25%, #06130d 0 50%) 0 0/16px 16px; }
#   .item img { max-width:100%; max-height:100%; display:block; cursor:zoom-in; }
#   .item .nm { font-size:11px; color:var(--dim); word-break:break-all; line-height:1.3; max-height:2.6em; overflow:hidden; }
#   .item a.dl { font-size:11px; color:var(--g2); text-decoration:none; text-align:center; border:1px solid var(--line); padding:3px; }
#   .item a.dl:hover { background:var(--g); color:#031008; }
#   #zipbtn { display:inline-block; margin-bottom:12px; padding:8px 14px; border:1px solid var(--g2); color:var(--g);
#             text-decoration:none; font-weight:700; }
#   #zipbtn:hover { background:var(--g); color:#031008; }
#   @media (prefers-reduced-motion:reduce) { #rain { display:none; } * { animation:none !important; transition:none !important; } }
# </style>
# </head>
# <body>
# <canvas id="rain"></canvas>
# <div class="card">
#   <h1 data-t="IMG//CONVERT">IMG//CONVERT</h1>
#   <p class="sub">Folder select karo, format chuno, aur Convert dabao. (WebP/JPG/PNG sab chalega)</p>

#   <div class="drop" id="drop" tabindex="0">[ Folder chuno ]</div>
#   <input type="file" id="picker" webkitdirectory directory multiple hidden>

#   <div class="row">
#     <label class="opt"><input type="radio" name="fmt" value="png" checked><span>PNG</span></label>
#     <label class="opt"><input type="radio" name="fmt" value="jpg"><span>JPG</span></label>
#   </div>

#   <div class="q" id="qrow">
#     Quality <input type="range" id="quality" min="50" max="100" value="95"> <b id="qval">95</b>
#   </div>

#   <label class="chk"><input type="checkbox" id="keep" checked> Subfolder structure ZIP me rakho</label>

#   <button id="go" disabled>&gt; Convert</button>
#   <div class="bar" id="bar"><div></div></div>
#   <div id="status"></div>

#   <div id="result">
#     <h2 id="rtitle"></h2>
#     <a id="zipbtn" href="#">ZIP download karo</a>
#     <div class="grid" id="grid"></div>
#   </div>
# </div>

# <script>
# /* matrix rain */
# (() => {
#   const c = document.getElementById('rain'), x = c.getContext('2d'); let w, h, d;
#   const ch = '01<>/[]=+*$%&'.split('');
#   function size() { w = c.width = innerWidth; h = c.height = innerHeight; d = Array.from({length: Math.floor(w / 16)}, () => Math.random() * -50); }
#   size(); addEventListener('resize', size);
#   setInterval(() => {
#     x.fillStyle = 'rgba(3,7,5,.1)'; x.fillRect(0, 0, w, h); x.fillStyle = '#00ff9c'; x.font = '14px monospace';
#     d.forEach((y, i) => { x.fillText(ch[Math.random() * ch.length | 0], i * 16, y * 16); d[i] = (y * 16 > h && Math.random() > .97) ? 0 : y + 1; });
#   }, 55);
# })();

# const picker = document.getElementById('picker');
# const drop = document.getElementById('drop');
# const go = document.getElementById('go');
# const statusEl = document.getElementById('status');
# const bar = document.getElementById('bar');
# const IMG_RE = /\\.(webp|jpe?g|jfif|png|gif|bmp|tiff?|avif)$/i;
# let imgFiles = [];

# drop.onclick = () => picker.click();
# drop.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); picker.click(); } };

# picker.onchange = () => {
#   imgFiles = [...picker.files].filter(f => IMG_RE.test(f.name) || !f.name.includes('.'));
#   const folder = picker.files.length ? picker.files[0].webkitRelativePath.split('/')[0] : '';
#   drop.textContent = folder ? `[ Folder: ${folder}  (${imgFiles.length} image mili) ]` : '[ Folder chuno ]';
#   go.disabled = imgFiles.length === 0;
#   statusEl.className = '';
#   statusEl.textContent = (picker.files.length && !imgFiles.length) ? 'Is folder me koi image file nahi hai.' : '';
# };

# function showResult(data, fmt) {
#   const box = document.getElementById('result');
#   const grid = document.getElementById('grid');
#   grid.textContent = '';
#   document.getElementById('rtitle').textContent = `${data.converted} image ${fmt.toUpperCase()} me convert hui`;
#   document.getElementById('zipbtn').href = '/download/' + data.id;
#   data.files.forEach((name, i) => {
#     const item = document.createElement('div'); item.className = 'item';
#     const th = document.createElement('div'); th.className = 'th';
#     const img = document.createElement('img');
#     img.loading = 'lazy'; img.alt = name; img.title = 'Badi image kholo';
#     img.src = `/preview/${data.id}/${i}`;
#     img.onclick = () => window.open(`/preview/${data.id}/${i}?full=1`, '_blank');
#     th.appendChild(img);
#     const nm = document.createElement('div'); nm.className = 'nm'; nm.textContent = name;
#     const dl = document.createElement('a'); dl.className = 'dl'; dl.textContent = 'Download';
#     dl.href = `/preview/${data.id}/${i}?full=1&dl=1`;
#     item.append(th, nm, dl);
#     grid.appendChild(item);
#   });
#   box.style.display = 'block';
#   box.scrollIntoView({behavior: 'smooth'});
# }

# const quality = document.getElementById('quality');
# const qrow = document.getElementById('qrow');
# quality.oninput = () => document.getElementById('qval').textContent = quality.value;
# document.querySelectorAll('input[name=fmt]').forEach(r => r.onchange = () => {
#   qrow.style.display = document.querySelector('input[name=fmt]:checked').value === 'jpg' ? 'flex' : 'none';
# });

# go.onclick = () => {
#   const fmt = document.querySelector('input[name=fmt]:checked').value;
#   const fd = new FormData();
#   fd.append('format', fmt);
#   fd.append('quality', quality.value);
#   fd.append('keep_structure', document.getElementById('keep').checked ? '1' : '0');
#   imgFiles.forEach(f => {
#     fd.append('files', f, f.name);
#     fd.append('paths', f.webkitRelativePath || f.name);
#   });

#   go.disabled = true;
#   bar.style.display = 'block';
#   const fill = bar.firstElementChild;
#   fill.style.width = '0%';
#   statusEl.className = '';
#   statusEl.textContent = 'Upload ho raha hai...';

#   const xhr = new XMLHttpRequest();
#   xhr.open('POST', '/convert');
#   xhr.responseType = 'blob';

#   xhr.upload.onprogress = e => {
#     if (e.lengthComputable) fill.style.width = (e.loaded / e.total * 70) + '%';
#   };
#   xhr.upload.onload = () => { statusEl.textContent = 'Convert ho raha hai...'; fill.style.width = '80%'; };

#   xhr.onload = async () => {
#     go.disabled = false;
#     let data = {};
#     try { data = JSON.parse(await xhr.response.text()); } catch (e) {}
#     if (xhr.status === 200 && data.id) {
#       fill.style.width = '100%';
#       showResult(data, fmt);
#       const bad = data.failed.length;
#       statusEl.textContent = `Done: ${data.converted} convert hui` + (bad ? `, ${bad} fail` : '') + '. Neeche preview dekho.';
#       const a = document.createElement('a');
#       a.href = '/download/' + data.id;
#       document.body.appendChild(a); a.click(); a.remove();   // ZIP auto download
#     } else {
#       statusEl.className = 'err';
#       statusEl.textContent = data.error || 'Error aaya.';
#     }
#   };
#   xhr.onerror = () => { go.disabled = false; statusEl.className = 'err'; statusEl.textContent = 'Server se connection nahi hua.'; };
#   xhr.send(fd);
# };
# </script>
# </body>
# </html>
# """


# if __name__ == "__main__":
#     app.run(host="127.0.0.1", port=5000, debug=False)


"""
webp_converter_web.py   (v3)
----------------------------
Browser me chalne wala Image -> PNG/JPG converter (Python + Flask + Pillow).
WebP, JPG, PNG, GIF, BMP, TIFF, AVIF sab ko asli PNG/JPG me convert karta hai.
File ka naam galat ho (jaise WebP par .jpg likha ho) tab bhi chalega.

Install:  pip install flask pillow
Run:      python webp_converter_web.py
          (browser apne aap khul jaata hai; URL terminal me bhi likha aata hai)
"""

import io
import os
import socket
import threading
import uuid
import webbrowser
import zipfile
import posixpath
from collections import OrderedDict

from flask import Flask, Request, request, jsonify, render_template_string, abort, send_file, make_response
from PIL import Image, ImageFile, ImageOps

VERSION = "v3"
ImageFile.LOAD_TRUNCATED_IMAGES = True   # adhuri download hui images bhi khul jaayein


class BigRequest(Request):
    # Bahut saari files ek saath bhejne par "too many parts" error na aaye (har Flask version me)
    max_form_parts = 1_000_000
    max_form_memory_size = 1024 * 1024 * 1024


app = Flask(__name__)
app.request_class = BigRequest
app.config["MAX_CONTENT_LENGTH"] = 1024 * 1024 * 1024
app.config["MAX_FORM_PARTS"] = 1_000_000
app.config["MAX_FORM_MEMORY_SIZE"] = 1024 * 1024 * 1024

JOBS = OrderedDict()   # job_id -> {"fmt", "files": [(name, bytes, src_fmt)], "failed": [...]}
MAX_JOBS = 3

IMG_EXTS = {".webp", ".jpg", ".jpeg", ".jfif", ".png", ".gif", ".bmp", ".tif", ".tiff", ".avif"}


# ----------------------------------------------------------------------
# Core conversion
# ----------------------------------------------------------------------
def convert_bytes(data: bytes, fmt: str = "png", quality: int = 95) -> bytes:
    """Kisi bhi image bytes ko asli JPG/PNG bytes me convert karta hai (content se pehchanta hai)."""
    fmt = fmt.lower()
    out = io.BytesIO()
    with Image.open(io.BytesIO(data)) as im:
        im.seek(0)                          # animated ho to pehla frame
        im = ImageOps.exif_transpose(im)    # rotation sahi karo
        if fmt in ("jpg", "jpeg"):
            if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
                rgba = im.convert("RGBA")
                bg = Image.new("RGB", rgba.size, (255, 255, 255))
                bg.paste(rgba, mask=rgba.split()[-1])
                bg.save(out, "JPEG", quality=quality, optimize=True)
            else:
                im.convert("RGB").save(out, "JPEG", quality=quality, optimize=True)
        elif fmt == "png":
            img = im if im.mode in ("RGB", "RGBA", "L", "LA", "P") else im.convert("RGBA")
            img.save(out, "PNG", optimize=True)
        else:
            raise ValueError("format 'jpg' ya 'png' hona chahiye")
    result = out.getvalue()
    # Safety check: output sach me PNG/JPG hi hai na
    if fmt == "png" and not result.startswith(b"\x89PNG"):
        raise ValueError("PNG output galat bana")
    if fmt in ("jpg", "jpeg") and not result.startswith(b"\xff\xd8"):
        raise ValueError("JPG output galat bana")
    return result


def _src_format(data: bytes) -> str:
    try:
        with Image.open(io.BytesIO(data)) as im:
            return (im.format or "?").upper()
    except Exception:
        return "?"


def _safe_rel_path(path: str) -> str:
    path = path.replace("\\", "/")
    parts = [p for p in path.split("/") if p not in ("", ".", "..")]
    return "/".join(parts) or "image"


# ----------------------------------------------------------------------
# Routes
# ----------------------------------------------------------------------
@app.route("/")
def index():
    resp = make_response(render_template_string(PAGE, version=VERSION))
    resp.headers["Cache-Control"] = "no-store"     # purana page cache me na rahe
    return resp


@app.route("/convert", methods=["POST"])
def convert():
    fmt = request.form.get("format", "png").lower()
    keep_structure = request.form.get("keep_structure") == "1"
    quality = int(request.form.get("quality", 95))
    files = request.files.getlist("files")
    paths = request.form.getlist("paths")

    if fmt not in ("png", "jpg"):
        return jsonify(error="Invalid format"), 400
    if not files:
        return jsonify(error="Koi file nahi mili"), 400

    ext = ".jpg" if fmt == "jpg" else ".png"
    used = set()
    results, failed = [], []

    for i, f in enumerate(files):
        rel = _safe_rel_path(paths[i] if i < len(paths) else f.filename)
        e0 = os.path.splitext(rel)[1].lower()
        if e0 not in IMG_EXTS and e0 != "":
            continue

        name = rel if keep_structure else posixpath.basename(rel)
        name = os.path.splitext(name)[0] + ext

        base, e = os.path.splitext(name)
        n = 1
        while name.lower() in used:
            name = f"{base}_{n}{e}"
            n += 1
        used.add(name.lower())

        try:
            data = f.read()
            src = _src_format(data)
            results.append((name, convert_bytes(data, fmt, quality), src))
        except Exception as ex:
            failed.append(f"{rel}: {ex}")

    if not results:
        return jsonify(error="Koi valid image convert nahi hui", failed=failed), 400

    job_id = uuid.uuid4().hex
    JOBS[job_id] = {"fmt": fmt, "files": results, "failed": failed}
    while len(JOBS) > MAX_JOBS:
        JOBS.popitem(last=False)

    return jsonify(
        id=job_id,
        converted=len(results),
        failed=failed,
        files=[{"name": n, "src": s} for n, _, s in results],
    )


def _get_item(job_id, idx):
    job = JOBS.get(job_id)
    if not job or idx < 0 or idx >= len(job["files"]):
        abort(404)
    return job, job["files"][idx]


@app.route("/preview/<job_id>/<int:idx>")
def preview(job_id, idx):
    """Thumbnail (gallery). ?full=1 -> poori image, &dl=1 -> download."""
    job, (name, data, _src) = _get_item(job_id, idx)
    mimetype = "image/jpeg" if job["fmt"] == "jpg" else "image/png"
    if request.args.get("full") == "1":
        resp = send_file(io.BytesIO(data), mimetype=mimetype)
        if request.args.get("dl") == "1":
            resp.headers["Content-Disposition"] = f'attachment; filename="{posixpath.basename(name)}"'
        return resp
    with Image.open(io.BytesIO(data)) as im:
        im.thumbnail((320, 320))
        if im.mode not in ("RGB", "RGBA", "L", "LA", "P"):
            im = im.convert("RGBA")
        buf = io.BytesIO()
        im.save(buf, "PNG")
    return send_file(io.BytesIO(buf.getvalue()), mimetype="image/png")


@app.route("/download/<job_id>")
def download(job_id):
    job = JOBS.get(job_id)
    if not job:
        abort(404)
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data, _src in job["files"]:
            zf.writestr(name, data)
        if job["failed"]:
            zf.writestr("_errors.txt", "\n".join(job["failed"]))
    zbuf.seek(0)
    return send_file(zbuf, mimetype="application/zip", as_attachment=True,
                     download_name=f"converted_{job['fmt']}.zip")


# ----------------------------------------------------------------------
# Frontend (single page)
# NOTE: ye string Jinja se render hoti hai -> isme double-curly / curly-percent / curly-hash mat likhna
# ----------------------------------------------------------------------
PAGE = """<!doctype html>
<html lang="hi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Image Converter // Anaria Hub</title>
<style>
  :root { --bg:#030705; --line:#12402c; --g:#00ff9c; --g2:#00b36e; --dim:#4c7a66; --txt:#d6ffe9; --red:#ff4d6d; --amb:#ffb020; }
  * { box-sizing:border-box; }
  html, body { margin:0; min-height:100%; }
  body { background:var(--bg); color:var(--txt); display:flex; justify-content:center; padding:64px 16px 40px;
         font:14px/1.6 "Cascadia Mono",Consolas,"Courier New",monospace; overflow-x:hidden; }
  body::after { content:""; position:fixed; inset:0; z-index:5; pointer-events:none;
         background:repeating-linear-gradient(0deg,rgba(0,0,0,.18) 0 1px,transparent 1px 3px); }
  #rain { position:fixed; inset:0; z-index:0; opacity:.2; }
  .card { position:relative; z-index:2; width:100%; max-width:760px; background:rgba(7,18,13,.94);
          border:1px solid var(--line); padding:26px; height:fit-content; }
  .card::before, .card::after { content:""; position:absolute; width:14px; height:14px; border:2px solid var(--g); }
  .card::before { top:-2px; left:-2px; border-right:0; border-bottom:0; }
  .card::after { bottom:-2px; right:-2px; border-left:0; border-top:0; }
  h1 { position:relative; display:inline-block; margin:0 0 4px; font-size:30px; letter-spacing:.04em; color:var(--g);
       text-shadow:0 0 16px rgba(0,255,156,.55); }
  h1::before, h1::after { content:attr(data-t); position:absolute; left:0; top:0; width:100%; overflow:hidden; }
  h1::before { color:#00e5ff; transform:translate(2px,0); clip-path:inset(0 0 100% 0); animation:gl 5s infinite steps(1); }
  h1::after { color:var(--red); transform:translate(-2px,0); clip-path:inset(0 0 100% 0); animation:gl 5s infinite steps(1) .15s; }
  @keyframes gl { 0%,92% { clip-path:inset(0 0 100% 0); } 93% { clip-path:inset(10% 0 55% 0); }
                  95% { clip-path:inset(60% 0 12% 0); } 97% { clip-path:inset(30% 0 40% 0); } 100% { clip-path:inset(0 0 100% 0); } }
  p.sub { margin:0 0 22px; color:var(--dim); font-size:13px; }
  p.sub::before { content:"> "; color:var(--g); }
  .ver { float:right; font-size:11px; color:var(--dim); border:1px solid var(--line); padding:1px 6px; }
  .drop { border:1px dashed var(--g2); padding:26px; text-align:center; cursor:pointer; color:var(--dim); transition:.15s; }
  .drop:hover { border-color:var(--g); color:var(--g); box-shadow:0 0 18px rgba(0,255,156,.2); background:rgba(0,255,156,.04); }
  .row { display:flex; gap:10px; margin:16px 0 8px; }
  .opt { flex:1; }
  .opt input { display:none; }
  .opt span { display:block; text-align:center; padding:10px; border:1px solid var(--line); cursor:pointer; font-weight:700; color:var(--dim); transition:.15s; }
  .opt span:hover { border-color:var(--g2); color:var(--g); }
  .opt input:checked + span { background:var(--g); color:#031008; border-color:var(--g); box-shadow:0 0 14px rgba(0,255,156,.45); }
  label.chk { display:flex; align-items:center; gap:8px; font-size:13px; margin:12px 0; color:#8fb9a4; cursor:pointer; }
  input[type=checkbox], input[type=range] { accent-color:var(--g); }
  .q { display:none; align-items:center; gap:10px; font-size:13px; margin:10px 0; color:#8fb9a4; }
  .q input { flex:1; }
  .q b { color:var(--g); min-width:26px; }
  button { width:100%; margin-top:14px; padding:12px; font:inherit; font-size:15px; font-weight:700; background:transparent;
           color:var(--g); border:1px solid var(--g2); cursor:pointer; transition:.15s; }
  button:hover:not(:disabled) { background:var(--g); color:#031008; box-shadow:0 0 16px rgba(0,255,156,.5); }
  button:disabled { opacity:.4; cursor:not-allowed; }
  button:focus-visible, .drop:focus-visible { outline:2px solid var(--g); outline-offset:2px; }
  #status { margin-top:14px; font-size:13px; color:var(--g2); min-height:20px; }
  #status.err { color:var(--red); }
  .bar { height:8px; background:#0a1f16; border:1px solid var(--line); overflow:hidden; margin-top:14px; display:none; }
  .bar div { height:100%; width:0; background:var(--g); box-shadow:0 0 10px var(--g); transition:width .3s; }
  .bar.work div { animation:pulse 1s infinite alternate; }
  @keyframes pulse { from { opacity:.45; } to { opacity:1; } }

  /* Convert chal raha ho tab baaki sab lock */
  .card.busy .drop, .card.busy .row, .card.busy .q, .card.busy label.chk { pointer-events:none; opacity:.4; }
  .card.busy { cursor:progress; }

  #fails { display:none; margin-top:10px; font-size:12px; color:var(--red); }
  #fails summary { cursor:pointer; }
  #fails div { word-break:break-all; color:#ff93a6; padding-left:12px; }

  #result { display:none; margin-top:18px; border-top:1px solid var(--line); padding-top:16px; }
  #result h2 { margin:0 0 12px; font-size:14px; color:var(--g); font-weight:700; }
  #result h2::before { content:"> "; }
  .grid { display:grid; grid-template-columns:repeat(auto-fill,minmax(140px,1fr)); gap:10px; }
  .item { border:1px solid var(--line); background:#050f0a; padding:6px; display:flex; flex-direction:column; gap:6px; }
  .item:hover { border-color:var(--g2); box-shadow:0 0 12px rgba(0,255,156,.2); }
  .item .th { height:110px; display:flex; align-items:center; justify-content:center; overflow:hidden;
              background:repeating-conic-gradient(#0a1f16 0 25%, #06130d 0 50%) 0 0/16px 16px; }
  .item img { max-width:100%; max-height:100%; display:block; cursor:zoom-in; }
  .item .nm { font-size:11px; color:var(--dim); word-break:break-all; line-height:1.3; max-height:2.6em; overflow:hidden; }
  .item .badge { font-size:10px; color:var(--amb); }
  .item a.dl { font-size:11px; color:var(--g2); text-decoration:none; text-align:center; border:1px solid var(--line); padding:3px; }
  .item a.dl:hover { background:var(--g); color:#031008; }
  #zipbtn { display:inline-block; margin-bottom:12px; padding:8px 14px; border:1px solid var(--g2); color:var(--g);
            text-decoration:none; font-weight:700; }
  #zipbtn:hover { background:var(--g); color:#031008; }
  @media (prefers-reduced-motion:reduce) { #rain { display:none; } * { animation:none !important; transition:none !important; } }
</style>
</head>
<body>
<canvas id="rain"></canvas>
<div class="card" id="card">
  <span class="ver">{{ version }}</span>
  <h1 data-t="IMG//CONVERT">IMG//CONVERT</h1>
  <p class="sub">Folder select karo, format chuno, aur Convert dabao. (WebP/JPG/PNG sab chalega)</p>

  <div class="drop" id="drop" tabindex="0">[ Folder chuno ]</div>
  <input type="file" id="picker" webkitdirectory directory multiple hidden>

  <div class="row">
    <label class="opt"><input type="radio" name="fmt" value="png" checked><span>PNG</span></label>
    <label class="opt"><input type="radio" name="fmt" value="jpg"><span>JPG</span></label>
  </div>

  <div class="q" id="qrow">
    Quality <input type="range" id="quality" min="50" max="100" value="95"> <b id="qval">95</b>
  </div>

  <label class="chk"><input type="checkbox" id="keep" checked> Subfolder structure ZIP me rakho</label>

  <button id="go" disabled>&gt; Convert</button>
  <div class="bar" id="bar"><div></div></div>
  <div id="status"></div>
  <details id="fails"><summary id="failsum"></summary><div id="failist"></div></details>

  <div id="result">
    <h2 id="rtitle"></h2>
    <a id="zipbtn" href="#">ZIP download karo</a>
    <div class="grid" id="grid"></div>
  </div>
</div>

<script>
/* matrix rain */
(() => {
  const c = document.getElementById('rain'), x = c.getContext('2d'); let w, h, d;
  const ch = '01<>/[]=+*$%&'.split('');
  function size() { w = c.width = innerWidth; h = c.height = innerHeight; d = Array.from({length: Math.floor(w / 16)}, () => Math.random() * -50); }
  size(); addEventListener('resize', size);
  setInterval(() => {
    x.fillStyle = 'rgba(3,7,5,.1)'; x.fillRect(0, 0, w, h); x.fillStyle = '#00ff9c'; x.font = '14px monospace';
    d.forEach((y, i) => { x.fillText(ch[Math.random() * ch.length | 0], i * 16, y * 16); d[i] = (y * 16 > h && Math.random() > .97) ? 0 : y + 1; });
  }, 55);
})();

const card = document.getElementById('card');
const picker = document.getElementById('picker');
const drop = document.getElementById('drop');
const go = document.getElementById('go');
const statusEl = document.getElementById('status');
const bar = document.getElementById('bar');
const fill = bar.firstElementChild;
const quality = document.getElementById('quality');
const qrow = document.getElementById('qrow');
const keep = document.getElementById('keep');
const radios = [...document.querySelectorAll('input[name=fmt]')];
const IMG_RE = /\\.(webp|jpe?g|jfif|png|gif|bmp|tiff?|avif)$/i;
let imgFiles = [];
let busy = false;

/* Convert ke dauraan sab kuch lock / unlock */
function setBusy(on) {
  busy = on;
  card.classList.toggle('busy', on);
  picker.disabled = on; quality.disabled = on; keep.disabled = on;
  radios.forEach(r => r.disabled = on);
  go.disabled = on || imgFiles.length === 0;
  go.textContent = on ? '> Converting... thoda ruko' : '> Convert';
  bar.classList.toggle('work', on);
  drop.tabIndex = on ? -1 : 0;
}
window.addEventListener('beforeunload', e => { if (busy) { e.preventDefault(); e.returnValue = ''; } });

drop.onclick = () => { if (!busy) picker.click(); };
drop.onkeydown = e => { if (!busy && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); picker.click(); } };

picker.onchange = () => {
  imgFiles = [...picker.files].filter(f => IMG_RE.test(f.name) || !f.name.includes('.'));
  const folder = picker.files.length ? picker.files[0].webkitRelativePath.split('/')[0] : '';
  drop.textContent = folder ? `[ Folder: ${folder}  (${imgFiles.length} image mili) ]` : '[ Folder chuno ]';
  go.disabled = imgFiles.length === 0;
  statusEl.className = '';
  statusEl.textContent = (picker.files.length && !imgFiles.length) ? 'Is folder me koi image file nahi hai.' : '';
  document.getElementById('result').style.display = 'none';
  document.getElementById('fails').style.display = 'none';
};

quality.oninput = () => document.getElementById('qval').textContent = quality.value;
radios.forEach(r => r.onchange = () => {
  qrow.style.display = document.querySelector('input[name=fmt]:checked').value === 'jpg' ? 'flex' : 'none';
});

function showFails(list) {
  const box = document.getElementById('fails');
  if (!list || !list.length) { box.style.display = 'none'; return; }
  document.getElementById('failsum').textContent = `${list.length} file convert nahi hui (details dekho)`;
  const fl = document.getElementById('failist'); fl.textContent = '';
  list.forEach(t => { const d = document.createElement('div'); d.textContent = t; fl.appendChild(d); });
  box.style.display = 'block';
}

function showResult(data, fmt) {
  const box = document.getElementById('result');
  const grid = document.getElementById('grid');
  grid.textContent = '';
  document.getElementById('rtitle').textContent = `${data.converted} image ${fmt.toUpperCase()} me convert hui`;
  document.getElementById('zipbtn').href = '/download/' + data.id;
  data.files.forEach((f, i) => {
    const item = document.createElement('div'); item.className = 'item';
    const th = document.createElement('div'); th.className = 'th';
    const img = document.createElement('img');
    img.loading = 'lazy'; img.alt = f.name; img.title = 'Badi image kholo';
    img.src = `/preview/${data.id}/${i}`;
    img.onclick = () => window.open(`/preview/${data.id}/${i}?full=1`, '_blank');
    th.appendChild(img);
    const nm = document.createElement('div'); nm.className = 'nm'; nm.textContent = f.name;
    const bg = document.createElement('div'); bg.className = 'badge'; bg.textContent = `${f.src} \\u2192 ${fmt.toUpperCase()}`;
    const dl = document.createElement('a'); dl.className = 'dl'; dl.textContent = 'Download';
    dl.href = `/preview/${data.id}/${i}?full=1&dl=1`;
    item.append(th, nm, bg, dl);
    grid.appendChild(item);
  });
  box.style.display = 'block';
  box.scrollIntoView({behavior: 'smooth'});
}

go.onclick = () => {
  if (busy || !imgFiles.length) return;
  const fmt = document.querySelector('input[name=fmt]:checked').value;
  const fd = new FormData();
  fd.append('format', fmt);
  fd.append('quality', quality.value);
  fd.append('keep_structure', keep.checked ? '1' : '0');
  imgFiles.forEach(f => {
    fd.append('files', f, f.name);
    fd.append('paths', f.webkitRelativePath || f.name);
  });

  setBusy(true);
  document.getElementById('result').style.display = 'none';
  document.getElementById('fails').style.display = 'none';
  bar.style.display = 'block';
  fill.style.width = '0%';
  statusEl.className = '';
  statusEl.textContent = 'Upload ho raha hai...';

  const xhr = new XMLHttpRequest();
  xhr.open('POST', '/convert');
  xhr.responseType = 'blob';

  xhr.upload.onprogress = e => {
    if (e.lengthComputable) fill.style.width = (e.loaded / e.total * 70) + '%';
  };
  xhr.upload.onload = () => { statusEl.textContent = 'Convert ho raha hai...'; fill.style.width = '85%'; };

  xhr.onload = async () => {
    let data = {};
    try { data = JSON.parse(await xhr.response.text()); } catch (e) {}
    setBusy(false);
    if (xhr.status === 200 && data.id) {
      fill.style.width = '100%';
      showFails(data.failed);
      statusEl.textContent = `Done: ${data.converted} convert hui` + (data.failed.length ? `, ${data.failed.length} fail` : '') + '. Neeche preview dekho.';
      showResult(data, fmt);
      const a = document.createElement('a');
      a.href = '/download/' + data.id;
      document.body.appendChild(a); a.click(); a.remove();   // ZIP auto download
    } else {
      fill.style.width = '0%';
      statusEl.className = 'err';
      statusEl.textContent = data.error || ('Error aaya (HTTP ' + xhr.status + ').');
      showFails(data.failed);
    }
  };
  xhr.onerror = () => { setBusy(false); statusEl.className = 'err'; statusEl.textContent = 'Server se connection nahi hua.'; };
  xhr.send(fd);
};
</script>
</body>
</html>
"""


def _free_port(start=5000):
    """Port 5000 pe purani script chal rahi ho to agla khali port le lo."""
    for p in range(start, start + 30):
        with socket.socket() as s:
            if s.connect_ex(("127.0.0.1", p)) != 0:
                return p
    return start


if __name__ == "__main__":
    port = _free_port(5000)
    url = f"http://127.0.0.1:{port}"
    print(f"\n  Image Converter {VERSION} chal raha hai ->  {url}\n  (band karne ke liye Ctrl+C)\n")
    threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    app.run(host="127.0.0.1", port=port, debug=False)