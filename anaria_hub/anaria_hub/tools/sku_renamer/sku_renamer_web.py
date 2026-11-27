"""
SKU Image Renamer - Web App (No additional installation required)
Run: python sku_renamer_web.py
The app will automatically open in your browser at http://localhost:8000
"""

import json
import re
import shutil
import subprocess
import sys
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path

PORT = 8000

METAL = {
    "ye": "YG",  # Yellow Gold
    "wh": "WG",  # White Gold
    "pi": "RG",  # Rose Gold
}

# Plating options:
# Normal: YG / WG / RG
# Black Rhodium: YGBR / WGBR / RGBR
# White Rhodium: YGWR / WGWR / RGWR
PLATING = {
    "normal": "",
    "br": "BR",
    "wr": "WR",
}

# Category-specific view patterns: old view code -> new view number
# Update the Necklace and Pendant view codes here if needed.
CATEGORIES = {
    "ring": {
        "Ls2": "01",
        "OnHand": "02",
        "3D": "03",
        "Top": "04",
        "Ls1": "05",
    },
    "earring": {
        "Ls2": "01",
        "OnEar": "02",
        "3D": "03",
        "Top": "04",
        "Ls1": "05",
    },
    "necklace": {
        "Ls2": "01",
        "OnNeck": "02",
        "3D": "03",
        "Top": "04",
        "Ls1": "05",
    },
    "pendant": {
        "Ls2": "01",
        "OnNeck": "02",
        "3D": "03",
        "Top": "04",
        "Ls1": "05",
    },
}

# Ignore suffixes such as:
# "copy", "Copy", " - Copy", "copy 2", "copy (1)", "(1)"
COPY = r"(?:[\s_-]*copy(?:[\s_-]*\(?\d+\)?)?|\s*\(\d+\))?"

VID_RE = re.compile(
    r"^(?P<old>.+?)-Video" + COPY + r"(?P<ext>\.[^.]+)$",
    re.I,
)


def new_name(filename, sku, category="ring", plating="normal"):
    views = {
        k.lower(): v
        for k, v in CATEGORIES[category].items()
    }

    view_codes = "|".join(
        re.escape(k)
        for k in CATEGORIES[category]
    )

    suffix = PLATING.get(plating, "")

    img_re = re.compile(
        r"^(?P<old>.+?)-(?P<metal>Ye|Wh|Pi)-(?P<view>"
        + view_codes
        + r")"
        + COPY
        + r"(?P<ext>\.[^.]+)$",
        re.I,
    )

    m = img_re.match(filename)

    if m:
        metal = METAL[m["metal"].lower()] + suffix
        return (
            f"{sku}_{metal}_{views[m['view'].lower()]}"
            f"{m['ext'].lower()}"
        )

    m = VID_RE.match(filename)

    if m:
        return f"{sku}_VIDEO{m['ext'].lower()}"

    return None


def process(
    folder,
    sku,
    out_name,
    inplace,
    dry,
    category="ring",
    plating="normal",
):
    src = Path(folder.strip().strip('"'))

    if not src.is_dir():
        return {"error": f"Folder not found: {src}"}

    sku = sku.strip() or src.name
    out_name = out_name.strip() or sku

    out_dir = src if inplace else src.parent / out_name

    if not inplace and not dry:
        out_dir.mkdir(exist_ok=True)

    rows = []
    done = 0
    seen = set()

    for f in sorted(
        src.iterdir(),
        key=lambda x: (
            bool(re.search(r"copy|\(\d+\)\.", x.name, re.I)),
            x.name,
        ),
    ):
        if not f.is_file():
            continue

        nn = new_name(f.name, sku, category, plating)

        if not nn:
            rows.append({
                "old": f.name,
                "new": "",
                "status": "skip",
            })
            continue

        target = out_dir / nn

        if target.exists() or nn in seen:
            rows.append({
                "old": f.name,
                "new": nn,
                "status": "exists",
            })
            continue

        seen.add(nn)

        if not dry:
            if inplace:
                f.rename(target)
            else:
                shutil.copy2(f, target)

        rows.append({
            "old": f.name,
            "new": nn,
            "status": "preview" if dry else "done",
        })

        done += 1

    return {
        "rows": rows,
        "count": done,
        "out": str(out_dir),
        "sku": sku,
    }


def browse():
    code = (
        "import tkinter as t;"
        "from tkinter import filedialog as f;"
        "r=t.Tk();r.withdraw();"
        "r.attributes('-topmost',True);"
        "print(f.askdirectory())"
    )

    try:
        out = subprocess.run(
            [sys.executable, "-c", code],
            capture_output=True,
            text=True,
            timeout=120,
        )

        return {"path": out.stdout.strip()}

    except Exception as e:
        return {"error": str(e)}


# ----------------------------------------------------------------------
# Frontend - Anaria Hub hacker theme (sirf UI badla hai, logic same hai)
# ----------------------------------------------------------------------
HTML = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>SKU Image Renamer // Anaria Hub</title>

<style>
:root{--bg:#030705;--line:#12402c;--g:#00ff9c;--g2:#00b36e;--dim:#4c7a66;--txt:#d6ffe9;--red:#ff4d6d;--amb:#ffb020}
*{box-sizing:border-box}
html,body{margin:0;min-height:100%}
body{background:var(--bg);color:var(--txt);font:14px/1.6 "Cascadia Mono",Consolas,"Courier New",monospace;
     padding:64px 16px 40px;overflow-x:hidden}
body::after{content:"";position:fixed;inset:0;z-index:5;pointer-events:none;
     background:repeating-linear-gradient(0deg,rgba(0,0,0,.18) 0 1px,transparent 1px 3px)}
#rain{position:fixed;inset:0;z-index:0;opacity:.2}

.card{position:relative;z-index:2;max-width:900px;margin:auto;background:rgba(7,18,13,.94);
      border:1px solid var(--line);padding:26px}
.card::before,.card::after{content:"";position:absolute;width:14px;height:14px;border:2px solid var(--g)}
.card::before{top:-2px;left:-2px;border-right:0;border-bottom:0}
.card::after{bottom:-2px;right:-2px;border-left:0;border-top:0}

h1{position:relative;display:inline-block;margin:0 0 4px;font-size:30px;letter-spacing:.04em;color:var(--g);
   text-shadow:0 0 16px rgba(0,255,156,.55)}
h1::before,h1::after{content:attr(data-t);position:absolute;left:0;top:0;width:100%;overflow:hidden}
h1::before{color:#00e5ff;transform:translate(2px,0);clip-path:inset(0 0 100% 0);animation:gl 5s infinite steps(1)}
h1::after{color:var(--red);transform:translate(-2px,0);clip-path:inset(0 0 100% 0);animation:gl 5s infinite steps(1) .15s}
@keyframes gl{0%,92%{clip-path:inset(0 0 100% 0)}93%{clip-path:inset(10% 0 55% 0)}
  95%{clip-path:inset(60% 0 12% 0)}97%{clip-path:inset(30% 0 40% 0)}100%{clip-path:inset(0 0 100% 0)}}
.sub{margin:0 0 8px;color:var(--dim);font-size:13px}
.sub::before{content:"> ";color:var(--g)}

label{display:block;font-weight:700;margin:16px 0 5px;color:var(--g)}
input[type=text],select{width:100%;padding:10px;background:#04100a;color:var(--g);border:1px solid var(--line);
      font:inherit;outline:0;caret-color:var(--g);border-radius:0}
input[type=text]::placeholder{color:#2f5646}
input[type=text]:focus,select:focus{border-color:var(--g);box-shadow:0 0 12px rgba(0,255,156,.25)}
input[type=text]:disabled{opacity:.4}
select option{background:#04100a;color:var(--g)}
input[type=checkbox]{accent-color:var(--g)}
.row{display:flex;gap:8px}
.row input{flex:1}

button{padding:10px 18px;font:inherit;font-weight:700;cursor:pointer;background:transparent;color:var(--g);
       border:1px solid var(--g2);transition:.15s}
button:hover{background:var(--g);color:#031008;box-shadow:0 0 16px rgba(0,255,156,.5)}
button.p{border-color:var(--amb);color:var(--amb)}
button.p:hover{background:var(--amb);color:#1a1000;box-shadow:0 0 16px rgba(255,176,32,.5)}
button:focus-visible,input:focus-visible,select:focus-visible{outline:2px solid var(--g);outline-offset:2px}

.hint{font-size:12px;color:var(--dim);margin-top:4px}
.opt{margin-top:16px}
.opt label{display:inline;font-weight:400;color:#8fb9a4;cursor:pointer}
.actions{margin-top:20px;display:flex;gap:10px;flex-wrap:wrap}

#msg{margin-top:16px;font-weight:700;color:var(--g2);word-break:break-all}
#out{overflow-x:auto}
table{width:100%;border-collapse:collapse;margin-top:18px;font-size:13px}
td,th{padding:7px 8px;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap}
th{color:var(--dim);font-weight:400;border-bottom:1px solid var(--g2)}
tr:hover td{background:rgba(0,255,156,.05)}
.done,.preview{color:var(--g)}
.skip{color:#3d5f4f}
.exists{color:var(--amb)}
@media(prefers-reduced-motion:reduce){#rain{display:none}*{animation:none!important;transition:none!important}}
</style>
</head>

<body>
<canvas id="rain"></canvas>
<div class="card">

<h1 data-t="SKU//RENAMER">SKU//RENAMER</h1>
<div class="sub">Rename images and videos by category, metal and plating.</div>

<label>Category</label>
<select id="category">
<option value="ring">Ring</option>
<option value="earring" selected>Earring</option>
<option value="necklace">Necklace</option>
<option value="pendant">Pendant</option>
</select>

<label>Plating</label>
<select id="plating">
<option value="normal" selected>Normal (YG / WG / RG)</option>
<option value="br">Black Rhodium (YGBR / WGBR / RGBR)</option>
<option value="wr">White Rhodium (YGWR / WGWR / RGWR)</option>
</select>

<label>Image Folder Path</label>
<div class="row">
    <input type="text" id="folder"
    placeholder="C:\\images\\CMR87137">
    <button onclick="browse()">Browse</button>
</div>

<label>New SKU</label>
<input type="text" id="sku" placeholder="NEWSKU123">
<div class="hint">
    If left blank, the source folder name will be used as the SKU.
</div>

<label>Output Folder Name</label>
<input type="text" id="outname" placeholder="NEWSKU123">
<div class="hint">
    By default, the output folder name will match the New SKU.
    You can change it if needed.
</div>

<div class="opt">
<label>
<input type="checkbox" id="inplace" onchange="toggle()">
 Rename files directly in the source folder without creating a new folder.
</label>
</div>

<div class="actions">
    <button class="p" onclick="run(true)">&gt; Preview</button>
    <button onclick="run(false)">&gt; Rename</button>
</div>

<div id="msg"></div>
<div id="out"></div>

<script>
/* matrix rain */
(() => {
    const c = document.getElementById('rain'), x = c.getContext('2d');
    let w, h, d;
    const ch = '01<>/[]=+*$%&'.split('');
    function size() {
        w = c.width = innerWidth; h = c.height = innerHeight;
        d = Array.from({length: Math.floor(w / 16)}, () => Math.random() * -50);
    }
    size(); addEventListener('resize', size);
    setInterval(() => {
        x.fillStyle = 'rgba(3,7,5,.1)'; x.fillRect(0, 0, w, h);
        x.fillStyle = '#00ff9c'; x.font = '14px monospace';
        d.forEach((y, i) => {
            x.fillText(ch[Math.random() * ch.length | 0], i * 16, y * 16);
            d[i] = (y * 16 > h && Math.random() > .97) ? 0 : y + 1;
        });
    }, 55);
})();

const $ = id => document.getElementById(id);
let outEdited = false;

$('outname').oninput = () => outEdited = true;

$('sku').oninput = () => {
    if (!outEdited) {
        $('outname').value = $('sku').value;
    }
};

function toggle() {
    $('outname').disabled = $('inplace').checked;
}

async function post(u, d) {
    const r = await fetch(u, {
        method: 'POST',
        body: JSON.stringify(d || {})
    });
    return r.json();
}

async function browse() {
    const r = await post('/browse');

    if (r.path) {
        $('folder').value = r.path;

        const n = r.path.split(/[\\\\/]/).pop();

        if (!$('sku').value) {
            $('sku').value = n;

            if (!outEdited) {
                $('outname').value = n;
            }
        }
    } else if (r.error) {
        $('msg').style.color = 'var(--red)';
        $('msg').textContent = 'Error: ' + r.error;
    }
}

async function run(dry) {
    $('msg').style.color = '';
    $('msg').textContent = 'Please wait...';
    $('out').innerHTML = '';

    try {
        const r = await post('/run', {
            folder: $('folder').value,
            sku: $('sku').value,
            out_name: $('outname').value,
            inplace: $('inplace').checked,
            dry,
            category: $('category').value,
            plating: $('plating').value
        });

        if (r.error) {
            $('msg').style.color = 'var(--red)';
            $('msg').textContent = 'ERROR: ' + r.error;
            return;
        }

        $('msg').textContent =
            (dry ? 'Preview: ' : 'Completed: ')
            + r.count + ' file(s) | SKU: '
            + r.sku + ' | Output: ' + r.out;

        let h = '<table><tr>'
            + '<th>Original File Name</th>'
            + '<th>New File Name</th>'
            + '<th>Status</th>'
            + '</tr>';

        r.rows.forEach(x => {
            const tr = document.createElement('tr');

            const oldCell = document.createElement('td');
            oldCell.textContent = x.old;

            const newCell = document.createElement('td');
            newCell.textContent = x.new;

            const statusCell = document.createElement('td');
            statusCell.textContent = x.status;
            statusCell.className = x.status;

            tr.append(oldCell, newCell, statusCell);

            h += tr.outerHTML;
        });

        $('out').innerHTML = h + '</table>';

    } catch (e) {
        $('msg').style.color = 'var(--red)';
        $('msg').textContent = 'ERROR: An error occurred: ' + e.message;
    }
}
</script>

</div>
</body>
</html>
"""


class Handler(BaseHTTPRequestHandler):

    def log_message(self, *a):
        pass

    def _send(self, body, ctype="application/json"):
        data = body.encode() if isinstance(body, str) else body

        self.send_response(200)
        self.send_header(
            "Content-Type",
            ctype + "; charset=utf-8",
        )
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        self._send(HTML, "text/html")

    def do_POST(self):
        try:
            n = int(self.headers.get("Content-Length", 0))
            d = json.loads(self.rfile.read(n) or b"{}")

            if self.path == "/browse":
                res = browse()

            elif self.path == "/run":
                res = process(
                    d.get("folder", ""),
                    d.get("sku", ""),
                    d.get("out_name", ""),
                    d.get("inplace", False),
                    d.get("dry", True),
                    d.get("category", "ring"),
                    d.get("plating", "normal"),
                )

            else:
                res = {"error": "Unknown request."}

            self._send(json.dumps(res))

        except Exception as e:
            self._send(json.dumps({
                "error": f"An error occurred: {str(e)}"
            }))


if __name__ == "__main__":
    server = HTTPServer(("127.0.0.1", PORT), Handler)
    url = f"http://localhost:{PORT}"

    print(
        f"App is running at: {url} "
        "(Press Ctrl+C to stop the server.)"
    )

    threading.Timer(
        1,
        lambda: webbrowser.open(url),
    ).start()

    try:
        server.serve_forever()

    except KeyboardInterrupt:
        print("App stopped.")