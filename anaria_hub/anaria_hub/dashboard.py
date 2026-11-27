#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ANARIA HUB - Tools Dashboard
Run:  python dashboard.py        ->  http://127.0.0.1:5000

Har tool  tools/<folder>/  me rehta hai aur apni tool.json se register hota hai.
Dashboard har tool ko ALAG process + ALAG port par chalata hai, isliye:
  * tools ke code me koi change nahi karna padta
  * ek tool crash ho to baaki chalte rehte hain
  * naya tool = folder + tool.json (ya add_tool.py)
"""
import argparse
import atexit
import json
import os
import re
import socket
import subprocess
import sys
import threading
import time
import webbrowser
from pathlib import Path

from flask import Flask, jsonify, abort, send_from_directory, Response

BASE = Path(__file__).resolve().parent
TOOLS_DIR = BASE / "tools"
LOGS_DIR = BASE / "logs"
LOGS_DIR.mkdir(exist_ok=True)
TOOLS_DIR.mkdir(exist_ok=True)

FIRST_TOOL_PORT = 5101
DASH_PORT = 5000
HUB_URL = "http://127.0.0.1:5000"   # main me update hota hai
PROCS = {}                    # slug -> Popen (sirf wo jo dashboard ne start kiye)
RUNTIME_PORTS = {}            # slug -> alternate port when configured port is occupied
LOCK = threading.Lock()

app = Flask("anaria_hub")


# ------------------------------------------------------------------ helpers
def port_open(port):
    with socket.socket() as s:
        s.settimeout(0.3)
        return s.connect_ex(("127.0.0.1", port)) == 0


def next_available_port(reserved):
    port = max(reserved | {FIRST_TOOL_PORT}) + 1
    while port in reserved or port_open(port):
        port += 1
    return port


BROKEN = []        # tools jo load nahi ho paye (UI me red card dikhta hai)


def _guess_entry(folder):
    pys = sorted(f for f in folder.glob("*.py") if not f.name.startswith("_"))
    for pref in ("app.py", "main.py"):
        if (folder / pref).exists():
            return pref
    return pys[0].name if pys else None


def discover():
    """tools/<folder>/tool.json padhta hai. tool.json na ho to folder ki .py file se auto-register."""
    global BROKEN
    tools, used, broken, slugs = [], set(), [], set()
    folders = sorted(p for p in TOOLS_DIR.iterdir()
                     if p.is_dir() and not p.name.startswith((".", "_")) and p.name != "__pycache__")
    for folder in folders:
        mf = folder / "tool.json"
        d = {}
        if mf.exists():
            try:
                d = json.loads(mf.read_text(encoding="utf-8-sig"))     # BOM safe
                if not isinstance(d, dict):
                    raise ValueError("tool.json must be a JSON object { ... }")
            except Exception as e:  # noqa: BLE001
                broken.append({"folder": folder.name, "error": f"tool.json invalid: {e}"})
                print(f"  [broken] {folder.name}: {e}")
                continue
        elif _guess_entry(folder) is None:
            continue                                                    # khali folder
        if d.get("enabled", True) is False:
            continue
        slug = re.sub(r"[^A-Za-z0-9_-]+", "_", folder.name).strip("_") or "tool"
        while slug in slugs:
            slug += "_"
        slugs.add(slug)
        d.update(slug=slug, dir=folder)
        d.setdefault("name", folder.name.replace("_", " ").title())
        d.setdefault("description", "")
        d.setdefault("icon", "⚙")
        d.setdefault("tag", "TOOL")
        d.setdefault("entry", _guess_entry(folder) or "app.py")
        if not (folder / d["entry"]).exists() and _guess_entry(folder):
            d["entry"] = _guess_entry(folder)                           # galat entry naam -> auto
        if "type" not in d:
            try:
                src = (folder / d["entry"]).read_text(encoding="utf-8", errors="ignore")
            except Exception:  # noqa: BLE001
                src = ""
            d["type"] = "streamlit" if ("import streamlit" in src and "Flask(" not in src) else "flask"
        if d.get("port"):
            used.add(int(d["port"]))
        tools.append(d)
    nxt = FIRST_TOOL_PORT
    for d in tools:
        if not d.get("port"):
            while nxt in used:
                nxt += 1
            d["port"] = nxt
            used.add(nxt)
    claimed = set()
    for d in tools:
        slug = d["slug"]
        configured = int(d["port"])
        proc = PROCS.get(slug)
        runtime = RUNTIME_PORTS.get(slug)
        if proc and proc.poll() is None:
            port = runtime or configured
        elif runtime and runtime not in claimed and not port_open(runtime):
            port = runtime
        elif configured not in claimed and not port_open(configured):
            port = configured
        else:
            port = next_available_port(used | claimed)
            RUNTIME_PORTS[slug] = port
        d["port"] = port
        claimed.add(port)
        used.add(port)
    BROKEN = broken
    return tools


def get_tool(slug):
    for t in discover():
        if t["slug"] == slug:
            return t
    abort(404)


def public(t):
    p = PROCS.get(t["slug"])
    return {
        "slug": t["slug"], "name": t["name"], "description": t["description"],
        "icon": t["icon"], "tag": t["tag"], "type": t["type"], "port": int(t["port"]),
        "running": port_open(int(t["port"])),
        "managed": bool(p and p.poll() is None),
    }


def start_tool(t):
    port = int(t["port"])
    proc = PROCS.get(t["slug"])
    if proc and proc.poll() is None:
        return True, "already running"
    if port_open(port):
        t["port"] = int(get_tool(t["slug"])["port"])
        port = int(t["port"])
        if port_open(port):
            port = next_available_port({int(tool["port"]) for tool in discover()})
            RUNTIME_PORTS[t["slug"]] = port
            t["port"] = port
    entry = t["dir"] / t["entry"]
    if not entry.exists():
        return False, f"{t['entry']} not found in tools/{t['slug']}/"
    if t["type"] == "streamlit":
        cmd = [sys.executable, "-m", "streamlit", "run", str(entry),
               "--server.port", str(port), "--server.headless", "true",
               "--browser.gatherUsageStats", "false",
               "--theme.base", "dark", "--theme.primaryColor", "#00ff9c",
               "--theme.backgroundColor", "#030705",
               "--theme.secondaryBackgroundColor", "#07120d",
               "--theme.textColor", "#d6ffe9", "--theme.font", "monospace"]
        wait = 60
    else:
        cmd = [sys.executable, str(BASE / "runner.py"), str(entry), str(port)]
        wait = 25
    env = {**os.environ, "HUB_URL": HUB_URL, "PYTHONUNBUFFERED": "1", "PYTHONIOENCODING": "utf-8"}
    with LOCK:
        log = open(LOGS_DIR / f"{t['slug']}.log", "w", encoding="utf-8")
        proc = subprocess.Popen(cmd, cwd=str(t["dir"]), stdout=log,
                                stderr=subprocess.STDOUT, env=env)
        PROCS[t["slug"]] = proc
    for _ in range(wait * 2):
        if proc.poll() is not None:
            return False, "Tool crash ho gaya - LOGS dekho"
        if port_open(port):
            return True, "started"
        time.sleep(0.5)
    return False, "Timeout - tool start nahi hua (LOGS dekho)"


def stop_tool(t):
    p = PROCS.pop(t["slug"], None)
    if p and p.poll() is None:
        p.terminate()
        try:
            p.wait(5)
        except subprocess.TimeoutExpired:
            p.kill()
        return True
    return False


def stop_all():
    for p in list(PROCS.values()):
        if p.poll() is None:
            p.terminate()


atexit.register(stop_all)

# ------------------------------------------------------------------ routes
@app.get("/")
def home():
    return send_from_directory(BASE / "templates", "index.html")


@app.get("/api/tools")
def api_tools():
    tools = [public(t) for t in discover()]
    return jsonify(tools=tools, broken=BROKEN)


@app.post("/api/start/<slug>")
def api_start(slug):
    tool = get_tool(slug)
    ok, msg = start_tool(tool)
    return jsonify(ok=ok, message=msg, port=int(tool["port"])), (200 if ok else 500)


@app.post("/api/stop/<slug>")
def api_stop(slug):
    return jsonify(ok=stop_tool(get_tool(slug)))


@app.get("/api/logs/<slug>")
def api_logs(slug):
    get_tool(slug)
    f = LOGS_DIR / f"{slug}.log"
    txt = f.read_text(encoding="utf-8", errors="ignore") if f.exists() else "(no logs yet)"
    return Response("\n".join(txt.splitlines()[-60:]), mimetype="text/plain")


LAUNCH = """<!doctype html><meta charset=utf-8><title>Booting...</title>
<body style="margin:0;background:#040806;color:#00ff9c;font:15px/1.7 Consolas,monospace;padding:40px">
<div id=o>&gt; booting __NAME__ on port __PORT__ <span id=d>.</span></div>
<script>
let n=0;setInterval(()=>d.textContent='.'.repeat(n++%4+1),300);
let targetPort=__PORT__;
fetch('/api/start/__SLUG__',{method:'POST'}).then(r=>r.json()).then(j=>{
 if(j.ok){o.innerHTML+='<br>&gt; online. redirecting...';location.replace('http://127.0.0.1:'+(j.port||targetPort)+'/')}
 else{o.innerHTML+='<br><span style="color:#ff4d6d">&gt; ERROR: '+j.message+'</span><br><a style="color:#00ff9c" href="/">&lt; back to hub</a>'}
}).catch(e=>o.innerHTML+='<br>&gt; request failed');
</script>"""


@app.get("/launch/<slug>")
def launch(slug):
    t = get_tool(slug)
    html = (LAUNCH.replace("__NAME__", re.sub(r"[^\w .-]", "", t["name"]))
            .replace("__PORT__", str(t["port"])).replace("__SLUG__", slug))
    return Response(html, mimetype="text/html")


# ------------------------------------------------------------------ main
if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=DASH_PORT)
    ap.add_argument("--no-browser", action="store_true")
    a = ap.parse_args()
    url = f"http://127.0.0.1:{a.port}"
    HUB_URL = url
    found = discover()
    print(f"\n  ANARIA HUB -> {url}   ({len(found)} tools found)")
    for t in found:
        print(f"   - {t['name']:<28} port {t['port']}  [{t['type']}]")
    print("\n  Press Ctrl+C to stop (saare tools bhi band ho jayenge).\n")
    if not a.no_browser:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try:
        app.run(host="127.0.0.1", port=a.port, debug=False, threaded=True)
    finally:
        stop_all()
