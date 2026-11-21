#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
runner.py - kisi bhi Flask tool ko diye gaye port par chalata hai.

Usage (dashboard khud call karta hai):  python runner.py <tool_file.py> <port>

Rules:
  1. Tool file me `app = Flask(...)` ho  -> wahi chalega  (tool ka __main__ block skip hota hai)
  2. Agar `app` nahi hai par HTML + browse() + process() hain (purana SKU Renamer),
     to runner khud Flask wrapper bana deta hai.
"""
import importlib.util
import os
import sys
from pathlib import Path


def load(path: Path):
    sys.path.insert(0, str(path.parent))
    os.chdir(path.parent)
    spec = importlib.util.spec_from_file_location(path.stem, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[path.stem] = mod
    spec.loader.exec_module(mod)
    return mod


def renamer_wrapper(mod):
    from flask import Flask, jsonify, request
    a = Flask("renamer_wrapper")

    @a.get("/")
    def _home():
        return mod.HTML

    @a.post("/browse")
    def _browse():
        return jsonify(mod.browse())

    @a.post("/run")
    def _run():
        d = request.get_json(force=True, silent=True) or {}
        try:
            res = mod.process(
                d.get("folder", ""), d.get("sku", ""), d.get("out_name", ""),
                d.get("inplace", False), d.get("dry", True),
                d.get("category", "ring"), d.get("plating", "normal"))
        except Exception as e:  # noqa: BLE001
            res = {"error": f"An error occurred: {e}"}
        return jsonify(res)

    return a


HUB = os.environ.get("HUB_URL", "http://127.0.0.1:5000")
THEME_FILE = Path(__file__).resolve().parent / "hub_theme.css"
BACK = ('<a id="hub-back" href="%s" style="position:fixed;top:12px;left:12px;z-index:99999;'
        'font:13px Consolas,monospace;color:#00ff9c;background:#030705;border:1px solid #00b36e;'
        'padding:6px 12px;text-decoration:none;box-shadow:0 0 12px rgba(0,255,156,.25)" '
        'onmouseover="this.style.background=\'#00ff9c\';this.style.color=\'#031008\'" '
        'onmouseout="this.style.background=\'#030705\';this.style.color=\'#00ff9c\'">'
        '&larr; HUB</a>') % HUB


def hub_integrate(flask_app):
    """Har Flask tool me: '< HUB' back button + /__hub/theme.css (tool ke code me change nahi)."""
    from flask import Response
    try:
        css = THEME_FILE.read_text(encoding="utf-8") if THEME_FILE.exists() else ""
        flask_app.add_url_rule("/__hub/theme.css", "hub_theme_css",
                               lambda: Response(css, mimetype="text/css"))

        @flask_app.after_request
        def _hub_inject(resp):
            try:
                if resp.mimetype == "text/html" and resp.status_code == 200 and not resp.direct_passthrough:
                    original = resp.get_data(as_text=True)
                    html = original
                    head = html.lower().rfind("</head>")
                    if head != -1 and 'id="hub-theme"' not in html:
                        html = (html[:head]
                                + '<link id="hub-theme" rel="stylesheet" href="/__hub/theme.css">'
                                + html[head:])
                    i = html.rfind("</body>")
                    if i != -1 and 'id="hub-back"' not in html:
                        html = html[:i] + BACK + html[i:]
                    if html != original:
                        resp.set_data(html)
            except Exception:  # noqa: BLE001
                pass
            return resp
    except Exception as e:  # noqa: BLE001
        print(f"[runner] hub integration skipped: {e}", flush=True)


def main():
    if len(sys.argv) < 3:
        sys.exit("usage: python runner.py <tool_file.py> <port>")
    path, port = Path(sys.argv[1]).resolve(), int(sys.argv[2])
    mod = load(path)
    flask_app = getattr(mod, "app", None)
    if flask_app is None and all(hasattr(mod, n) for n in ("HTML", "browse", "process")):
        flask_app = renamer_wrapper(mod)
    if flask_app is None or not hasattr(flask_app, "run"):
        sys.exit(f"ERROR: {path.name} me Flask object `app` nahi mila "
                 f"(app = Flask(__name__) hona chahiye).")
    hub_integrate(flask_app)
    print(f"[runner] {path.name} -> http://127.0.0.1:{port}", flush=True)
    flask_app.run(host="127.0.0.1", port=port, debug=False, threaded=True)


if __name__ == "__main__":
    main()
