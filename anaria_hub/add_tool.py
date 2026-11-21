#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
add_tool.py - naya tool dashboard me add karo.

Examples:
  # 1) Khali starter tool banao
  python add_tool.py "PDF Merger" --desc "Merge PDFs" --icon 📄 --tag PDF

  # 2) Apni existing .py file import karo (copy ho jayegi)
  python add_tool.py "Price Checker" --from C:/work/price_checker.py --desc "Check prices"

  # 3) Streamlit tool
  python add_tool.py "OCR Lab" --type streamlit --from C:/work/ocr_app.py
"""
import argparse
import json
import re
import shutil
from pathlib import Path

BASE = Path(__file__).resolve().parent
TOOLS = BASE / "tools"

FLASK_STARTER = '''"""{name} - starter. Is poori file ko apne code se replace kar do.
Zaroori: file me `app = Flask(__name__)` hona chahiye."""
from flask import Flask

app = Flask(__name__)


@app.get("/")
def home():
    return "<h1 style='font-family:monospace'>{name}</h1><p>Paste your code in {entry}</p>"


if __name__ == "__main__":
    app.run(host="127.0.0.1", port={port})
'''

STREAMLIT_STARTER = '''import streamlit as st

st.title("{name}")
st.write("Paste your code in {entry}")
'''


def slugify(s):
    return re.sub(r"[^a-z0-9]+", "_", s.lower()).strip("_") or "tool"


def next_port():
    ports = []
    for mf in TOOLS.glob("*/tool.json"):
        try:
            ports.append(int(json.loads(mf.read_text(encoding="utf-8")).get("port", 0)))
        except Exception:  # noqa: BLE001
            pass
    return max([5100] + ports) + 1


def main():
    ap = argparse.ArgumentParser(description="Add a tool to Anaria Hub")
    ap.add_argument("name")
    ap.add_argument("--desc", default="")
    ap.add_argument("--icon", default="⚙")
    ap.add_argument("--tag", default="TOOL")
    ap.add_argument("--type", choices=["flask", "streamlit"], default="flask")
    ap.add_argument("--from", dest="src", help="existing .py file to import")
    ap.add_argument("--port", type=int)
    a = ap.parse_args()

    slug = slugify(a.name)
    folder = TOOLS / slug
    if (folder / "tool.json").exists():
        raise SystemExit(f"tools/{slug} already exists.")
    folder.mkdir(parents=True, exist_ok=True)
    port = a.port or next_port()

    if a.src:
        src = Path(a.src).expanduser().resolve()
        if not src.exists():
            raise SystemExit(f"File not found: {src}")
        entry = src.name
        shutil.copy2(src, folder / entry)
        for extra in ("requirements.txt",):          # saath me requirements ho to copy
            if (src.parent / extra).exists():
                shutil.copy2(src.parent / extra, folder / extra)
    else:
        entry = "app.py" if a.type == "flask" else "streamlit_app.py"
        tpl = FLASK_STARTER if a.type == "flask" else STREAMLIT_STARTER
        (folder / entry).write_text(tpl.format(name=a.name, entry=entry, port=port),
                                    encoding="utf-8")

    manifest = {"name": a.name, "description": a.desc, "icon": a.icon, "tag": a.tag,
                "type": a.type, "entry": entry, "port": port}
    (folder / "tool.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False),
                                      encoding="utf-8")
    print(f"Tool added: tools/{slug}/  (entry: {entry}, port: {port})")
    print("Dashboard refresh karo - naya tool dikh jayega (restart ki zaroorat nahi).")


if __name__ == "__main__":
    main()
