# Anaria Hub
Run: `python dashboard.py` (ya run.bat) -> http://127.0.0.1:5000

## Tool me code paste karna
`tools/<folder>/<entry file>` ko apne code se replace karo. Flask tools me `app = Flask(__name__)` zaroori hai.

## Naya tool add karna
    python add_tool.py "My Tool" --from C:/path/my_tool.py --desc "..." --icon 🧰 --tag UTIL
ya manually `tools/my_tool/` + `tool.json` banao. Streamlit ke liye `"type": "streamlit"`.
Dashboard page refresh karo - restart nahi chahiye.
