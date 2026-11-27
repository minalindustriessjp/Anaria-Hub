# """Split Excel and CSV sheets using rules or the unique values in a column."""

# import io
# import re
# import threading
# import time
# import uuid

# import pandas as pd
# from flask import Flask, jsonify, render_template_string, request, send_file

# OPERATORS = [
#     "contains", "not contains",
#     "equals", "not equals",
#     "starts with", "ends with",
#     "is empty", "is not empty",
#     "regex",
# ]
# ALLOWED_EXTENSIONS = (".csv", ".txt", ".xlsx", ".xlsm", ".xls")
# MAX_SESSION_AGE = 6 * 60 * 60

# app = Flask(__name__)
# app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024
# SESSIONS = {}
# SESSIONS_LOCK = threading.Lock()


# def is_csv(filename):
#     return filename.lower().endswith((".csv", ".txt"))


# def read_csv_any(content):
#     for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
#         try:
#             return pd.read_csv(
#                 io.BytesIO(content),
#                 dtype=str,
#                 keep_default_na=False,
#                 encoding=encoding,
#             )
#         except UnicodeDecodeError:
#             continue
#     raise ValueError("CSV encoding read nahi ho payi")


# def get_sheet_names(filename, content):
#     if is_csv(filename):
#         return ["CSV"]
#     with pd.ExcelFile(io.BytesIO(content)) as workbook:
#         return workbook.sheet_names


# def read_table(content, filename, sheet):
#     if is_csv(filename):
#         df = read_csv_any(content)
#     else:
#         df = pd.read_excel(
#             io.BytesIO(content),
#             sheet_name=sheet,
#             dtype=str,
#             keep_default_na=False,
#         )
#     df.columns = [str(column) for column in df.columns]
#     return df


# def cond_mask(series, op, value, ignore_case):
#     values = series.astype(str).str.strip()
#     if op == "is empty":
#         return values == ""
#     if op == "is not empty":
#         return values != ""
#     if op == "regex":
#         return values.str.contains(value, case=not ignore_case, regex=True, na=False)

#     # Separate values use OR, e.g. "14K Silver|Gold Over Silver".
#     alternatives = [item.strip() for item in value.split("|") if item.strip()]
#     if not alternatives:
#         return pd.Series(False, index=values.index)
#     compared = values.str.lower() if ignore_case else values
#     if ignore_case:
#         alternatives = [item.lower() for item in alternatives]

#     base_operator = op[4:] if op.startswith("not ") else op
#     result = pd.Series(False, index=values.index)
#     for item in alternatives:
#         if base_operator == "equals":
#             result |= compared == item
#         elif base_operator == "contains":
#             result |= compared.str.contains(item, regex=False)
#         elif base_operator == "starts with":
#             result |= compared.str.startswith(item)
#         elif base_operator == "ends with":
#             result |= compared.str.endswith(item)
#     return ~result if op.startswith("not ") else result


# def variation_mask(df, group_col):
#     """True for repeated non-blank group values."""
#     groups = df[group_col].astype(str).str.strip()
#     counts = groups.map(groups.value_counts())
#     return (counts > 1) & (groups != "")


# def rule_mask(df, rule, ignore_case, group_col):
#     mask = pd.Series(True, index=df.index)
#     for column, operator, value in rule["conds"]:
#         mask &= cond_mask(df[column], operator, value, ignore_case)
#     if rule["variation"] != 0:
#         if not group_col:
#             raise ValueError("Select a variation group column to use the variation filter.")
#         has_variation = variation_mask(df, group_col)
#         mask &= has_variation if rule["variation"] == 2 else ~has_variation
#     return mask


# def describe_rule(rule):
#     parts = [
#         f"{column} {operator} '{value}'"
#         if operator not in ("is empty", "is not empty")
#         else f"{column} {operator}"
#         for column, operator, value in rule["conds"]
#     ]
#     if rule["variation"] == 1:
#         parts.append("BINA variation")
#     elif rule["variation"] == 2:
#         parts.append("variation WALE")
#     return " AND ".join(parts) if parts else "(sab rows)"


# def apply_rules(df, rules, ignore_case, group_col, allow_overlap, want_others):
#     used = pd.Series(False, index=df.index)
#     results = []
#     for rule in rules:
#         mask = rule_mask(df, rule, ignore_case, group_col)
#         output_mask = mask if allow_overlap else (mask & ~used)
#         results.append((rule["name"], df[output_mask], describe_rule(rule)))
#         used |= mask
#     if want_others:
#         results.append(("Others (kisi rule me nahi)", df[~used], "Kisi bhi rule se match nahi hue"))
#     return results


# def safe_sheet_name(name, taken):
#     name = re.sub(r"[\[\]:*?/\\]", "-", str(name)).strip() or "Sheet"
#     name = name[:31]
#     base, number = name, 2
#     while name.lower() in taken:
#         suffix = f"_{number}"
#         name = base[: 31 - len(suffix)] + suffix
#         number += 1
#     taken.add(name.lower())
#     return name


# def export_results(results, source_info, total_rows):
#     taken = {"summary"}
#     summary_rows = []
#     sheet_data = []
#     for name, df, description in results:
#         sheet_name = safe_sheet_name(name, taken)
#         sheet_data.append((sheet_name, df))
#         summary_rows.append(
#             {"Sheet": sheet_name, "Rows": len(df), "Rule / Condition": description}
#         )
#     summary = pd.DataFrame(summary_rows, columns=["Sheet", "Rows", "Rule / Condition"])
#     summary.loc[len(summary)] = ["(Source)", total_rows, source_info]

#     output = io.BytesIO()
#     with pd.ExcelWriter(output, engine="openpyxl") as writer:
#         summary.to_excel(writer, sheet_name="Summary", index=False)
#         for sheet_name, df in sheet_data:
#             (df if len(df.columns) else pd.DataFrame()).to_excel(
#                 writer, sheet_name=sheet_name, index=False
#             )
#         for worksheet in writer.book.worksheets:
#             for column in worksheet.columns:
#                 width = max(
#                     (len(str(cell.value)) if cell.value is not None else 0)
#                     for cell in column[:200]
#                 )
#                 worksheet.column_dimensions[column[0].column_letter].width = min(
#                     max(width + 2, 10), 60
#                 )
#             worksheet.freeze_panes = "A2"
#     return output.getvalue()


# def cleanup_sessions():
#     cutoff = time.time() - MAX_SESSION_AGE
#     with SESSIONS_LOCK:
#         expired = [
#             session_id
#             for session_id, state in SESSIONS.items()
#             if state["created_at"] < cutoff
#         ]
#         for session_id in expired:
#             del SESSIONS[session_id]


# def get_session(session_id):
#     try:
#         uuid.UUID(str(session_id))
#     except (ValueError, TypeError, AttributeError) as error:
#         raise ValueError("Please upload a file and select a sheet again.") from error
#     with SESSIONS_LOCK:
#         state = SESSIONS.get(session_id)
#     if state is None or time.time() - state["created_at"] > MAX_SESSION_AGE:
#         with SESSIONS_LOCK:
#             SESSIONS.pop(session_id, None)
#         raise ValueError("This upload session has expired. Please upload the file again.")
#     return state


# def json_payload():
#     payload = request.get_json(silent=True)
#     if not isinstance(payload, dict):
#         raise ValueError("Invalid request data.")
#     return payload


# def get_loaded_session(payload):
#     state = get_session(payload.get("sid"))
#     if state.get("df") is None:
#         raise ValueError("Select a sheet and load it before continuing.")
#     return state


# def build_rule_results(payload, state):
#     df = state["df"]
#     columns = set(df.columns)
#     ignore_case = payload.get("ignore_case", True)
#     allow_overlap = payload.get("allow_overlap", True)
#     want_others = payload.get("want_others", True)
#     if not all(isinstance(value, bool) for value in (ignore_case, allow_overlap, want_others)):
#         raise ValueError("Invalid matching options.")

#     rules = payload.get("rules")
#     if not isinstance(rules, list) or not rules:
#         raise ValueError("Add at least one rule first.")

#     clean_rules = []
#     for rule in rules:
#         if not isinstance(rule, dict):
#             raise ValueError("Invalid rule data.")
#         name = rule.get("name")
#         if not isinstance(name, str) or not name.strip():
#             raise ValueError("Every rule needs a sheet name.")
#         conditions = rule.get("conds")
#         if not isinstance(conditions, list) or len(conditions) > 3:
#             raise ValueError("A rule can contain up to three conditions.")
#         clean_conditions = []
#         for condition in conditions:
#             if not isinstance(condition, (list, tuple)) or len(condition) != 3:
#                 raise ValueError("Invalid rule condition.")
#             column, operator, value = condition
#             if (
#                 not isinstance(column, str)
#                 or not isinstance(operator, str)
#                 or not isinstance(value, str)
#                 or column not in columns
#                 or operator not in OPERATORS
#             ):
#                 raise ValueError("A rule uses an invalid column or operator.")
#             if operator not in ("is empty", "is not empty") and not value.strip():
#                 raise ValueError(f"Enter a value for the {column} condition.")
#             if operator == "regex":
#                 try:
#                     flags = re.IGNORECASE if ignore_case else 0
#                     re.compile(value, flags)
#                 except re.error as error:
#                     raise ValueError(f"Invalid regular expression: {error}") from error
#             clean_conditions.append((column, operator, value.strip()))
#         variation = rule.get("variation", 0)
#         if type(variation) is not int or variation not in (0, 1, 2):
#             raise ValueError("Invalid variation filter.")
#         if not clean_conditions and variation == 0:
#             raise ValueError(f"Add a condition or variation filter to '{name.strip()}'.")
#         clean_rules.append(
#             {"name": name.strip(), "conds": clean_conditions, "variation": variation}
#         )

#     group_column = payload.get("group_col", "")
#     if group_column is None:
#         group_column = ""
#     if not isinstance(group_column, str) or (
#         group_column and group_column not in columns
#     ):
#         raise ValueError("Select a valid variation group column.")
#     if any(rule["variation"] for rule in clean_rules) and not group_column:
#         raise ValueError("Select a variation group column before using the variation filter.")

#     results = apply_rules(
#         df, clean_rules, ignore_case, group_column, allow_overlap, want_others
#     )
#     return results


# def workbook_response(output, filename, sheet_count):
#     response = send_file(
#         io.BytesIO(output),
#         as_attachment=True,
#         download_name=filename,
#         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
#     )
#     response.headers["X-Sheet-Count"] = str(sheet_count)
#     return response


# @app.get("/")
# def index():
#     return render_template_string(PAGE)


# @app.post("/inspect")
# def inspect():
#     uploaded = request.files.get("file")
#     if uploaded is None or not uploaded.filename:
#         return jsonify(error="Please choose an Excel or CSV file."), 400
#     filename = uploaded.filename
#     if not filename.lower().endswith(ALLOWED_EXTENSIONS):
#         return jsonify(error="Supported formats: XLS, XLSX, XLSM, CSV, and TXT."), 400
#     content = uploaded.read()
#     if not content:
#         return jsonify(error="The uploaded file is empty."), 400

#     try:
#         sheets = get_sheet_names(filename, content)
#         if not sheets:
#             raise ValueError("The uploaded workbook does not contain any sheets.")
#     except Exception as error:
#         app.logger.exception("Could not inspect uploaded file")
#         return jsonify(error=f"Could not read the file: {error}"), 400

#     cleanup_sessions()
#     session_id = str(uuid.uuid4())
#     with SESSIONS_LOCK:
#         SESSIONS[session_id] = {
#             "created_at": time.time(),
#             "filename": filename,
#             "content": content,
#             "sheets": sheets,
#             "sheet": None,
#             "df": None,
#         }
#     return jsonify(sid=session_id, filename=filename, sheets=sheets)


# @app.post("/load")
# def load():
#     try:
#         payload = json_payload()
#         state = get_session(payload.get("sid"))
#         sheet = payload.get("sheet")
#         if not isinstance(sheet, str) or sheet not in state["sheets"]:
#             raise ValueError("Select a valid sheet.")
#         with SESSIONS_LOCK:
#             state["sheet"] = sheet
#             state["df"] = None
#         df = read_table(state["content"], state["filename"], sheet)
#         if len(df.columns) == 0:
#             raise ValueError("The selected sheet does not contain any column headers.")
#         with SESSIONS_LOCK:
#             state["df"] = df
#     except ValueError as error:
#         return jsonify(error=str(error)), 400
#     except Exception as error:
#         app.logger.exception("Could not load selected sheet")
#         return jsonify(error=f"Could not read the selected sheet: {error}"), 400
#     return jsonify(columns=list(df.columns), rows=len(df), sheet=sheet)


# @app.post("/preview")
# def preview():
#     try:
#         payload = json_payload()
#         state = get_loaded_session(payload)
#         results = build_rule_results(payload, state)
#     except ValueError as error:
#         return jsonify(error=str(error)), 400
#     except Exception as error:
#         app.logger.exception("Could not preview split rules")
#         return jsonify(error=f"Could not preview the rules: {error}"), 400
#     return jsonify(
#         total_rows=len(state["df"]),
#         results=[
#             {"name": name, "rows": len(df), "condition": description}
#             for name, df, description in results
#         ],
#     )


# @app.post("/export")
# def export():
#     try:
#         payload = json_payload()
#         state = get_loaded_session(payload)
#         results = build_rule_results(payload, state)
#         output = export_results(
#             results, f"{state['filename']} [{state['sheet']}]", len(state["df"])
#         )
#     except ValueError as error:
#         return jsonify(error=str(error)), 400
#     except Exception as error:
#         app.logger.exception("Could not export split rules")
#         return jsonify(error=f"Could not export the results: {error}"), 400
#     return workbook_response(output, "data_split_result.xlsx", len(results))


# @app.post("/split")
# def split():
#     try:
#         payload = json_payload()
#         state = get_loaded_session(payload)
#         column = payload.get("column")
#         if not isinstance(column, str) or column not in state["df"].columns:
#             raise ValueError("Select a valid column to split by.")
#         allow_many = payload.get("allow_many", False)
#         if not isinstance(allow_many, bool):
#             raise ValueError("Invalid split options.")
#         keys = state["df"][column].astype(str).str.strip()
#         unique_values = keys.unique()
#         if len(unique_values) > 100 and not allow_many:
#             return jsonify(
#                 error=f"'{column}' has {len(unique_values)} unique values. This will create many worksheets.",
#                 confirm_required=True,
#                 unique_count=len(unique_values),
#             ), 409
#         results = []
#         for value in unique_values:
#             label = value if value else "(blank)"
#             results.append(
#                 (label, state["df"][keys == value], f"{column} = '{label}'")
#             )
#         output = export_results(
#             results, f"{state['filename']} [{state['sheet']}]", len(state["df"])
#         )
#     except ValueError as error:
#         return jsonify(error=str(error)), 400
#     except Exception as error:
#         app.logger.exception("Could not split by column")
#         return jsonify(error=f"Could not split the file: {error}"), 400
#     return workbook_response(output, "data_split_by_column.xlsx", len(results))


# PAGE = r"""
# <!doctype html>
# <html lang="en">
# <head>
# <meta charset="utf-8">
# <meta name="viewport" content="width=device-width, initial-scale=1">
# <title>Data Splitter // Anaria Hub</title>
# <style>
#   :root{--bg:#030705;--card:#07120d;--ink:#d6ffe9;--muted:#4c7a66;--brand:#00ff9c;--brand2:#00b36e;--bad:#ff4d6d;--line:#12402c}
#   *{box-sizing:border-box}
#   html,body{margin:0;min-height:100%;background:var(--bg);color:var(--ink)}
#   body{font:14px/1.6 "Cascadia Mono",Consolas,"Courier New",monospace;overflow-x:hidden}
#   body::after{content:"";position:fixed;inset:0;z-index:5;pointer-events:none;background:repeating-linear-gradient(0deg,rgba(0,0,0,.16) 0 1px,transparent 1px 3px)}
#   header,main{position:relative;z-index:1;max-width:1120px;margin:0 auto}
#   header{padding:30px 20px 10px;color:var(--brand)}
#   header h1{margin:0;font-size:clamp(26px,5vw,40px);letter-spacing:.04em;text-shadow:0 0 16px rgba(0,255,156,.45)}
#   header p{margin:5px 0 0;color:var(--muted)}
#   header p::before{content:"> ";color:var(--brand)}
#   main{padding:10px 20px 48px}
#   .card{background:rgba(7,18,13,.94);border:1px solid var(--line);padding:20px;margin-bottom:16px}
#   .card:hover{border-color:var(--brand2)}
#   .card h2{margin:0 0 14px;font-size:16px;color:var(--brand)}
#   .step{display:inline-block;width:24px;height:24px;margin-right:8px;border:1px solid var(--brand2);border-radius:50%;color:var(--brand);text-align:center;line-height:22px}
#   .grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}
#   label{display:block;margin:10px 0 4px;color:var(--muted);font-size:13px}
#   input[type=file],input[type=text],select{width:100%;padding:9px;border:1px solid var(--line);font:inherit;color:var(--brand);background:#04100a}
#   input:focus,select:focus,button:focus-visible{outline:2px solid var(--brand);outline-offset:2px}
#   input[type=checkbox]{accent-color:var(--brand)}
#   button{padding:9px 15px;border:1px solid var(--brand2);background:transparent;color:var(--brand);font:inherit;cursor:pointer;transition:.15s}
#   button:hover:not(:disabled){background:var(--brand);color:#031008;box-shadow:0 0 14px rgba(0,255,156,.35)}
#   button:disabled{opacity:.5;cursor:not-allowed}
#   .row{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
#   .msg{display:none;margin-top:12px;padding:10px 12px;border:1px solid var(--line);font-size:13px}
#   .msg.err{display:block;border-color:var(--bad);color:var(--bad);background:rgba(255,77,109,.08)}
#   .msg.ok{display:block;border-color:var(--brand2);color:var(--brand);background:rgba(0,255,156,.06)}
#   .hidden{display:none!important}
#   .meta,.hint{color:var(--muted);font-size:12px}
#   .hint{margin:6px 0 12px}
#   .condition-row{display:grid;grid-template-columns:minmax(120px,1fr) minmax(125px,.8fr) minmax(150px,1.4fr);gap:10px;align-items:center;margin:8px 0}
#   .condition-row .meta{color:var(--muted)}
#   .options{display:grid;gap:8px;margin:12px 0}
#   .options label{display:flex;gap:8px;align-items:center;margin:0;color:var(--ink)}
#   .rules,.result-table{width:100%;border-collapse:collapse;font-size:13px;margin-top:12px}
#   .rules th,.rules td,.result-table th,.result-table td{padding:8px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
#   .rules th,.result-table th{color:var(--muted);font-size:12px}
#   .rules td:first-child{overflow-wrap:anywhere}
#   .rules button{padding:4px 8px}
#   .spacer{margin-top:14px}
#   @media(max-width:700px){.grid{grid-template-columns:1fr}.condition-row{grid-template-columns:1fr}.condition-row .meta{display:none}main{padding:0 12px 32px}header{padding:24px 12px 10px}.card{padding:16px}}
#   @media(prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}
# </style>
# </head>
# <body>
# <header><h1>DATA//SPLITTER</h1><p>Divide Excel or CSV data into rule-based sheets or split it by unique column values.</p></header>
# <main>
#   <section class="card">
#     <h2><span class="step">1</span>Upload a file</h2>
#     <div class="grid">
#       <div><label for="fileInput">Excel / CSV file</label><input id="fileInput" type="file" accept=".xlsx,.xlsm,.xls,.csv,.txt"></div>
#       <div><label for="sheetSelect">Sheet / tab</label><select id="sheetSelect" disabled><option value="">Upload a file first</option></select></div>
#     </div>
#     <p class="hint">Supported: XLS, XLSX, XLSM, CSV, TXT. Maximum file size: 100 MB.</p>
#     <div class="row"><button id="inspectBtn" type="button">Inspect file</button><button id="loadBtn" type="button" disabled>Load selected sheet</button><span id="fileInfo" class="meta"></span></div>
#     <div id="uploadMessage" class="msg" role="status" aria-live="polite"></div>
#   </section>

#   <section id="workSection" class="hidden">
#     <div class="card">
#       <h2><span class="step">2</span>Configure sheet and variation group</h2>
#       <div class="grid">
#         <div><label for="groupColumn">Variation group column</label><select id="groupColumn"></select><p class="hint">Repeated values in this column are treated as product variations; blank values are treated as single products.</p></div>
#         <div><div id="sheetInfo" class="meta spacer"></div></div>
#       </div>
#       <div id="dataMessage" class="msg" role="status" aria-live="polite"></div>
#     </div>

#     <div class="card">
#       <h2><span class="step">3</span>Build rules <span class="meta">(each rule becomes a separate worksheet)</span></h2>
#       <div class="grid">
#         <div><label for="ruleName">Output sheet name</label><input id="ruleName" type="text" maxlength="80" placeholder="e.g. 14K Silver"></div>
#         <div><label for="variationFilter">Variation filter</label>
#           <select id="variationFilter">
#             <option value="0">Any (koi bhi)</option>
#             <option value="1">Bina variation wale (single products)</option>
#             <option value="2">Variation wale</option>
#           </select>
#         </div>
#       </div>
#       <div id="conditions"></div>
#       <p class="hint">Conditions in one rule are combined with AND. Separate values with | for OR (for example: Silver|Gold).</p>
#       <div class="row"><button id="addRuleBtn" type="button">Add rule</button></div>
#       <div id="ruleList"></div>
#       <div class="options">
#         <label><input id="ignoreCase" type="checkbox" checked> Ignore uppercase/lowercase differences</label>
#         <label><input id="allowOverlap" type="checkbox" checked> A row may appear in multiple rule sheets</label>
#         <label><input id="wantOthers" type="checkbox" checked> Add an “Others” sheet for rows matching no rule</label>
#       </div>
#       <div class="row">
#         <button id="previewBtn" type="button">Preview row counts</button>
#         <button id="exportBtn" type="button">Export rules to Excel</button>
#         <button id="clearRulesBtn" type="button">Clear rules</button>
#       </div>
#       <div id="ruleMessage" class="msg" role="status" aria-live="polite"></div>
#       <div id="previewResults"></div>
#     </div>

#     <div class="card">
#       <h2><span class="step">4</span>Split by column</h2>
#       <div class="grid">
#         <div><label for="splitColumn">Column</label><select id="splitColumn"></select></div>
#         <div><p class="hint spacer">Creates one worksheet for each unique value in the selected column.</p></div>
#       </div>
#       <div class="row"><button id="splitBtn" type="button">Split by column and download</button></div>
#       <div id="splitMessage" class="msg" role="status" aria-live="polite"></div>
#     </div>
#   </section>
# </main>
# <script>
# const $ = id => document.getElementById(id);
# const operators = ['contains', 'not contains', 'equals', 'not equals', 'starts with', 'ends with', 'is empty', 'is not empty', 'regex'];
# let sessionId = null;
# let currentFileName = '';
# let rules = [];
# let conditionControls = [];

# function showMessage(element, text, isError=false) {
#   element.textContent = text;
#   element.className = `msg ${isError ? 'err' : 'ok'}`;
# }

# async function responseData(response) {
#   const data = await response.json().catch(() => ({}));
#   if (!response.ok) throw Object.assign(new Error(data.error || `Request failed (${response.status}).`), {status: response.status, data});
#   return data;
# }

# function setOptions(select, values, placeholder) {
#   select.replaceChildren();
#   if (placeholder !== undefined) {
#     const empty = document.createElement('option');
#     empty.value = '';
#     empty.textContent = placeholder;
#     select.appendChild(empty);
#   }
#   values.forEach(value => {
#     const option = document.createElement('option');
#     option.value = value;
#     option.textContent = value;
#     select.appendChild(option);
#   });
# }

# function renderConditionControls(columns) {
#   const container = $('conditions');
#   container.replaceChildren();
#   conditionControls = [];
#   for (let index = 0; index < 3; index++) {
#     const row = document.createElement('div');
#     row.className = 'condition-row';
#     const label = document.createElement('span');
#     label.className = 'meta';
#     label.textContent = `Condition ${index + 1}`;
#     const column = document.createElement('select');
#     column.setAttribute('aria-label', `Condition ${index + 1} column`);
#     setOptions(column, columns, 'Skip this condition');
#     const operator = document.createElement('select');
#     operator.setAttribute('aria-label', `Condition ${index + 1} operator`);
#     setOptions(operator, operators);
#     const value = document.createElement('input');
#     value.type = 'text';
#     value.placeholder = 'Value (or value1|value2)';
#     value.setAttribute('aria-label', `Condition ${index + 1} value`);
#     operator.addEventListener('change', () => {
#       const noValue = ['is empty', 'is not empty'].includes(operator.value);
#       value.disabled = noValue;
#       if (noValue) value.value = '';
#     });
#     row.append(label, column, operator, value);
#     container.appendChild(row);
#     conditionControls.push({column, operator, value});
#   }
# }

# function describeRule(rule) {
#   const parts = rule.conds.map(([column, operator, value]) =>
#     ['is empty', 'is not empty'].includes(operator)
#       ? `${column} ${operator}`
#       : `${column} ${operator} '${value}'`
#   );
#   if (rule.variation === 1) parts.push('BINA variation');
#   if (rule.variation === 2) parts.push('variation WALE');
#   return parts.join(' AND ') || '(sab rows)';
# }

# function renderRuleList() {
#   const container = $('ruleList');
#   container.replaceChildren();
#   if (!rules.length) {
#     const note = document.createElement('p');
#     note.className = 'hint';
#     note.textContent = 'No rules added yet.';
#     container.appendChild(note);
#     return;
#   }
#   const table = document.createElement('table');
#   table.className = 'rules';
#   const header = document.createElement('tr');
#   ['Sheet name', 'Condition', ''].forEach(text => {
#     const cell = document.createElement('th');
#     cell.textContent = text;
#     header.appendChild(cell);
#   });
#   const thead = document.createElement('thead');
#   thead.appendChild(header);
#   const body = document.createElement('tbody');
#   rules.forEach((rule, index) => {
#     const row = document.createElement('tr');
#     const name = document.createElement('td');
#     name.textContent = rule.name;
#     const condition = document.createElement('td');
#     condition.textContent = describeRule(rule);
#     const action = document.createElement('td');
#     const remove = document.createElement('button');
#     remove.type = 'button';
#     remove.textContent = 'Remove';
#     remove.addEventListener('click', () => {
#       rules.splice(index, 1);
#       renderRuleList();
#       $('previewResults').replaceChildren();
#     });
#     action.appendChild(remove);
#     row.append(name, condition, action);
#     body.appendChild(row);
#   });
#   table.append(thead, body);
#   container.appendChild(table);
# }

# function clearRules() {
#   rules = [];
#   renderRuleList();
#   $('previewResults').replaceChildren();
#   $('ruleMessage').className = 'msg';
# }

# function addRule() {
#   const name = $('ruleName').value.trim();
#   if (!name) {
#     showMessage($('ruleMessage'), 'Enter a name for this output sheet.', true);
#     return;
#   }
#   const conditions = [];
#   for (const control of conditionControls) {
#     if (!control.column.value) continue;
#     const value = control.value.value.trim();
#     if (!['is empty', 'is not empty'].includes(control.operator.value) && !value) {
#       showMessage($('ruleMessage'), `Enter a value for the ${control.column.value} condition.`, true);
#       return;
#     }
#     conditions.push([control.column.value, control.operator.value, value]);
#   }
#   const variation = Number($('variationFilter').value);
#   if (!conditions.length && variation === 0) {
#     showMessage($('ruleMessage'), 'Add at least one condition or variation filter.', true);
#     return;
#   }
#   if (variation && !$('groupColumn').value) {
#     showMessage($('ruleMessage'), 'Select a variation group column first.', true);
#     return;
#   }
#   rules.push({name, conds: conditions, variation});
#   renderRuleList();
#   $('ruleName').value = '';
#   conditionControls.forEach(control => {
#     control.column.value = '';
#     control.operator.value = 'contains';
#     control.value.value = '';
#     control.value.disabled = false;
#   });
#   $('variationFilter').value = '0';
#   $('previewResults').replaceChildren();
#   $('ruleMessage').className = 'msg';
# }

# function rulePayload() {
#   return {
#     sid: sessionId,
#     rules,
#     group_col: $('groupColumn').value,
#     ignore_case: $('ignoreCase').checked,
#     allow_overlap: $('allowOverlap').checked,
#     want_others: $('wantOthers').checked
#   };
# }

# async function inspectFile() {
#   const file = $('fileInput').files[0];
#   if (!file) {
#     showMessage($('uploadMessage'), 'Please choose a file first.', true);
#     return;
#   }
#   const form = new FormData();
#   form.append('file', file);
#   $('inspectBtn').disabled = true;
#   $('inspectBtn').textContent = 'Inspecting...';
#   $('uploadMessage').className = 'msg';
#   $('workSection').classList.add('hidden');
#   try {
#     const response = await fetch('/inspect', {method: 'POST', body: form});
#     const data = await responseData(response);
#     sessionId = data.sid;
#     currentFileName = data.filename;
#     setOptions($('sheetSelect'), data.sheets);
#     $('sheetSelect').disabled = false;
#     $('loadBtn').disabled = false;
#     $('fileInfo').textContent = currentFileName;
#     if (await loadSheet()) showMessage($('uploadMessage'), `File ready: ${currentFileName}`);
#   } catch (error) {
#     sessionId = null;
#     showMessage($('uploadMessage'), error.message, true);
#   } finally {
#     $('inspectBtn').disabled = false;
#     $('inspectBtn').textContent = 'Inspect file';
#   }
# }

# async function loadSheet() {
#   if (!sessionId || !$('sheetSelect').value) return;
#   $('loadBtn').disabled = true;
#   $('loadBtn').textContent = 'Loading...';
#   try {
#     const response = await fetch('/load', {
#       method: 'POST',
#       headers: {'Content-Type': 'application/json'},
#       body: JSON.stringify({sid: sessionId, sheet: $('sheetSelect').value})
#     });
#     const data = await responseData(response);
#     setOptions($('groupColumn'), data.columns, 'No group column');
#     setOptions($('splitColumn'), data.columns);
#     const guess = data.columns.find(column => /parent|product.?id/i.test(column));
#     if (guess) $('groupColumn').value = guess;
#     $('sheetInfo').textContent = `${currentFileName} — ${data.sheet}: ${data.rows} rows, ${data.columns.length} columns`;
#     renderConditionControls(data.columns);
#     clearRules();
#     $('workSection').classList.remove('hidden');
#     $('dataMessage').className = 'msg';
#   } catch (error) {
#     showMessage($('dataMessage'), error.message, true);
#     return false;
#   } finally {
#     $('loadBtn').disabled = false;
#     $('loadBtn').textContent = 'Load selected sheet';
#   }
#   return true;
# }

# function downloadBlob(blob, filename) {
#   const url = URL.createObjectURL(blob);
#   const link = document.createElement('a');
#   link.href = url;
#   link.download = filename;
#   document.body.appendChild(link);
#   link.click();
#   link.remove();
#   window.setTimeout(() => URL.revokeObjectURL(url), 1000);
# }

# async function previewRules() {
#   if (!rules.length) {
#     showMessage($('ruleMessage'), 'Add at least one rule first.', true);
#     return;
#   }
#   $('previewBtn').disabled = true;
#   $('previewBtn').textContent = 'Calculating...';
#   $('ruleMessage').className = 'msg';
#   try {
#     const response = await fetch('/preview', {
#       method: 'POST',
#       headers: {'Content-Type': 'application/json'},
#       body: JSON.stringify(rulePayload())
#     });
#     const data = await responseData(response);
#     const table = document.createElement('table');
#     table.className = 'result-table';
#     const header = document.createElement('tr');
#     ['Output sheet', 'Rows', 'Rule / condition'].forEach(text => {
#       const cell = document.createElement('th');
#       cell.textContent = text;
#       header.appendChild(cell);
#     });
#     const thead = document.createElement('thead');
#     thead.appendChild(header);
#     const body = document.createElement('tbody');
#     data.results.forEach(result => {
#       const row = document.createElement('tr');
#       [result.name, result.rows, result.condition].forEach(value => {
#         const cell = document.createElement('td');
#         cell.textContent = value;
#         row.appendChild(cell);
#       });
#       body.appendChild(row);
#     });
#     table.append(thead, body);
#     $('previewResults').replaceChildren(table);
#     showMessage($('ruleMessage'), `Preview ready. Source rows: ${data.total_rows}.`);
#   } catch (error) {
#     showMessage($('ruleMessage'), error.message, true);
#   } finally {
#     $('previewBtn').disabled = false;
#     $('previewBtn').textContent = 'Preview row counts';
#   }
# }

# async function exportRules() {
#   if (!rules.length) {
#     showMessage($('ruleMessage'), 'Add at least one rule first.', true);
#     return;
#   }
#   $('exportBtn').disabled = true;
#   $('exportBtn').textContent = 'Exporting...';
#   $('ruleMessage').className = 'msg';
#   try {
#     const response = await fetch('/export', {
#       method: 'POST',
#       headers: {'Content-Type': 'application/json'},
#       body: JSON.stringify(rulePayload())
#     });
#     if (!response.ok) throw new Error((await responseData(response)).error);
#     downloadBlob(await response.blob(), 'data_split_result.xlsx');
#     showMessage($('ruleMessage'), `Excel export ready: ${response.headers.get('X-Sheet-Count')} worksheets.`);
#   } catch (error) {
#     showMessage($('ruleMessage'), error.message, true);
#   } finally {
#     $('exportBtn').disabled = false;
#     $('exportBtn').textContent = 'Export rules to Excel';
#   }
# }

# async function splitByColumn(allowMany=false) {
#   const column = $('splitColumn').value;
#   if (!column) {
#     showMessage($('splitMessage'), 'Select a column to split by.', true);
#     return;
#   }
#   $('splitBtn').disabled = true;
#   $('splitBtn').textContent = 'Splitting...';
#   $('splitMessage').className = 'msg';
#   try {
#     const response = await fetch('/split', {
#       method: 'POST',
#       headers: {'Content-Type': 'application/json'},
#       body: JSON.stringify({sid: sessionId, column, allow_many: allowMany})
#     });
#     if (response.status === 409) {
#       const data = await response.json();
#       if (data.confirm_required && window.confirm(`${data.error}\nContinue?`)) {
#         $('splitBtn').disabled = false;
#         return await splitByColumn(true);
#       }
#       if (data.confirm_required) showMessage($('splitMessage'), 'Split cancelled.');
#       else showMessage($('splitMessage'), data.error || 'Split failed.', true);
#       return;
#     }
#     if (!response.ok) throw new Error((await responseData(response)).error);
#     downloadBlob(await response.blob(), 'data_split_by_column.xlsx');
#     showMessage($('splitMessage'), `Excel export ready: ${response.headers.get('X-Sheet-Count')} worksheets.`);
#   } catch (error) {
#     showMessage($('splitMessage'), error.message, true);
#   } finally {
#     $('splitBtn').disabled = false;
#     $('splitBtn').textContent = 'Split by column and download';
#   }
# }

# $('inspectBtn').addEventListener('click', inspectFile);
# $('loadBtn').addEventListener('click', loadSheet);
# $('addRuleBtn').addEventListener('click', addRule);
# $('previewBtn').addEventListener('click', previewRules);
# $('exportBtn').addEventListener('click', exportRules);
# $('clearRulesBtn').addEventListener('click', clearRules);
# $('splitBtn').addEventListener('click', () => splitByColumn());
# $('fileInput').addEventListener('change', () => {
#   sessionId = null;
#   $('sheetSelect').disabled = true;
#   $('loadBtn').disabled = true;
#   $('workSection').classList.add('hidden');
#   $('fileInfo').textContent = '';
#   $('uploadMessage').className = 'msg';
# });
# $('sheetSelect').addEventListener('change', () => {
#   $('workSection').classList.add('hidden');
#   $('dataMessage').className = 'msg';
# });
# </script>
# </body>
# </html>
# """



"""Split Excel and CSV sheets using rules or the unique values in a column."""

import io
import re
import threading
import time
import uuid

import pandas as pd
from flask import Flask, jsonify, render_template_string, request, send_file

OPERATORS = [
    "contains", "not contains",
    "equals", "not equals",
    "starts with", "ends with",
    "is empty", "is not empty",
    "regex",
]
ALLOWED_EXTENSIONS = (".csv", ".txt", ".xlsx", ".xlsm", ".xls")
MAX_SESSION_AGE = 6 * 60 * 60

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024
SESSIONS = {}
SESSIONS_LOCK = threading.Lock()


def is_csv(filename):
    return filename.lower().endswith((".csv", ".txt"))


def read_csv_any(content):
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
        try:
            return pd.read_csv(
                io.BytesIO(content),
                dtype=str,
                keep_default_na=False,
                encoding=encoding,
            )
        except UnicodeDecodeError:
            continue
    raise ValueError("CSV encoding read nahi ho payi")


def get_sheet_names(filename, content):
    if is_csv(filename):
        return ["CSV"]
    with pd.ExcelFile(io.BytesIO(content)) as workbook:
        return workbook.sheet_names


def read_table(content, filename, sheet):
    if is_csv(filename):
        df = read_csv_any(content)
    else:
        df = pd.read_excel(
            io.BytesIO(content),
            sheet_name=sheet,
            dtype=str,
            keep_default_na=False,
        )
    df.columns = [str(column) for column in df.columns]
    return df


def cond_mask(series, op, value, ignore_case):
    values = series.astype(str).str.strip()
    if op == "is empty":
        return values == ""
    if op == "is not empty":
        return values != ""
    if op == "regex":
        return values.str.contains(value, case=not ignore_case, regex=True, na=False)

    # Separate values use OR, e.g. "14K Silver|Gold Over Silver".
    alternatives = [item.strip() for item in value.split("|") if item.strip()]
    if not alternatives:
        return pd.Series(False, index=values.index)
    compared = values.str.lower() if ignore_case else values
    if ignore_case:
        alternatives = [item.lower() for item in alternatives]

    base_operator = op[4:] if op.startswith("not ") else op
    result = pd.Series(False, index=values.index)
    for item in alternatives:
        if base_operator == "equals":
            result |= compared == item
        elif base_operator == "contains":
            result |= compared.str.contains(item, regex=False)
        elif base_operator == "starts with":
            result |= compared.str.startswith(item)
        elif base_operator == "ends with":
            result |= compared.str.endswith(item)
    return ~result if op.startswith("not ") else result


def variation_mask(df, group_col):
    """True for repeated non-blank group values."""
    groups = df[group_col].astype(str).str.strip()
    counts = groups.map(groups.value_counts())
    return (counts > 1) & (groups != "")


def product_count(df, group_col):
    if not group_col:
        return len(df)
    groups = df[group_col].astype(str).str.strip()
    return int(groups[groups != ""].nunique() + (groups == "").sum())


def rule_mask(df, rule, ignore_case, group_col):
    mask = pd.Series(True, index=df.index)
    for column, operator, value in rule["conds"]:
        mask &= cond_mask(df[column], operator, value, ignore_case)

    # scope 0 = row level, 1 = product me condition wali row HO, 2 = product me condition wali row NA HO
    scope = rule.get("scope", 0)
    if scope != 0:
        if not group_col:
            raise ValueError("Select a variation group column (e.g. Handle) to use product level scope.")
        groups = df[group_col].astype(str).str.strip()
        # blank group wali row ko apna alag product maano
        row_keys = "__row__" + df.index.astype(str).to_series(index=df.index)
        key = groups.where(groups != "", row_keys)
        product_has_match = mask.groupby(key).transform("any")
        mask = product_has_match if scope == 1 else ~product_has_match

    if rule["variation"] != 0:
        if not group_col:
            raise ValueError("Select a variation group column to use the variation filter.")
        has_variation = variation_mask(df, group_col)
        mask &= has_variation if rule["variation"] == 2 else ~has_variation
    return mask


def describe_rule(rule):
    parts = [
        f"{column} {operator} '{value}'"
        if operator not in ("is empty", "is not empty")
        else f"{column} {operator}"
        for column, operator, value in rule["conds"]
    ]
    scope = rule.get("scope", 0)
    if scope == 1:
        parts = [f"PRODUCT me ({' AND '.join(parts)}) HO"]
    elif scope == 2:
        parts = [f"PRODUCT me ({' AND '.join(parts)}) NA HO"]
    if rule["variation"] == 1:
        parts.append("BINA variation")
    elif rule["variation"] == 2:
        parts.append("variation WALE")
    return " AND ".join(parts) if parts else "(sab rows)"


def apply_rules(df, rules, ignore_case, group_col, allow_overlap, want_others):
    used = pd.Series(False, index=df.index)
    results = []
    for rule in rules:
        mask = rule_mask(df, rule, ignore_case, group_col)
        output_mask = mask if allow_overlap else (mask & ~used)
        results.append((rule["name"], df[output_mask], describe_rule(rule)))
        used |= mask
    if want_others:
        results.append(("Others (kisi rule me nahi)", df[~used], "Kisi bhi rule se match nahi hue"))
    return results


def safe_sheet_name(name, taken):
    name = re.sub(r"[\[\]:*?/\\]", "-", str(name)).strip() or "Sheet"
    name = name[:31]
    base, number = name, 2
    while name.lower() in taken:
        suffix = f"_{number}"
        name = base[: 31 - len(suffix)] + suffix
        number += 1
    taken.add(name.lower())
    return name


def export_results(results, source_info, total_rows):
    taken = {"summary"}
    summary_rows = []
    sheet_data = []
    for name, df, description in results:
        sheet_name = safe_sheet_name(name, taken)
        sheet_data.append((sheet_name, df))
        summary_rows.append(
            {"Sheet": sheet_name, "Rows": len(df), "Rule / Condition": description}
        )
    summary = pd.DataFrame(summary_rows, columns=["Sheet", "Rows", "Rule / Condition"])
    summary.loc[len(summary)] = ["(Source)", total_rows, source_info]

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        for sheet_name, df in sheet_data:
            (df if len(df.columns) else pd.DataFrame()).to_excel(
                writer, sheet_name=sheet_name, index=False
            )
        for worksheet in writer.book.worksheets:
            for column in worksheet.columns:
                width = max(
                    (len(str(cell.value)) if cell.value is not None else 0)
                    for cell in column[:200]
                )
                worksheet.column_dimensions[column[0].column_letter].width = min(
                    max(width + 2, 10), 60
                )
            worksheet.freeze_panes = "A2"
    return output.getvalue()


def cleanup_sessions():
    cutoff = time.time() - MAX_SESSION_AGE
    with SESSIONS_LOCK:
        expired = [
            session_id
            for session_id, state in SESSIONS.items()
            if state["created_at"] < cutoff
        ]
        for session_id in expired:
            del SESSIONS[session_id]


def get_session(session_id):
    try:
        uuid.UUID(str(session_id))
    except (ValueError, TypeError, AttributeError) as error:
        raise ValueError("Please upload a file and select a sheet again.") from error
    with SESSIONS_LOCK:
        state = SESSIONS.get(session_id)
    if state is None or time.time() - state["created_at"] > MAX_SESSION_AGE:
        with SESSIONS_LOCK:
            SESSIONS.pop(session_id, None)
        raise ValueError("This upload session has expired. Please upload the file again.")
    return state


def json_payload():
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        raise ValueError("Invalid request data.")
    return payload


def get_loaded_session(payload):
    state = get_session(payload.get("sid"))
    if state.get("df") is None:
        raise ValueError("Select a sheet and load it before continuing.")
    return state


def build_rule_results(payload, state):
    df = state["df"]
    columns = set(df.columns)
    ignore_case = payload.get("ignore_case", True)
    allow_overlap = payload.get("allow_overlap", True)
    want_others = payload.get("want_others", True)
    if not all(isinstance(value, bool) for value in (ignore_case, allow_overlap, want_others)):
        raise ValueError("Invalid matching options.")

    rules = payload.get("rules")
    if not isinstance(rules, list) or not rules:
        raise ValueError("Add at least one rule first.")

    clean_rules = []
    for rule in rules:
        if not isinstance(rule, dict):
            raise ValueError("Invalid rule data.")
        name = rule.get("name")
        if not isinstance(name, str) or not name.strip():
            raise ValueError("Every rule needs a sheet name.")
        conditions = rule.get("conds")
        if not isinstance(conditions, list) or len(conditions) > 3:
            raise ValueError("A rule can contain up to three conditions.")
        clean_conditions = []
        for condition in conditions:
            if not isinstance(condition, (list, tuple)) or len(condition) != 3:
                raise ValueError("Invalid rule condition.")
            column, operator, value = condition
            if (
                not isinstance(column, str)
                or not isinstance(operator, str)
                or not isinstance(value, str)
                or column not in columns
                or operator not in OPERATORS
            ):
                raise ValueError("A rule uses an invalid column or operator.")
            if operator not in ("is empty", "is not empty") and not value.strip():
                raise ValueError(f"Enter a value for the {column} condition.")
            if operator == "regex":
                try:
                    flags = re.IGNORECASE if ignore_case else 0
                    re.compile(value, flags)
                except re.error as error:
                    raise ValueError(f"Invalid regular expression: {error}") from error
            clean_conditions.append((column, operator, value.strip()))
        variation = rule.get("variation", 0)
        if type(variation) is not int or variation not in (0, 1, 2):
            raise ValueError("Invalid variation filter.")
        scope = rule.get("scope", 0)
        if type(scope) is not int or scope not in (0, 1, 2):
            raise ValueError("Invalid condition scope.")
        if scope and not clean_conditions:
            raise ValueError(f"Product level scope needs at least one condition in '{name.strip()}'.")
        if not clean_conditions and variation == 0:
            raise ValueError(f"Add a condition or variation filter to '{name.strip()}'.")
        clean_rules.append(
            {
                "name": name.strip(),
                "conds": clean_conditions,
                "variation": variation,
                "scope": scope,
            }
        )

    group_column = payload.get("group_col", "")
    if group_column is None:
        group_column = ""
    if not isinstance(group_column, str) or (
        group_column and group_column not in columns
    ):
        raise ValueError("Select a valid variation group column.")
    if any(rule["variation"] or rule["scope"] for rule in clean_rules) and not group_column:
        raise ValueError(
            "Select a variation group column (e.g. Handle) before using the variation filter or product level scope."
        )

    results = apply_rules(
        df, clean_rules, ignore_case, group_column, allow_overlap, want_others
    )
    return results


def workbook_response(output, filename, sheet_count):
    response = send_file(
        io.BytesIO(output),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response.headers["X-Sheet-Count"] = str(sheet_count)
    return response


@app.get("/")
def index():
    return render_template_string(PAGE)


@app.post("/inspect")
def inspect():
    uploaded = request.files.get("file")
    if uploaded is None or not uploaded.filename:
        return jsonify(error="Please choose an Excel or CSV file."), 400
    filename = uploaded.filename
    if not filename.lower().endswith(ALLOWED_EXTENSIONS):
        return jsonify(error="Supported formats: XLS, XLSX, XLSM, CSV, and TXT."), 400
    content = uploaded.read()
    if not content:
        return jsonify(error="The uploaded file is empty."), 400

    try:
        sheets = get_sheet_names(filename, content)
        if not sheets:
            raise ValueError("The uploaded workbook does not contain any sheets.")
    except Exception as error:
        app.logger.exception("Could not inspect uploaded file")
        return jsonify(error=f"Could not read the file: {error}"), 400

    cleanup_sessions()
    session_id = str(uuid.uuid4())
    with SESSIONS_LOCK:
        SESSIONS[session_id] = {
            "created_at": time.time(),
            "filename": filename,
            "content": content,
            "sheets": sheets,
            "sheet": None,
            "df": None,
        }
    return jsonify(sid=session_id, filename=filename, sheets=sheets)


@app.post("/load")
def load():
    try:
        payload = json_payload()
        state = get_session(payload.get("sid"))
        sheet = payload.get("sheet")
        if not isinstance(sheet, str) or sheet not in state["sheets"]:
            raise ValueError("Select a valid sheet.")
        with SESSIONS_LOCK:
            state["sheet"] = sheet
            state["df"] = None
        df = read_table(state["content"], state["filename"], sheet)
        if len(df.columns) == 0:
            raise ValueError("The selected sheet does not contain any column headers.")
        with SESSIONS_LOCK:
            state["df"] = df
    except ValueError as error:
        return jsonify(error=str(error)), 400
    except Exception as error:
        app.logger.exception("Could not load selected sheet")
        return jsonify(error=f"Could not read the selected sheet: {error}"), 400
    return jsonify(columns=list(df.columns), rows=len(df), sheet=sheet)


@app.post("/preview")
def preview():
    try:
        payload = json_payload()
        state = get_loaded_session(payload)
        results = build_rule_results(payload, state)
    except ValueError as error:
        return jsonify(error=str(error)), 400
    except Exception as error:
        app.logger.exception("Could not preview split rules")
        return jsonify(error=f"Could not preview the rules: {error}"), 400
    return jsonify(
        total_rows=len(state["df"]),
        total_products=product_count(state["df"], payload.get("group_col") or ""),
        results=[
            {
                "name": name,
                "products": product_count(df, payload.get("group_col") or ""),
                "rows": len(df),
                "condition": description,
            }
            for name, df, description in results
        ],
    )


@app.post("/export")
def export():
    try:
        payload = json_payload()
        state = get_loaded_session(payload)
        results = build_rule_results(payload, state)
        output = export_results(
            results, f"{state['filename']} [{state['sheet']}]", len(state["df"])
        )
    except ValueError as error:
        return jsonify(error=str(error)), 400
    except Exception as error:
        app.logger.exception("Could not export split rules")
        return jsonify(error=f"Could not export the results: {error}"), 400
    return workbook_response(output, "data_split_result.xlsx", len(results))


@app.post("/split")
def split():
    try:
        payload = json_payload()
        state = get_loaded_session(payload)
        column = payload.get("column")
        if not isinstance(column, str) or column not in state["df"].columns:
            raise ValueError("Select a valid column to split by.")
        allow_many = payload.get("allow_many", False)
        if not isinstance(allow_many, bool):
            raise ValueError("Invalid split options.")
        keys = state["df"][column].astype(str).str.strip()
        unique_values = keys.unique()
        if len(unique_values) > 100 and not allow_many:
            return jsonify(
                error=f"'{column}' has {len(unique_values)} unique values. This will create many worksheets.",
                confirm_required=True,
                unique_count=len(unique_values),
            ), 409
        results = []
        for value in unique_values:
            label = value if value else "(blank)"
            results.append(
                (label, state["df"][keys == value], f"{column} = '{label}'")
            )
        output = export_results(
            results, f"{state['filename']} [{state['sheet']}]", len(state["df"])
        )
    except ValueError as error:
        return jsonify(error=str(error)), 400
    except Exception as error:
        app.logger.exception("Could not split by column")
        return jsonify(error=f"Could not split the file: {error}"), 400
    return workbook_response(output, "data_split_by_column.xlsx", len(results))


PAGE = r"""
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Data Splitter // Anaria Hub</title>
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
  .grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}
  label{display:block;margin:10px 0 4px;color:var(--muted);font-size:13px}
  input[type=file],input[type=text],select,textarea{width:100%;padding:9px;border:1px solid var(--line);font:inherit;color:var(--brand);background:#04100a}
  input:focus,select:focus,textarea:focus,button:focus-visible{outline:2px solid var(--brand);outline-offset:2px}
  input[type=checkbox]{accent-color:var(--brand)}
  button{padding:9px 15px;border:1px solid var(--brand2);background:transparent;color:var(--brand);font:inherit;cursor:pointer;transition:.15s}
  button:hover:not(:disabled){background:var(--brand);color:#031008;box-shadow:0 0 14px rgba(0,255,156,.35)}
  button:disabled{opacity:.5;cursor:not-allowed}
  .row{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
  .msg{display:none;margin-top:12px;padding:10px 12px;border:1px solid var(--line);font-size:13px}
  .msg.err{display:block;border-color:var(--bad);color:var(--bad);background:rgba(255,77,109,.08)}
  .msg.ok{display:block;border-color:var(--brand2);color:var(--brand);background:rgba(0,255,156,.06)}
  .hidden{display:none!important}
  .meta,.hint{color:var(--muted);font-size:12px}
  .hint{margin:6px 0 12px}
  .condition-row{display:grid;grid-template-columns:minmax(120px,1fr) minmax(125px,.8fr) minmax(150px,1.4fr);gap:10px;align-items:center;margin:8px 0}
  .condition-row .meta{color:var(--muted)}
  .options{display:grid;gap:8px;margin:12px 0}
  .options label{display:flex;gap:8px;align-items:center;margin:0;color:var(--ink)}
  .rules,.result-table{width:100%;border-collapse:collapse;font-size:13px;margin-top:12px}
  .rules th,.rules td,.result-table th,.result-table td{padding:8px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
  .rules th,.result-table th{color:var(--muted);font-size:12px}
  .rules td:first-child{overflow-wrap:anywhere}
  .rules button{padding:4px 8px}
  .spacer{margin-top:14px}
  .preset{margin-top:18px;padding:14px;border:1px dashed var(--brand2)}
  .preset h3{margin:0 0 6px;font-size:14px;color:var(--brand)}
  @media(max-width:700px){.grid{grid-template-columns:1fr}.condition-row{grid-template-columns:1fr}.condition-row .meta{display:none}main{padding:0 12px 32px}header{padding:24px 12px 10px}.card{padding:16px}}
  @media(prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}
</style>
</head>
<body>
<header><h1>DATA//SPLITTER</h1><p>Divide Excel or CSV data into rule-based sheets or split it by unique column values.</p></header>
<main>
  <section class="card">
    <h2><span class="step">1</span>Upload a file</h2>
    <div class="grid">
      <div><label for="fileInput">Excel / CSV file</label><input id="fileInput" type="file" accept=".xlsx,.xlsm,.xls,.csv,.txt"></div>
      <div><label for="sheetSelect">Sheet / tab</label><select id="sheetSelect" disabled><option value="">Upload a file first</option></select></div>
    </div>
    <p class="hint">Supported: XLS, XLSX, XLSM, CSV, TXT. Maximum file size: 100 MB.</p>
    <div class="row"><button id="inspectBtn" type="button">Inspect file</button><button id="loadBtn" type="button" disabled>Load selected sheet</button><span id="fileInfo" class="meta"></span></div>
    <div id="uploadMessage" class="msg" role="status" aria-live="polite"></div>
  </section>

  <section id="workSection" class="hidden">
    <div class="card">
      <h2><span class="step">2</span>Configure sheet and variation group</h2>
      <div class="grid">
        <div><label for="groupColumn">Variation group column</label><select id="groupColumn"></select><p class="hint">Ek product ke saare variants me jo column same rehta hai (Shopify me <b>Handle</b>, ya Parent SKU / Product ID). <b>Variant SKU mat chuno</b>, wo har variant ka alag hota hai. Repeated values = variations; blank = single product.</p></div>
        <div><div id="sheetInfo" class="meta spacer"></div></div>
      </div>
      <div id="dataMessage" class="msg" role="status" aria-live="polite"></div>
    </div>

    <div class="card">
      <h2><span class="step">3</span>Build rules <span class="meta">(each rule becomes a separate worksheet)</span></h2>
      <div class="grid">
        <div><label for="ruleName">Output sheet name</label><input id="ruleName" type="text" maxlength="80" placeholder="e.g. Without 14K Gold"></div>
        <div><label for="variationFilter">Variation filter</label>
          <select id="variationFilter">
            <option value="0">Any (koi bhi)</option>
            <option value="1">Bina variation wale (single products)</option>
            <option value="2">Variation wale</option>
          </select>
        </div>
      </div>
      <label for="scopeFilter">Condition scope</label>
      <select id="scopeFilter">
        <option value="0">Row level (sirf wahi row jo condition match kare)</option>
        <option value="1">Product level: product me condition wali variation HO to uske sab rows</option>
        <option value="2">Product level: product me condition wali variation NA HO to uske sab rows</option>
      </select>
      <p class="hint">Product level scope ke liye upar Variation group column (Handle) zaroori hai.</p>
      <div id="conditions"></div>
      <p class="hint">Conditions in one rule are combined with AND. Separate values with | for OR (for example: Silver|Gold).</p>
      <div class="row"><button id="addRuleBtn" type="button">Add rule</button></div>

      <div class="preset">
        <h3>Custom: products WITHOUT selected variations</h3>
        <p class="hint">Sheet name aur ek ya zyada exact variation names likhein. Jis product me inme se koi variation hoga, wo output se exclude hoga. Names ko | ya new line se alag karein.</p>
        <div class="row">
          <div style="flex:1;min-width:220px"><label for="customRuleName">Output sheet name</label><input id="customRuleName" type="text" maxlength="80" placeholder="e.g. Without 14K Gold"></div>
          <div style="flex:1;min-width:220px"><label for="presetColumn">Variation / value column</label><select id="presetColumn"></select></div>
        </div>
        <label for="customVariationValues">Variation names to exclude</label>
        <textarea id="customVariationValues" rows="3" placeholder="14K Yellow Gold|14K Rose Gold|14K White Gold"></textarea>
        <div class="row spacer"><button id="customWithoutBtn" type="button">Add custom “Without” rule</button></div>
        <h3 style="margin-top:20px">Quick preset: products WITHOUT common metal variations</h3>
        <p class="hint">Selected variation column par 5 predefined rules add karega: 14K Over Sterling Silver, 10K, 14K, 18K, aur 18K Plated.</p>
        <div class="row"><button id="presetBtn" type="button">Add 5 quick rules</button></div>
      </div>

      <div id="ruleList"></div>
      <div class="options">
        <label><input id="ignoreCase" type="checkbox" checked> Ignore uppercase/lowercase differences</label>
        <label><input id="allowOverlap" type="checkbox" checked> A row may appear in multiple rule sheets</label>
        <label><input id="wantOthers" type="checkbox" checked> Add an “Others” sheet for rows matching no rule</label>
      </div>
      <div class="row">
        <button id="previewBtn" type="button">Preview row counts</button>
        <button id="exportBtn" type="button">Export rules to Excel</button>
        <button id="clearRulesBtn" type="button">Clear rules</button>
      </div>
      <div id="ruleMessage" class="msg" role="status" aria-live="polite"></div>
      <div id="previewResults"></div>
    </div>

    <div class="card">
      <h2><span class="step">4</span>Split by column</h2>
      <div class="grid">
        <div><label for="splitColumn">Column</label><select id="splitColumn"></select></div>
        <div><p class="hint spacer">Creates one worksheet for each unique value in the selected column.</p></div>
      </div>
      <div class="row"><button id="splitBtn" type="button">Split by column and download</button></div>
      <div id="splitMessage" class="msg" role="status" aria-live="polite"></div>
    </div>
  </section>
</main>
<script>
const $ = id => document.getElementById(id);
const operators = ['contains', 'not contains', 'equals', 'not equals', 'starts with', 'ends with', 'is empty', 'is not empty', 'regex'];
const metalPresets = [
  ['Without 14K Over Sterling Silver', '14K Yellow Gold Over Sterling Silver|14K White Gold Over Sterling Silver|14K Rose Gold Over Sterling Silver'],
  ['Without 10K Gold', '10K Yellow Gold|10K White Gold|10K Rose Gold'],
  ['Without 14K Gold', '14K Yellow Gold|14K White Gold|14K Rose Gold'],
  ['Without 18K Gold', '18K Yellow Gold|18K White Gold|18K Rose Gold'],
  ['Without 18K Gold Plated', '18K Yellow Gold Plated|18K White Gold Plated|18K Rose Gold Plated|18K Black Gold Plated']
];
let sessionId = null;
let currentFileName = '';
let rules = [];
let conditionControls = [];

function showMessage(element, text, isError=false) {
  element.textContent = text;
  element.className = `msg ${isError ? 'err' : 'ok'}`;
}

async function responseData(response) {
  const data = await response.json().catch(() => ({}));
  if (!response.ok) throw Object.assign(new Error(data.error || `Request failed (${response.status}).`), {status: response.status, data});
  return data;
}

function setOptions(select, values, placeholder) {
  select.replaceChildren();
  if (placeholder !== undefined) {
    const empty = document.createElement('option');
    empty.value = '';
    empty.textContent = placeholder;
    select.appendChild(empty);
  }
  values.forEach(value => {
    const option = document.createElement('option');
    option.value = value;
    option.textContent = value;
    select.appendChild(option);
  });
}

function renderConditionControls(columns) {
  const container = $('conditions');
  container.replaceChildren();
  conditionControls = [];
  for (let index = 0; index < 3; index++) {
    const row = document.createElement('div');
    row.className = 'condition-row';
    const label = document.createElement('span');
    label.className = 'meta';
    label.textContent = `Condition ${index + 1}`;
    const column = document.createElement('select');
    column.setAttribute('aria-label', `Condition ${index + 1} column`);
    setOptions(column, columns, 'Skip this condition');
    const operator = document.createElement('select');
    operator.setAttribute('aria-label', `Condition ${index + 1} operator`);
    setOptions(operator, operators);
    const value = document.createElement('input');
    value.type = 'text';
    value.placeholder = 'Value (or value1|value2)';
    value.setAttribute('aria-label', `Condition ${index + 1} value`);
    operator.addEventListener('change', () => {
      const noValue = ['is empty', 'is not empty'].includes(operator.value);
      value.disabled = noValue;
      if (noValue) value.value = '';
    });
    row.append(label, column, operator, value);
    container.appendChild(row);
    conditionControls.push({column, operator, value});
  }
}

function describeRule(rule) {
  let parts = rule.conds.map(([column, operator, value]) =>
    ['is empty', 'is not empty'].includes(operator)
      ? `${column} ${operator}`
      : `${column} ${operator} '${value}'`
  );
  if (rule.scope === 1) parts = [`PRODUCT me (${parts.join(' AND ')}) HO`];
  if (rule.scope === 2) parts = [`PRODUCT me (${parts.join(' AND ')}) NA HO`];
  if (rule.variation === 1) parts.push('BINA variation');
  if (rule.variation === 2) parts.push('variation WALE');
  return parts.join(' AND ') || '(sab rows)';
}

function renderRuleList() {
  const container = $('ruleList');
  container.replaceChildren();
  if (!rules.length) {
    const note = document.createElement('p');
    note.className = 'hint';
    note.textContent = 'No rules added yet.';
    container.appendChild(note);
    return;
  }
  const table = document.createElement('table');
  table.className = 'rules';
  const header = document.createElement('tr');
  ['Sheet name', 'Condition', ''].forEach(text => {
    const cell = document.createElement('th');
    cell.textContent = text;
    header.appendChild(cell);
  });
  const thead = document.createElement('thead');
  thead.appendChild(header);
  const body = document.createElement('tbody');
  rules.forEach((rule, index) => {
    const row = document.createElement('tr');
    const name = document.createElement('td');
    name.textContent = rule.name;
    const condition = document.createElement('td');
    condition.textContent = describeRule(rule);
    const action = document.createElement('td');
    const remove = document.createElement('button');
    remove.type = 'button';
    remove.textContent = 'Remove';
    remove.addEventListener('click', () => {
      rules.splice(index, 1);
      renderRuleList();
      $('previewResults').replaceChildren();
    });
    action.appendChild(remove);
    row.append(name, condition, action);
    body.appendChild(row);
  });
  table.append(thead, body);
  container.appendChild(table);
}

function clearRules() {
  rules = [];
  renderRuleList();
  $('previewResults').replaceChildren();
  $('ruleMessage').className = 'msg';
}

function addRule() {
  const name = $('ruleName').value.trim();
  if (!name) {
    showMessage($('ruleMessage'), 'Enter a name for this output sheet.', true);
    return;
  }
  const conditions = [];
  for (const control of conditionControls) {
    if (!control.column.value) continue;
    const value = control.value.value.trim();
    if (!['is empty', 'is not empty'].includes(control.operator.value) && !value) {
      showMessage($('ruleMessage'), `Enter a value for the ${control.column.value} condition.`, true);
      return;
    }
    conditions.push([control.column.value, control.operator.value, value]);
  }
  const variation = Number($('variationFilter').value);
  const scope = Number($('scopeFilter').value);
  if (!conditions.length && variation === 0) {
    showMessage($('ruleMessage'), 'Add at least one condition or variation filter.', true);
    return;
  }
  if (scope && !conditions.length) {
    showMessage($('ruleMessage'), 'Product level scope needs at least one condition.', true);
    return;
  }
  if ((variation || scope) && !$('groupColumn').value) {
    showMessage($('ruleMessage'), 'Select a variation group column (e.g. Handle) first.', true);
    return;
  }
  rules.push({name, conds: conditions, variation, scope});
  renderRuleList();
  $('ruleName').value = '';
  conditionControls.forEach(control => {
    control.column.value = '';
    control.operator.value = 'contains';
    control.value.value = '';
    control.value.disabled = false;
  });
  $('variationFilter').value = '0';
  $('scopeFilter').value = '0';
  $('previewResults').replaceChildren();
  $('ruleMessage').className = 'msg';
}

function addMetalPresets() {
  const column = $('presetColumn').value;
  if (!column) {
    showMessage($('ruleMessage'), 'Preset ke liye metal wala column select karo.', true);
    return;
  }
  if (!$('groupColumn').value) {
    showMessage($('ruleMessage'), 'Pehle upar Variation group column (e.g. Handle) select karo.', true);
    return;
  }
  metalPresets.forEach(([name, values]) => {
    rules.push({name, conds: [[column, 'equals', values]], variation: 0, scope: 2});
  });
  // Ek product kai "Without" sheets me aa sakta hai, isliye overlap on rakho.
  $('allowOverlap').checked = true;
  renderRuleList();
  $('previewResults').replaceChildren();
  showMessage($('ruleMessage'), `5 rules add ho gaye (column: ${column}). Ab Preview dabao.`);
}

function addCustomWithoutRule() {
  const name = $('customRuleName').value.trim();
  const column = $('presetColumn').value;
  const values = $('customVariationValues').value
    .split(/[|\r\n]+/)
    .map(value => value.trim())
    .filter(Boolean);
  if (!name) {
    showMessage($('ruleMessage'), 'Custom rule ke liye sheet name likhein.', true);
    return;
  }
  if (!column) {
    showMessage($('ruleMessage'), 'Variation/value column select karein.', true);
    return;
  }
  if (!values.length) {
    showMessage($('ruleMessage'), 'Exclude karne ke liye variation name likhein.', true);
    return;
  }
  if (!$('groupColumn').value) {
    showMessage($('ruleMessage'), 'Pehle Variation group column (e.g. Handle) select karein.', true);
    return;
  }
  rules.push({
    name,
    conds: [[column, 'equals', values.join('|')]],
    variation: 0,
    scope: 2
  });
  renderRuleList();
  $('customRuleName').value = '';
  $('customVariationValues').value = '';
  $('previewResults').replaceChildren();
  showMessage($('ruleMessage'), `Custom rule "${name}" add ho gaya. Preview dabakar product count check karein.`);
}

function rulePayload() {
  return {
    sid: sessionId,
    rules,
    group_col: $('groupColumn').value,
    ignore_case: $('ignoreCase').checked,
    allow_overlap: $('allowOverlap').checked,
    want_others: $('wantOthers').checked
  };
}

async function inspectFile() {
  const file = $('fileInput').files[0];
  if (!file) {
    showMessage($('uploadMessage'), 'Please choose a file first.', true);
    return;
  }
  const form = new FormData();
  form.append('file', file);
  $('inspectBtn').disabled = true;
  $('inspectBtn').textContent = 'Inspecting...';
  $('uploadMessage').className = 'msg';
  $('workSection').classList.add('hidden');
  try {
    const response = await fetch('/inspect', {method: 'POST', body: form});
    const data = await responseData(response);
    sessionId = data.sid;
    currentFileName = data.filename;
    setOptions($('sheetSelect'), data.sheets);
    $('sheetSelect').disabled = false;
    $('loadBtn').disabled = false;
    $('fileInfo').textContent = currentFileName;
    if (await loadSheet()) showMessage($('uploadMessage'), `File ready: ${currentFileName}`);
  } catch (error) {
    sessionId = null;
    showMessage($('uploadMessage'), error.message, true);
  } finally {
    $('inspectBtn').disabled = false;
    $('inspectBtn').textContent = 'Inspect file';
  }
}

async function loadSheet() {
  if (!sessionId || !$('sheetSelect').value) return;
  $('loadBtn').disabled = true;
  $('loadBtn').textContent = 'Loading...';
  try {
    const response = await fetch('/load', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({sid: sessionId, sheet: $('sheetSelect').value})
    });
    const data = await responseData(response);
    setOptions($('groupColumn'), data.columns, 'No group column');
    setOptions($('splitColumn'), data.columns);
    setOptions($('presetColumn'), data.columns, 'Select metal column');
    const guess = data.columns.find(column => /^handle$/i.test(column))
      || data.columns.find(column => /parent|product.?id/i.test(column));
    if (guess) $('groupColumn').value = guess;
    $('sheetInfo').textContent = `${currentFileName} — ${data.sheet}: ${data.rows} rows, ${data.columns.length} columns`;
    renderConditionControls(data.columns);
    clearRules();
    $('workSection').classList.remove('hidden');
    $('dataMessage').className = 'msg';
  } catch (error) {
    showMessage($('dataMessage'), error.message, true);
    return false;
  } finally {
    $('loadBtn').disabled = false;
    $('loadBtn').textContent = 'Load selected sheet';
  }
  return true;
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function previewRules() {
  if (!rules.length) {
    showMessage($('ruleMessage'), 'Add at least one rule first.', true);
    return;
  }
  $('previewBtn').disabled = true;
  $('previewBtn').textContent = 'Calculating...';
  $('ruleMessage').className = 'msg';
  try {
    const response = await fetch('/preview', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify(rulePayload())
    });
    const data = await responseData(response);
    const table = document.createElement('table');
    table.className = 'result-table';
    const header = document.createElement('tr');
    ['Output sheet', 'Products', 'Rows', 'Rule / condition'].forEach(text => {
      const cell = document.createElement('th');
      cell.textContent = text;
      header.appendChild(cell);
    });
    const thead = document.createElement('thead');
    thead.appendChild(header);
    const body = document.createElement('tbody');
    data.results.forEach(result => {
      const row = document.createElement('tr');
      [result.name, result.products, result.rows, result.condition].forEach(value => {
        const cell = document.createElement('td');
        cell.textContent = value;
        row.appendChild(cell);
      });
      body.appendChild(row);
    });
    table.append(thead, body);
    $('previewResults').replaceChildren(table);
    showMessage(
      $('ruleMessage'),
      `Preview ready. Source products: ${data.total_products} | Source rows: ${data.total_rows}.`
    );
  } catch (error) {
    showMessage($('ruleMessage'), error.message, true);
  } finally {
    $('previewBtn').disabled = false;
    $('previewBtn').textContent = 'Preview row counts';
  }
}

async function exportRules() {
  if (!rules.length) {
    showMessage($('ruleMessage'), 'Add at least one rule first.', true);
    return;
  }
  $('exportBtn').disabled = true;
  $('exportBtn').textContent = 'Exporting...';
  $('ruleMessage').className = 'msg';
  try {
    const response = await fetch('/export', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify(rulePayload())
    });
    if (!response.ok) throw new Error((await responseData(response)).error);
    downloadBlob(await response.blob(), 'data_split_result.xlsx');
    showMessage($('ruleMessage'), `Excel export ready: ${response.headers.get('X-Sheet-Count')} worksheets.`);
  } catch (error) {
    showMessage($('ruleMessage'), error.message, true);
  } finally {
    $('exportBtn').disabled = false;
    $('exportBtn').textContent = 'Export rules to Excel';
  }
}

async function splitByColumn(allowMany=false) {
  const column = $('splitColumn').value;
  if (!column) {
    showMessage($('splitMessage'), 'Select a column to split by.', true);
    return;
  }
  $('splitBtn').disabled = true;
  $('splitBtn').textContent = 'Splitting...';
  $('splitMessage').className = 'msg';
  try {
    const response = await fetch('/split', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({sid: sessionId, column, allow_many: allowMany})
    });
    if (response.status === 409) {
      const data = await response.json();
      if (data.confirm_required && window.confirm(`${data.error}\nContinue?`)) {
        $('splitBtn').disabled = false;
        return await splitByColumn(true);
      }
      if (data.confirm_required) showMessage($('splitMessage'), 'Split cancelled.');
      else showMessage($('splitMessage'), data.error || 'Split failed.', true);
      return;
    }
    if (!response.ok) throw new Error((await responseData(response)).error);
    downloadBlob(await response.blob(), 'data_split_by_column.xlsx');
    showMessage($('splitMessage'), `Excel export ready: ${response.headers.get('X-Sheet-Count')} worksheets.`);
  } catch (error) {
    showMessage($('splitMessage'), error.message, true);
  } finally {
    $('splitBtn').disabled = false;
    $('splitBtn').textContent = 'Split by column and download';
  }
}

$('inspectBtn').addEventListener('click', inspectFile);
$('loadBtn').addEventListener('click', loadSheet);
$('addRuleBtn').addEventListener('click', addRule);
$('customWithoutBtn').addEventListener('click', addCustomWithoutRule);
$('presetBtn').addEventListener('click', addMetalPresets);
$('previewBtn').addEventListener('click', previewRules);
$('exportBtn').addEventListener('click', exportRules);
$('clearRulesBtn').addEventListener('click', clearRules);
$('splitBtn').addEventListener('click', () => splitByColumn());
$('fileInput').addEventListener('change', () => {
  sessionId = null;
  $('sheetSelect').disabled = true;
  $('loadBtn').disabled = true;
  $('workSection').classList.add('hidden');
  $('fileInfo').textContent = '';
  $('uploadMessage').className = 'msg';
});
$('sheetSelect').addEventListener('change', () => {
  $('workSection').classList.add('hidden');
  $('dataMessage').className = 'msg';
});
</script>
</body>
</html>
"""


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)