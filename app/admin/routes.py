"""Admin blueprint: mapping editor for PDF and Excel insurers."""

from __future__ import annotations

import json

from flask import Blueprint, current_app, jsonify, redirect, render_template_string, request, url_for

from app.admin.auth import admin_required, is_admin_authenticated, login_admin, logout_admin, verify_admin_password
from app.admin.config_service import (
    get_insurer_display_name,
    get_mapping_table,
    list_excel_insurers,
    list_pdf_formats,
    list_pdf_insurers,
    save_mapping_table,
)

admin_bp = Blueprint("admin", __name__, url_prefix="/admin")

_STYLES = """
*{box-sizing:border-box}
body{margin:0;font-family:"Segoe UI",system-ui,sans-serif;background:#f1f5f9;color:#0f172a}
.topbar{display:flex;justify-content:space-between;align-items:center;padding:14px 20px;background:#0f172a;color:#fff}
.topbar a{color:#99f6e4;text-decoration:none;font-weight:600}
.wrap{max-width:1100px;margin:24px auto;padding:0 16px}
.card{background:#fff;border-radius:14px;padding:20px;box-shadow:0 10px 28px rgba(15,23,42,.1);margin-bottom:16px}
h1,h2{margin:0 0 10px}
.muted{color:#64748b;font-size:.92rem}
.btn-row{display:flex;flex-wrap:wrap;gap:10px;margin-top:12px}
button,.btn{border:none;border-radius:10px;padding:10px 16px;font-weight:600;cursor:pointer;text-decoration:none;display:inline-block}
.btn-primary{background:#0d9488;color:#fff}
.btn-secondary{background:#e2e8f0;color:#0f172a}
.insurer-btn{background:#f8fafc;border:1px solid #cbd5e1;color:#0f172a}
.insurer-btn.active{background:#0d9488;color:#fff;border-color:#0d9488}
table.mapping{width:100%;border-collapse:collapse;font-size:14px}
table.mapping th,table.mapping td{border:1px solid #e2e8f0;padding:8px 10px}
table.mapping th{background:#0d9488;color:#fff;text-align:left}
table.mapping.editing td.editable{background:#fffbeb}
.toolbar{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:12px;align-items:center}
.login-box{max-width:400px;margin:80px auto}
.field{margin-bottom:12px}
.field input{width:100%;padding:10px;border-radius:10px;border:1px solid #cbd5e1}
.error{color:#b91c1c;margin-top:8px}
.modal{display:none;position:fixed;inset:0;background:rgba(15,23,42,.45);align-items:center;justify-content:center;z-index:50}
.modal.show{display:flex}
.modal-card{background:#fff;border-radius:12px;padding:20px;max-width:420px;width:90%}
.header-row{display:flex;justify-content:flex-end;margin-bottom:8px}
.btn-admin{background:#1e293b;color:#fff;border:1px solid #475569;padding:8px 14px;border-radius:8px;font-weight:600;text-decoration:none;font-size:.9rem}
"""

LOGIN_HTML = """<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>Admin Login</title>
<style>""" + _STYLES + """</style></head><body>
<div class="login-box card"><h1>Admin Login</h1>
<p class="muted">Enter the admin password to manage insurer mappings.</p>
<form method="post"><div class="field"><label>Password</label>
<input type="password" name="password" required autofocus></div>
<button type="submit" class="btn-primary">Sign in</button>
{% if error %}<p class="error">{{ error }}</p>{% endif %}
<p style="margin-top:14px"><a href="{{ url_for('index') }}">Back to OCR</a></p>
</form></div></body></html>"""

ADMIN_HOME_HTML = """<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>Admin</title>
<style>""" + _STYLES + """</style></head><body>
<header class="topbar"><a href="{{ url_for('index') }}">Back to OCR</a>
<span>Admin - Insurer Mappings</span>
<a href="{{ url_for('admin.logout') }}">Logout</a></header>
<div class="wrap">
<div class="card"><h1>Select input type</h1>
<p class="muted">Choose PDF or Excel, then pick an insurer.</p>
<div class="btn-row">
<a class="btn btn-secondary" href="{{ url_for('admin.home', input_type='pdf') }}">PDF</a>
<a class="btn btn-secondary" href="{{ url_for('admin.home', input_type='excel') }}">Excel</a>
</div></div>
{% if input_type %}
<div class="card"><h2>{{ input_type|upper }} insurers</h2>
<div class="btn-row">{% for ins in insurers %}
<a class="btn insurer-btn" href="{{ url_for('admin.mapping', input_type=input_type, insurer=ins.key) }}">{{ ins.name }}</a>
{% endfor %}</div></div>{% endif %}
</div></body></html>"""

MAPPING_HTML = """<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>Mapping</title>
<style>""" + _STYLES + """</style></head><body>
<header class="topbar"><a href="{{ url_for('index') }}">Back to OCR</a>
<span>{{ insurer_name }}</span>
<a href="{{ url_for('admin.logout') }}">Logout</a></header>
<div class="wrap"><div class="card">
<p><a href="{{ url_for('admin.home', input_type=input_type) }}">All insurers</a></p>
<h1>{{ insurer_name }} ({{ input_type|upper }})</h1>
<p class="muted" id="mappingHint">Current field mappings configured for this insurer.</p>
{% if formats|length > 1 %}<div class="btn-row">{% for f in formats %}
<a class="btn insurer-btn {% if f.id == format_id %}active{% endif %}"
 href="{{ url_for('admin.mapping', input_type=input_type, insurer=insurer_key, format=f.id) }}">{{ f.name }}</a>
{% endfor %}</div>{% endif %}
<div class="toolbar">
<button type="button" class="btn-primary" id="editBtn">Edit mapping</button>
<button type="button" class="btn-secondary" id="saveBtn" disabled>Save</button>
<span class="muted" id="statusMsg"></span></div>
<table class="mapping" id="mappingTable"><thead><tr>
<th>Input schema (source file)</th><th>Output schema</th>
</tr></thead><tbody id="mappingBody"></tbody></table>
</div>
<div class="modal" id="confirmModal"><div class="modal-card">
<h2>Confirm save</h2>
<p>Do you really want to save the latest mapping?</p>
<div class="btn-row">
<button type="button" class="btn-primary" id="confirmYes">Yes</button>
<button type="button" class="btn-secondary" id="confirmNo">No</button>
</div></div></div>
</div>
<script>
const inputType={{ input_type_json|safe }};
const insurerKey={{ insurer_key_json|safe }};
const formatId={{ format_id_json|safe }};
const table=document.getElementById("mappingTable");
const body=document.getElementById("mappingBody");
const editBtn=document.getElementById("editBtn");
const saveBtn=document.getElementById("saveBtn");
const statusMsg=document.getElementById("statusMsg");
const modal=document.getElementById("confirmModal");
let editing=false, rows=[];
function esc(s){return String(s||"").replace(/&/g,"&amp;").replace(/</g,"&lt;");}
function renderTable(){
  body.innerHTML=rows.map(function(r){
    return "<tr><td class='editable' data-field='input'>"+esc(r.input)+
    "</td><td class='editable' data-field='output'>"+esc(r.output)+"</td></tr>";
  }).join("");
}
async function loadMapping(){
  const q=new URLSearchParams({input_type:inputType,insurer:insurerKey});
  if(formatId) q.set("format",formatId);
  const res=await fetch("/admin/api/mapping?"+q);
  const data=await res.json();
  rows=data.rows||[];
  const hint=document.getElementById("mappingHint");
  if(hint){
    hint.textContent="Current field mappings ("+rows.length+" pair"+(rows.length===1?"":"s")+") — source column → output column.";
  }
  renderTable();
}
editBtn.onclick=function(){
  editing=!editing;
  table.classList.toggle("editing",editing);
  editBtn.textContent=editing?"Stop editing":"Edit mapping";
  saveBtn.disabled=!editing;
  body.querySelectorAll("td.editable").forEach(function(td){
    td.contentEditable=editing?"true":"false";
  });
};
saveBtn.onclick=function(){ if(editing) modal.classList.add("show"); };
document.getElementById("confirmNo").onclick=function(){ modal.classList.remove("show"); };
document.getElementById("confirmYes").onclick=async function(){
  modal.classList.remove("show");
  body.querySelectorAll("tr").forEach(function(tr,i){
    rows[i]={
      input:(tr.querySelector("[data-field=input]").textContent||"").trim(),
      output:(tr.querySelector("[data-field=output]").textContent||"").trim()
    };
  });
  const res=await fetch("/admin/api/mapping/save",{
    method:"POST",
    headers:{"Content-Type":"application/json"},
    body:JSON.stringify({input_type:inputType,insurer:insurerKey,format:formatId,rows:rows})
  });
  const data=await res.json();
  if(res.ok){
    statusMsg.textContent="Mapping saved successfully.";
    await loadMapping();
  } else {
    statusMsg.textContent=data.error||"Save failed.";
  }
};
loadMapping();
</script></body></html>"""



@admin_bp.route("/login", methods=["GET", "POST"])
def login():
    if is_admin_authenticated():
        return redirect(url_for("admin.home"))
    error = None
    if request.method == "POST":
        if verify_admin_password(request.form.get("password", "")):
            login_admin()
            return redirect(url_for("admin.home"))
        error = "Invalid password. Access denied."
    return render_template_string(LOGIN_HTML, error=error)


@admin_bp.route("/logout")
def logout():
    logout_admin()
    return redirect(url_for("index"))


@admin_bp.route("/")
@admin_bp.route("/home")
@admin_required
def home():
    input_type = (request.args.get("input_type") or "").strip().lower()
    insurers: list[dict[str, str]] = []
    if input_type == "pdf":
        insurers = list_pdf_insurers()
    elif input_type == "excel":
        insurers = list_excel_insurers()
    return render_template_string(ADMIN_HOME_HTML, input_type=input_type, insurers=insurers)


@admin_bp.route("/mapping/<input_type>/<insurer>")
@admin_required
def mapping(input_type: str, insurer: str):
    input_type = input_type.strip().lower()
    if input_type not in ("pdf", "excel"):
        return redirect(url_for("admin.home"))
    format_id = (request.args.get("format") or "").strip()
    formats = list_pdf_formats(insurer) if input_type == "pdf" else []
    if input_type == "pdf" and not format_id and formats:
        format_id = formats[0].get("id", "")
    if format_id in ("default", "Standard"):
        format_id = ""
    return render_template_string(
        MAPPING_HTML,
        input_type=input_type,
        insurer_key=insurer,
        insurer_name=get_insurer_display_name(input_type, insurer),
        format_id=format_id,
        formats=formats,
        input_type_json=json.dumps(input_type),
        insurer_key_json=json.dumps(insurer),
        format_id_json=json.dumps(format_id),
    )


@admin_bp.route("/api/mapping")
@admin_required
def api_get_mapping():
    input_type = (request.args.get("input_type") or "").strip().lower()
    insurer = (request.args.get("insurer") or "").strip()
    format_id = (request.args.get("format") or "").strip()
    if input_type not in ("pdf", "excel") or not insurer:
        return jsonify({"error": "Invalid parameters"}), 400
    try:
        return jsonify(
            {
                "rows": get_mapping_table(input_type, insurer, format_id),
                "insurer_name": get_insurer_display_name(input_type, insurer),
            }
        )
    except KeyError as exc:
        return jsonify({"error": str(exc)}), 404


@admin_bp.route("/api/mapping/save", methods=["POST"])
@admin_required
def api_save_mapping():
    payload = request.get_json(silent=True) or {}
    input_type = (payload.get("input_type") or "").strip().lower()
    insurer = (payload.get("insurer") or "").strip()
    format_id = (payload.get("format") or "").strip()
    rows = payload.get("rows") or []
    if input_type not in ("pdf", "excel") or not insurer:
        return jsonify({"error": "Invalid parameters"}), 400
    if not isinstance(rows, list):
        return jsonify({"error": "Invalid rows"}), 400
    try:
        save_mapping_table(input_type, insurer, rows, format_id)
        refresh = getattr(current_app, "refresh_insurer_configs", None)
        if callable(refresh):
            refresh()
        return jsonify({"ok": True})
    except KeyError as exc:
        return jsonify({"error": str(exc)}), 404
    except OSError as exc:
        return jsonify({"error": str(exc)}), 500
