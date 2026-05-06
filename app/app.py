"""
Flask application: upload PDF → process in memory → download Excel (.xlsx).
"""

from __future__ import annotations

import io
import json
import logging
import tempfile
from pathlib import Path

import pandas as pd
import pymupdf
from flask import Flask, Request, jsonify, make_response, render_template_string, request, send_file
from werkzeug.datastructures import FileStorage
from werkzeug.utils import secure_filename

from app.excel_pipeline.config_loader import load_insurer_configs
from app.excel_pipeline.excel_writer import write_consolidated_excel
from app.excel_pipeline.processor import InsurerBatchProcessor
from app.extractor.mapper import rows_to_output_dataframe
from app.extractor.pdf_parser import extract_upload_bytes

logger = logging.getLogger(__name__)

BASE_DIR = Path(__file__).resolve().parent.parent
OUTPUT_DIR = BASE_DIR / "output"
EXCEL_CONFIG_PATH = BASE_DIR / "app" / "config" / "insurers.json"


def download_excel_filename(original_name: str) -> str:
    """Human-friendly Excel name from uploaded PDF filename."""
    safe = secure_filename(original_name or "upload.pdf")
    stem = Path(safe).stem or "commission"
    return f"{stem}_commission.xlsx"


def merged_excel_download_name(parts: list[str]) -> str:
    """Stable name when several PDFs are merged into one workbook."""
    if len(parts) == 1:
        return download_excel_filename(parts[0])
    stem0 = Path(secure_filename(parts[0]) or "upload.pdf").stem or "commission"
    return f"{stem0}_plus_{len(parts) - 1}_more_commission.xlsx"


def collect_uploaded_pdf_files(req: Request) -> list[FileStorage]:
    """
    Normalize single- or multi-file uploads (field name pdf or file).
    """
    uploads = [f for f in req.files.getlist("pdf") if getattr(f, "filename", "")]
    if not uploads:
        uploads = [f for f in req.files.getlist("file") if getattr(f, "filename", "")]
    if uploads:
        return uploads
    one = req.files.get("pdf") or req.files.get("file")
    return [one] if one and one.filename else []


def collect_excel_batches(req: Request) -> list[tuple[str, list[FileStorage]]]:
    """Collect insurer/file groups from dynamic multi-batch form."""
    batches: list[tuple[str, list[FileStorage]]] = []
    indexed_batches: list[tuple[int, str, list[FileStorage]]] = []
    for form_key in req.form.keys():
        if not form_key.startswith("excel_insurer_"):
            continue
        suffix = form_key.removeprefix("excel_insurer_")
        if not suffix.isdigit():
            continue
        idx = int(suffix)
        insurer_key = (req.form.get(form_key) or "").strip()
        files = [
            f
            for f in req.files.getlist(f"excel_files_{idx}")
            if getattr(f, "filename", "")
        ]
        if insurer_key and files:
            indexed_batches.append((idx, insurer_key, files))

    if indexed_batches:
        indexed_batches.sort(key=lambda item: item[0])
        batches = [(insurer_key, files) for _, insurer_key, files in indexed_batches]

    # Backward compatible with old form names.
    if not batches:
        insurer_key = (req.form.get("excel_insurer") or "").strip()
        files = [f for f in req.files.getlist("excel_files") if getattr(f, "filename", "")]
        if insurer_key and files:
            batches.append((insurer_key, files))
    return batches


def save_excel_uploads(files: list[FileStorage]) -> list[Path]:
    saved_paths: list[Path] = []
    for upload in files:
        suffix = Path(upload.filename or "").suffix or ".xlsx"
        with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as tmp_file:
            tmp_file.write(upload.read())
            saved_paths.append(Path(tmp_file.name))
    return saved_paths


def configure_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s [%(name)s] %(message)s",
    )


def create_app() -> Flask:
    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = 80 * 1024 * 1024
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    if not EXCEL_CONFIG_PATH.exists():
        raise FileNotFoundError(f"Excel insurer config missing: {EXCEL_CONFIG_PATH}")
    insurer_configs = load_insurer_configs(EXCEL_CONFIG_PATH)

    INDEX_HTML = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Finance Converter Hub</title>
  <style>
    * { box-sizing: border-box; }
    body { margin: 0; min-height: 100vh; font-family: "Segoe UI", system-ui, sans-serif; background: #f1f5f9; color: #0f172a; padding: 20px; }
    .card { background: #fff; max-width: 980px; margin: 0 auto; border-radius: 16px; box-shadow: 0 15px 35px rgba(15,23,42,.12); padding: 24px; }
    h1 { margin: 0 0 8px; font-size: 1.6rem; }
    .sub { margin: 0 0 18px; color: #475569; }
    .tabs { display: flex; gap: 8px; margin-bottom: 14px; }
    .tab-btn { border: 1px solid #cbd5e1; background: #f8fafc; color: #1e293b; padding: 9px 14px; border-radius: 10px; cursor: pointer; font-weight: 600; }
    .tab-btn.active { background: #0d9488; border-color: #0d9488; color: #fff; }
    .mode-section { display: none; }
    .mode-section.active { display: block; }
    .panel { border: 1px solid #e2e8f0; border-radius: 12px; background: #f8fafc; padding: 14px; margin-bottom: 12px; }
    .panel h3 { margin: 0 0 8px; font-size: 1rem; }
    .field { margin-bottom: 10px; }
    .field label { display: block; margin-bottom: 6px; font-weight: 600; color: #334155; }
    .field select, .field input[type=file] { width: 100%; padding: 9px 10px; border-radius: 10px; border: 1px solid #cbd5e1; background: #fff; }
    .row { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; }
    button { border: none; border-radius: 10px; cursor: pointer; padding: 10px 14px; font-weight: 600; }
    button.primary { background: #0d9488; color: #fff; }
    button.secondary { background: #e2e8f0; color: #0f172a; }
    button.danger { background: #fee2e2; color: #991b1b; }
    .status-panel { display: none; margin-top: 12px; padding: 12px; border-radius: 10px; border: 1px solid #86efac; background: #f0fdf4; color: #14532d; }
    .status-panel.error { border-color: #fecaca; background: #fef2f2; color: #7f1d1d; }
    .muted { color: #64748b; font-size: 0.9rem; }
  </style>
</head>
<body>
  <div class="card">
    <h1>Finance Conversion Portal</h1>
    <p class="sub">Upload and process PDF or Excel files. In Excel mode, you can add multiple insurers in one run and get one consolidated output.</p>
    <form action="/upload" method="post" enctype="multipart/form-data" id="mainForm">
      <input type="hidden" id="modeField" name="mode" value="excel">
      <div class="tabs">
        <button type="button" class="tab-btn" id="tabPdf">PDF Flow</button>
        <button type="button" class="tab-btn active" id="tabExcel">Excel Flow</button>
      </div>

      <section id="pdfSection" class="mode-section">
        <div class="panel">
          <h3>PDF Upload</h3>
          <div class="field">
            <label for="pdf_insurer">Select insurer</label>
            <select id="pdf_insurer" name="pdf_insurer">
              <option value="united_india">United India</option>
              <option value="oriental">Oriental</option>
            </select>
          </div>
          <div class="field">
            <label for="pdf">Select PDF file(s)</label>
            <input type="file" name="pdf" id="pdf" accept="application/pdf,.pdf" multiple>
          </div>
          <div class="field">
            <label><input type="checkbox" name="preview" value="1" id="preview"> Preview first 40 rows in browser</label>
          </div>
        </div>
      </section>

      <section id="excelSection" class="mode-section active">
        <div class="panel">
          <h3>Excel Multi-Insurer Upload</h3>
          <p class="muted">Add one or more insurer batches. Each batch can include multiple files for that insurer.</p>
          <div id="excelBatches"></div>
          <div class="row">
            <button type="button" id="addBatchBtn" class="secondary">+ Add Another Insurer</button>
          </div>
        </div>
      </section>

      <button class="primary" type="submit" id="submitBtn">Process and Download</button>
    </form>
    <div id="statusPanel" class="status-panel"></div>
  </div>
  <script>
    var insurers = {{ insurers_json|safe }};
    var currentMode = 'excel';
    var batchIndex = 0;

    function setStatus(message, isError) {
      var panel = document.getElementById('statusPanel');
      panel.textContent = message;
      panel.classList.remove('error');
      if (isError) panel.classList.add('error');
      panel.style.display = 'block';
    }

    function switchMode(nextMode) {
      currentMode = nextMode;
      document.getElementById('modeField').value = nextMode;
      document.getElementById('pdfSection').classList.toggle('active', nextMode === 'pdf');
      document.getElementById('excelSection').classList.toggle('active', nextMode === 'excel');
      document.getElementById('tabPdf').classList.toggle('active', nextMode === 'pdf');
      document.getElementById('tabExcel').classList.toggle('active', nextMode === 'excel');
      document.getElementById('pdf').required = nextMode === 'pdf';
      var fileInputs = document.querySelectorAll('#excelBatches input[type=file]');
      fileInputs.forEach(function(input, idx){ input.required = nextMode === 'excel' && idx === 0; });
    }

    function insurerOptionsHtml() {
      return insurers.map(function(i){
        return '<option value="' + i.key + '">' + i.name + ' (' + i.key + ')</option>';
      }).join('');
    }

    function renderSelectedFiles(input) {
      var targetId = input.getAttribute('data-file-list-id');
      if (!targetId) return;
      var target = document.getElementById(targetId);
      if (!target) return;
      var files = input.files ? Array.from(input.files) : [];
      if (!files.length) {
        target.textContent = 'No files selected';
        return;
      }
      target.textContent = files.map(function(file){ return file.name; }).join(', ');
    }

    function syncBatchLabelsAndRequirements() {
      var cards = Array.from(document.querySelectorAll('#excelBatches .panel[data-batch-card="1"]'));
      cards.forEach(function(card, i) {
        var title = card.querySelector('h3');
        if (title) title.textContent = 'Batch ' + (i + 1);
      });
      var fileInputs = cards
        .map(function(card){ return card.querySelector('input[type=file]'); })
        .filter(function(input){ return !!input; });
      fileInputs.forEach(function(input, i) {
        input.required = currentMode === 'excel' && i === 0;
      });
    }

    function addExcelBatch() {
      var wrapper = document.getElementById('excelBatches');
      var idx = batchIndex++;
      var card = document.createElement('div');
      card.className = 'panel';
      card.setAttribute('data-batch-card', '1');
      var fileListId = 'excel_file_list_' + idx;
      card.innerHTML =
        '<h3>Batch</h3>' +
        '<div class="field"><label>Insurer</label><select name="excel_insurer_' + idx + '">' + insurerOptionsHtml() + '</select></div>' +
        '<div class="field"><label>Excel files</label><input type="file" name="excel_files_' + idx + '" accept=".xlsx,.xls,.xlsm" multiple data-file-list-id="' + fileListId + '"><p class="muted" id="' + fileListId + '">No files selected</p></div>' +
        '<button type="button" class="danger remove-batch-btn">Remove Batch</button>';
      wrapper.appendChild(card);
      var fileInput = card.querySelector('input[type=file]');
      fileInput.addEventListener('change', function() {
        renderSelectedFiles(fileInput);
      });
      card.querySelector('.remove-batch-btn').addEventListener('click', function() {
        card.remove();
        syncBatchLabelsAndRequirements();
      });
      syncBatchLabelsAndRequirements();
    }

    function parseDownloadName(dispositionHeader) {
      if (!dispositionHeader) return 'output.xlsx';
      var match = dispositionHeader.match(/filename\\*=UTF-8''([^;]+)|filename="([^"]+)"/i);
      if (!match) return 'output.xlsx';
      var rawName = match[1] || match[2] || 'output.xlsx';
      try { return decodeURIComponent(rawName); } catch (_) { return rawName; }
    }

    function triggerDownload(blob, filename) {
      var url = window.URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url;
      a.download = filename || 'output.xlsx';
      document.body.appendChild(a);
      a.click();
      a.remove();
      window.URL.revokeObjectURL(url);
    }

    async function submitWithSummary(e) {
      var previewChecked = document.getElementById('preview').checked;
      if (currentMode === 'pdf' && previewChecked) return;
      e.preventDefault();

      var submitBtn = document.getElementById('submitBtn');
      var formData = new FormData(document.getElementById('mainForm'));
      submitBtn.disabled = true;
      submitBtn.textContent = 'Processing...';

      try {
        var res = await fetch('/upload', { method: 'POST', body: formData });
        if (!res.ok) {
          var errText = 'Request failed.';
          var ctype = res.headers.get('content-type') || '';
          if (ctype.indexOf('application/json') >= 0) {
            var errJson = await res.json();
            errText = errJson.error || JSON.stringify(errJson);
          } else {
            errText = await res.text();
          }
          setStatus(errText, true);
          return;
        }

        var processedRows = res.headers.get('X-Processed-Rows') || '0';
        var sourceCount = res.headers.get('X-Source-Excel-Count') || res.headers.get('X-Source-Pdf-Count') || '0';
        var insurerCount = res.headers.get('X-Source-Insurer-Count');
        var insurerInfo = insurerCount ? (' | Insurers: ' + insurerCount) : '';
        setStatus('Success | Mode: ' + currentMode.toUpperCase() + insurerInfo + ' | Source files: ' + sourceCount + ' | Rows: ' + processedRows, false);

        var blob = await res.blob();
        triggerDownload(blob, parseDownloadName(res.headers.get('Content-Disposition')));
      } catch (err) {
        setStatus('Unexpected error: ' + (err && err.message ? err.message : String(err)), true);
      } finally {
        submitBtn.disabled = false;
        submitBtn.textContent = 'Process and Download';
      }
    }

    document.getElementById('tabPdf').addEventListener('click', function(){ switchMode('pdf'); });
    document.getElementById('tabExcel').addEventListener('click', function(){ switchMode('excel'); });
    document.getElementById('addBatchBtn').addEventListener('click', addExcelBatch);
    document.getElementById('mainForm').addEventListener('submit', submitWithSummary);
    addExcelBatch();
    switchMode('excel');
  </script>
</body>
</html>
"""

    PREVIEW_TMPL = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Preview — Commission extract</title>
  <style>
    body { font-family: system-ui, sans-serif; margin: 0; padding: 24px; background: #f8fafc;
      max-width: 1100px; margin-left: auto; margin-right: auto; color: #0f172a; }
    table.preview { border-collapse: collapse; font-size: 13px; width: 100%; background: #fff; border-radius: 8px;
      overflow: hidden; box-shadow: 0 8px 24px rgba(0,0,0,.08); }
    table.preview th, table.preview td { border: 1px solid #e2e8f0; padding: 8px 10px; }
    table.preview th { background: #0d9488; color: #fff; font-weight: 600; }
    .muted { color: #64748b; font-size: 0.92rem; }
    .banner { padding: 12px 16px; border-radius: 10px; margin-bottom: 16px;
      {% if rows == 0 %}background:#fff7ed;border:1px solid #fdba74;{% else %}background:#ecfdf5;border:1px solid #6ee7b7;{% endif %} }
    a.download { display: inline-block; margin-top: 12px; padding: 10px 18px; background: #0d9488; color: #fff;
      text-decoration: none; border-radius: 8px; font-weight: 600; }
  </style>
</head>
<body>
  <div class="banner">
    <strong>{{ pdf_count }}</strong> PDF(s): {{ filenames_note }}<br>
    <strong>Combined data rows extracted:</strong> {{ rows }}
    {% if rows == 0 %}
    <p class="muted" style="margin:8px 0 0">No table matched the expected commission columns in any of these PDFs. The workbook
       would contain headers only.</p>
    {% endif %}
  </div>
  <p><a class="download" href="#" onclick="window.history.back();return false;">← Back to upload</a></p>
  <p class="muted">Showing up to <strong>40</strong> rows. For full data, submit again without preview.</p>
  <div style="overflow-x:auto">{{ table_html|safe }}</div>
</body>
</html>"""

    @app.route("/", methods=["GET"])
    def index():
        sorted_insurers = sorted(
            insurer_configs.items(), key=lambda item: item[1].insurer_name.lower()
        )
        insurers_payload = [
            {"key": insurer_key, "name": insurer.insurer_name}
            for insurer_key, insurer in sorted_insurers
        ]
        return render_template_string(INDEX_HTML, insurers_json=json.dumps(insurers_payload))

    @app.route("/upload", methods=["POST"])
    def upload():
        mode = (request.form.get("mode") or "pdf").strip().lower()
        if mode == "excel":
            excel_batches = collect_excel_batches(request)
            if not excel_batches:
                return jsonify({"error": "No Excel insurer batches uploaded. Add insurer and files."}), 400

            all_batches: list[pd.DataFrame] = []
            all_temp_paths: list[Path] = []
            total_uploaded_files = 0
            processed_insurers: list[str] = []
            try:
                for batch_no, (insurer_key, excel_uploads) in enumerate(excel_batches, start=1):
                    if insurer_key not in insurer_configs:
                        return jsonify({"error": f"Batch {batch_no}: invalid insurer selected."}), 400
                    if not excel_uploads:
                        return jsonify({"error": f"Batch {batch_no}: no Excel files uploaded."}), 400

                    insurer = insurer_configs[insurer_key]
                    temp_paths = save_excel_uploads(excel_uploads)
                    all_temp_paths.extend(temp_paths)
                    total_uploaded_files += len(excel_uploads)

                    processor = InsurerBatchProcessor(insurer)
                    output_df = processor.process_files(temp_paths)
                    if output_df.empty:
                        logger.warning("Batch %d produced no rows for insurer %s", batch_no, insurer.insurer_name)
                        continue

                    all_batches.append(output_df)
                    processed_insurers.append(insurer.insurer_name)

                if not all_batches:
                    return jsonify({"error": "No valid tables/records found for uploaded insurer batches."}), 400

                consolidated_df = pd.concat(all_batches, ignore_index=True).reset_index(drop=True)
                if "Sr No" in consolidated_df.columns:
                    consolidated_df["Sr No"] = range(1, len(consolidated_df) + 1)

                with tempfile.TemporaryDirectory() as td:
                    output_path = Path(td) / "consolidated_output.xlsx"
                    write_consolidated_excel(consolidated_df, output_path)
                    data = output_path.read_bytes()

                excel_buf = io.BytesIO(data)
                excel_buf.seek(0)
                download_name = "multi_insurer_consolidated_output.xlsx"
                response = send_file(
                    excel_buf,
                    mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    as_attachment=True,
                    download_name=download_name,
                )
                response.headers["X-Processed-Rows"] = str(len(consolidated_df))
                response.headers["X-Source-Excel-Count"] = str(total_uploaded_files)
                response.headers["X-Source-Insurer-Count"] = str(len(set(processed_insurers)))
                response.headers["X-Flow-Mode"] = "excel"
                return response
            finally:
                for p in all_temp_paths:
                    try:
                        p.unlink(missing_ok=True)
                    except Exception:
                        logger.warning("Could not remove temp file: %s", p)

        pdf_insurer = (request.form.get("pdf_insurer") or "united_india").strip().lower()
        if pdf_insurer == "oriental":
            dev_html = """<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>Development Phase</title>
<style>
body { margin:0; min-height:100vh; display:flex; align-items:center; justify-content:center; font-family:Segoe UI, system-ui; background:#f8fafc; color:#0f172a; }
.box { background:#fff; border:1px solid #cbd5e1; border-radius:14px; padding:24px 28px; box-shadow:0 14px 32px rgba(15,23,42,.1); max-width:560px; }
h2 { margin:0 0 8px; color:#0f766e; } p { margin:0; color:#334155; line-height:1.5; }
a { display:inline-block; margin-top:14px; color:#0d9488; text-decoration:none; font-weight:600; }
</style></head><body><div class="box"><h2>Oriental flow is in development phase</h2><p>Please select United India to run the current PDF processing logic.</p><a href="/">Back to home</a></div></body></html>"""
            return make_response(dev_html, 200)

        file_list = collect_uploaded_pdf_files(request)
        if not file_list:
            logger.warning("Upload missing PDF(s).")
            return jsonify({"error": "No PDF file uploaded."}), 400

        preview = request.form.get("preview") == "1" or request.args.get("preview") == "1"
        combined_rows: list[dict[str, object]] = []
        source_names: list[str] = []

        for fh in file_list:
            fname = fh.filename or "upload.pdf"
            raw = fh.read()
            if not raw:
                logger.warning("Empty upload: %s", fname)
                return jsonify({"error": "Empty file.", "file": fname}), 400
            if not raw.startswith(b"%PDF"):
                logger.error("Invalid PDF signature: %s", fname)
                return jsonify({"error": "Invalid PDF upload (missing %PDF header).", "file": fname}), 400

            try:
                preview_doc = pymupdf.open(stream=raw, filetype="pdf")
                preview_doc.close()
            except Exception as e:
                logger.error("Unreadable PDF %s: %s", fname, e)
                return jsonify({"error": "Unreadable or corrupt PDF.", "file": fname, "detail": str(e)}), 400

            parsed = extract_upload_bytes(raw, filename=fname)
            logger.info(
                "Upload PDF=%s valid_table_found=%s row_count=%d",
                fname,
                bool(parsed.matched_headers),
                len(parsed.rows),
            )
            combined_rows.extend(parsed.rows)
            source_names.append(fname)

        df = rows_to_output_dataframe(combined_rows)
        excel_buf = io.BytesIO()

        try:
            with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="Commission")
            excel_buf.seek(0)
        except Exception as e:
            logger.exception(
                "Excel build failed (%d PDF(s)): %s",
                len(source_names),
                e,
            )
            return jsonify({"error": "Failed to generate Excel.", "detail": str(e)}), 500

        out_name = merged_excel_download_name(source_names)
        filenames_note = "; ".join(source_names[:14]) + ("; …" if len(source_names) > 14 else "")
        pdf_count = len(source_names)

        if preview:
            table_html = df.head(40).to_html(classes="preview", border=0, na_rep="")
            page = render_template_string(
                PREVIEW_TMPL,
                filenames_note=filenames_note,
                pdf_count=pdf_count,
                rows=len(df),
                table_html=table_html,
            )
            resp = make_response(page)
            resp.headers["X-Excel-Rows"] = str(len(df))
            resp.headers["X-Download-Filename"] = out_name
            return resp

        resp = send_file(
            excel_buf,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=out_name,
        )
        resp.headers["X-Processed-Rows"] = str(len(df))
        resp.headers["X-Source-Pdf-Count"] = str(pdf_count)
        resp.headers["X-Flow-Mode"] = "pdf"
        resp.headers["X-Insurer"] = "United India"
        return resp

    @app.route("/health", methods=["GET"])
    def health():
        return jsonify({"status": "ok"})

    return app


def main() -> None:
    configure_logging()
    app.run(host="0.0.0.0", port=5000, debug=False)


# WSGI / platform entry: gunicorn "app.app:app" or `app` script in pyproject.toml
app = create_app()


if __name__ == "__main__":
    main()
