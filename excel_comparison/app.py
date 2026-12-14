import hashlib
import os
import uuid
from io import BytesIO

import pandas as pd
from flask import (
    Flask, abort, flash, redirect, render_template, request,
    send_file, session, url_for
)
from botocore.exceptions import BotoCoreError, ClientError

from comparator import (
    compare_workbooks,
    generate_excel_report,
    build_column_mapping,
)
from bedrock_mapper import suggest_column_mapping
from excel_reader import read_sheet_columns, read_sheet_with_detected_header

app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "change-this-secret-in-production")
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024

# Per-process session workspace. For multi-worker production deployments,
# replace this dictionary with Redis/database-backed storage.
WORKSPACES = {}
ALLOWED_EXTENSIONS = {".xlsx", ".xlsm", ".xls"}


def _workspace():
    workspace_id = session.get("excel_workspace_id")
    if not workspace_id:
        workspace_id = uuid.uuid4().hex
        session["excel_workspace_id"] = workspace_id
    return WORKSPACES.setdefault(workspace_id, {})


def _load_workbook(file_bytes, filename):
    suffix = os.path.splitext(filename or "")[1].lower()
    if suffix not in ALLOWED_EXTENSIONS:
        raise ValueError("Only .xlsx, .xlsm and .xls files are supported.")
    options = (
        {"engine_kwargs": {"read_only": False}}
        if suffix in {".xlsx", ".xlsm"} else {}
    )
    return pd.ExcelFile(BytesIO(file_bytes), **options)


def _prepare_workspace(old_bytes, old_name, new_bytes, new_name, settings):
    old_excel = _load_workbook(old_bytes, old_name)
    new_excel = _load_workbook(new_bytes, new_name)
    old_sheet = settings.get("old_sheet") or old_excel.sheet_names[0]
    if old_sheet not in old_excel.sheet_names:
        old_sheet = old_excel.sheet_names[0]

    df1 = read_sheet_with_detected_header(old_excel, old_sheet)
    sheet_scores = {}
    for candidate in new_excel.sheet_names:
        candidate_columns = read_sheet_columns(new_excel, candidate)
        candidate_frame = pd.DataFrame(columns=candidate_columns)
        candidate_mapping = build_column_mapping(df1, candidate_frame)
        sheet_scores[candidate] = sum(
            value is not None for value in candidate_mapping.values()
        )
    recommended = max(new_excel.sheet_names, key=lambda name: sheet_scores[name])
    new_sheet = settings.get("new_sheet") or recommended
    if new_sheet not in new_excel.sheet_names:
        new_sheet = recommended
    df2 = read_sheet_with_detected_header(new_excel, new_sheet)

    ai_mapping, ai_error = {}, None
    use_bedrock = settings.get("use_bedrock", True)
    model_id = settings.get("model_id", "global.anthropic.claude-sonnet-5-5").strip()
    region = settings.get("region", os.getenv("AWS_DEFAULT_REGION", "ap-south-1")).strip()
    if use_bedrock:
        try:
            ai_mapping = suggest_column_mapping(
                old_columns=list(df1.columns),
                new_columns=list(df2.columns),
                model_id=model_id,
                region=region,
                df_old=df1,
                df_new=df2,
            )
        except (BotoCoreError, ClientError, ValueError) as exc:
            ai_error = str(exc)

    auto_mapping = build_column_mapping(df1, df2, suggested=ai_mapping)
    manual_mapping = settings.get("manual_mapping", {}).copy()

    # Match the original Streamlit implementation's validation and one-to-one ownership.
    for old_col, new_col in list(manual_mapping.items()):
        if old_col not in df1.columns or (new_col is not None and new_col not in df2.columns):
            manual_mapping.pop(old_col, None)
    owners = {}
    for old_col, new_col in manual_mapping.items():
        if new_col is not None:
            owners[new_col] = old_col
    for old_col, new_col in list(manual_mapping.items()):
        if new_col is not None and owners.get(new_col) != old_col:
            manual_mapping.pop(old_col, None)

    effective = auto_mapping.copy()
    for old_col, new_col in manual_mapping.items():
        if new_col is not None:
            for other_col in effective:
                if other_col == old_col:
                    continue
                existing = effective[other_col]
                if isinstance(existing, (list, tuple)):
                    remaining = [match for match in existing if match != new_col]
                    effective[other_col] = remaining[0] if len(remaining) == 1 else remaining or None
                elif existing == new_col:
                    effective[other_col] = None
        effective[old_col] = new_col

    unmatched = [c for c in df2.columns if c not in {
        match for value in effective.values()
        for match in (value if isinstance(value, (list, tuple)) else [value])
        if match is not None
    }]
    workspace = _workspace()
    workspace.update({
        "old_bytes": old_bytes, "new_bytes": new_bytes,
        "old_name": old_name, "new_name": new_name,
        "old_sheet": old_sheet, "new_sheet": new_sheet,
        "old_sheets": old_excel.sheet_names, "new_sheets": new_excel.sheet_names,
        "sheet_scores": sheet_scores, "recommended_sheet": recommended,
        "df1": df1, "df2": df2, "ai_mapping": ai_mapping,
        "ai_error": ai_error, "auto_mapping": auto_mapping,
        "manual_mapping": manual_mapping, "effective_mapping": effective,
        "unmatched_columns": unmatched, "settings": settings,
        "result": None, "report_bytes": None,
    })


@app.get("/health")
def health():
    return {"status": "ok", "service": "Excel Smart Comparator"}


@app.route("/", methods=["GET", "POST"])
def index():
    workspace = _workspace()
    if request.method == "POST":
        try:
            old_upload = request.files.get("old_file")
            new_upload = request.files.get("new_file")
            if not old_upload or not new_upload or not old_upload.filename or not new_upload.filename:
                raise ValueError("Upload both the baseline and updated Excel workbooks.")

            old_bytes, new_bytes = old_upload.read(), new_upload.read()
            settings = {
                "old_sheet": request.form.get("old_sheet") or None,
                "new_sheet": request.form.get("new_sheet") or None,
                "use_bedrock": request.form.get("use_bedrock") == "on",
                "model_id": request.form.get("model_id", "global.anthropic.claude-sonnet-5-5"),
                "region": request.form.get("region", os.getenv("AWS_DEFAULT_REGION", "ap-south-1")),
                "threshold": float(request.form.get("threshold", "0.75")),
                "manual_mapping": {},
            }
            if not 0.50 <= settings["threshold"] <= 1.00:
                raise ValueError("Row match threshold must be between 0.50 and 1.00.")
            _prepare_workspace(old_bytes, old_upload.filename, new_bytes, new_upload.filename, settings)
            flash("Workbooks loaded. Review the worksheet and column mappings below.", "success")
        except Exception as exc:
            flash(f"Could not read the workbooks: {exc}", "error")
        return redirect(url_for("index"))

    dashboard_url = os.getenv("DASHBOARD_URL", "http://127.0.0.1:8002/")
    return render_template("excel_index.html", w=workspace, dashboard_url=dashboard_url)


@app.post("/select-sheets")
def select_sheets():
    w = _workspace()
    if not w.get("old_bytes"):
        abort(400, "Upload both workbooks first.")
    try:
        settings = w["settings"].copy()
        settings["old_sheet"] = request.form.get("old_sheet")
        settings["new_sheet"] = request.form.get("new_sheet")
        settings["use_bedrock"] = request.form.get("use_bedrock") == "on"
        settings["model_id"] = request.form.get("model_id", settings["model_id"])
        settings["region"] = request.form.get("region", settings["region"])
        settings["threshold"] = float(request.form.get("threshold", settings["threshold"]))
        settings["manual_mapping"] = {}
        _prepare_workspace(w["old_bytes"], w["old_name"], w["new_bytes"], w["new_name"], settings)
        flash("Worksheet selection updated and mappings recalculated.", "success")
    except Exception as exc:
        flash(str(exc), "error")
    return redirect(url_for("index"))


@app.post("/mapping")
def update_mapping():
    w = _workspace()
    if not w.get("df1") is not None:
        abort(400, "Upload workbooks first.")
    old_col = request.form.get("old_column")
    new_col = request.form.get("new_column") or None
    if old_col not in w["df1"].columns or (new_col is not None and new_col not in w["df2"].columns):
        abort(400, "Invalid column mapping.")
    manual = w["manual_mapping"].copy()
    for existing_col, existing_match in list(manual.items()):
        if existing_col == old_col or (new_col is not None and existing_match == new_col):
            manual.pop(existing_col, None)
    manual[old_col] = new_col
    settings = w["settings"].copy()
    settings["manual_mapping"] = manual
    # Rebuild mapping without repeating the Bedrock call.
    auto = w["auto_mapping"]
    effective = auto.copy()
    for source, target in manual.items():
        if target is not None:
            for other in effective:
                if other == source:
                    continue
                value = effective[other]
                if isinstance(value, (list, tuple)):
                    remaining = [x for x in value if x != target]
                    effective[other] = remaining[0] if len(remaining) == 1 else remaining or None
                elif value == target:
                    effective[other] = None
        effective[source] = target
    used = {x for value in effective.values() for x in (value if isinstance(value, (list, tuple)) else [value]) if x is not None}
    w["manual_mapping"] = manual
    w["effective_mapping"] = effective
    w["unmatched_columns"] = [c for c in w["df2"].columns if c not in used]
    w["result"] = None
    w["report_bytes"] = None
    w["settings"] = settings
    flash("Manual column mapping updated.", "success")
    return redirect(url_for("index"))


@app.post("/compare")
def compare():
    w = _workspace()
    if w.get("df1") is None or w.get("df2") is None:
        abort(400, "Upload both workbooks first.")
    try:
        threshold = float(w["settings"].get("threshold", 0.75))
        result = compare_workbooks(
            w["df1"], w["df2"],
            mapping=w["effective_mapping"],
            threshold=threshold,
        )
        report = generate_excel_report(result)
        w["result"] = result
        w["report_bytes"] = bytes(report) if not isinstance(report, bytes) else report
        flash("Excel comparison completed successfully.", "success")
    except Exception as exc:
        flash(f"Could not compare these workbooks: {exc}", "error")
    return redirect(url_for("index"))


@app.get("/report")
def download_report():
    w = _workspace()
    if not w.get("report_bytes"):
        abort(404, "No comparison report is available. Run a comparison first.")
    return send_file(
        BytesIO(w["report_bytes"]),
        as_attachment=True,
        download_name="Excel_Comparison_Report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    host = os.getenv("EXCEL_COMPARISON_HOST", "127.0.0.1")
    port = int(os.getenv("EXCEL_COMPARISON_PORT", "8501"))
    app.run(host=host, port=port, debug=os.getenv("FLASK_DEBUG", "false").lower() == "true")
