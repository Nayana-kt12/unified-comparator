import os
import logging
from datetime import date, datetime

from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request, send_file

from bedrock_analyzer import BedrockAnalyzer, BedrockConfigurationError
from comparison_service import ComparisonService
from attendance_mismatch import build_mismatch_table
from excel_report import ExcelReport
from plant_mapping_data_access_object import PlantMappingDataAccessObject


load_dotenv()

app = Flask(__name__)
logger = logging.getLogger(__name__)


@app.route("/", methods=["GET"])
def index():
    dashboard_url = os.getenv("DASHBOARD_URL", "http://127.0.0.1:8002/")
    return render_template("index.html", dashboard_url=dashboard_url)


@app.route("/api/plants", methods=["GET"])
def get_plants():
    try:
        plant_codes = PlantMappingDataAccessObject().get_plant_codes()
        return jsonify(plant_codes)
    except Exception:
        logger.exception("Could not load Lumax plant codes")
        return jsonify(error="Unable to load plant codes. Check the server logs."), 500


@app.route("/api/mappings", methods=["GET"])
def get_mappings():
    plant_code = request.args.get("plant_code", "").strip()
    if not plant_code:
        return jsonify(error="Select a plant code."), 400

    try:
        mappings = PlantMappingDataAccessObject().get_mappings_for_plant(plant_code)
        return jsonify(mappings)
    except Exception:
        logger.exception("Could not load plant mappings")
        return jsonify(error="Unable to load plant mappings. Check the server logs."), 500


@app.route("/api/analyze-attendance", methods=["POST"])
def analyze_attendance():
    selection = request.get_json(silent=True)
    if not isinstance(selection, dict):
        return jsonify(error="Provide the selected plant and code values as JSON."), 400

    plant_code = str(selection.get("plant_code", "")).strip()
    company_code_value = str(selection.get("company_code", "")).strip()
    plant_id_value = str(selection.get("plant_id", "")).strip()
    from_date_value = str(selection.get("from_date", "")).strip()
    to_date_value = str(selection.get("to_date", "")).strip()

    if not all((plant_code, company_code_value, plant_id_value)):
        return jsonify(error="Select a plant and its Mantra and Lumax codes."), 400

    try:
        company_code = int(company_code_value)
        plant_id = int(plant_id_value)
    except ValueError:
        return jsonify(error="Mantra company code and Lumax plant ID must be numeric."), 400

    try:
        mappings = PlantMappingDataAccessObject().get_mappings_for_plant(plant_code)
    except Exception:
        logger.exception("Could not validate attendance plant mapping")
        return jsonify(error="Unable to validate the plant mapping. Check the server logs."), 500

    valid_pair = any(
        mapping["mantra_company_code"] == company_code
        and mapping["lumax_plant_id"] == plant_id
        for mapping in mappings
    )
    if not valid_pair:
        return jsonify(
            error="The selected Mantra code and Lumax plant ID do not match this plant code."
        ), 400

    if not (from_date_value and to_date_value):
        return jsonify(error="Provide both From Date and To Date."), 400

    try:
        try:
            from_date = date.fromisoformat(from_date_value)
            to_date = date.fromisoformat(to_date_value)
        except ValueError:
            return jsonify(error="Use valid dates in YYYY-MM-DD format."), 400
        if to_date < from_date:
            return jsonify(error="To Date cannot be earlier than From Date."), 400

        service = ComparisonService()
        mantra_records = service.get_mantra_records(
            from_date, to_date, company_code
        )
        lumax_records = service.get_lumax_records(
            from_date, to_date, plant_id
        )
        mismatches = build_mismatch_table(
            from_date, to_date, mantra_records, lumax_records
        )
    except Exception:
        logger.exception("Could not fetch or compare attendance")
        return jsonify(
            error="Unable to fetch or compare attendance. Check the server logs."
        ), 500

    comparison = {
        "from_date": from_date.isoformat(),
        "to_date": to_date.isoformat(),
        "source_counts": {
            "mantra": len(mantra_records),
            "lumax": len(lumax_records)
        },
        "mismatch_count": len(mismatches)
    }

    try:
        comparison["analysis"] = BedrockAnalyzer().analyze_range(
            mismatches,
            from_date.isoformat(),
            to_date.isoformat()
        )
    except BedrockConfigurationError as exc:
        logger.error("AWS Bedrock is not configured: %s", exc)
        comparison["analysis"] = None
        comparison["error"] = str(exc)
        return jsonify(comparison), 503
    except Exception:
        logger.exception("AWS Bedrock attendance analysis failed")
        comparison["analysis"] = None
        comparison["error"] = (
            "AWS Bedrock analysis failed. Check the server logs and AWS configuration."
        )
        return jsonify(comparison), 502

    return jsonify(comparison)


@app.route("/generate", methods=["POST"])
def generate_report():
    plant_code = request.form.get("plant_code", "").strip()
    from_date_value = request.form.get("from_date", "").strip()
    to_date_value = request.form.get("to_date", "").strip()
    company_code_value = request.form.get("company_code", "").strip()
    plant_id_value = request.form.get("plant_id", "").strip()

    if not all((
        plant_code,
        from_date_value,
        to_date_value,
        company_code_value,
        plant_id_value
    )):
        return jsonify(error="Complete all fields before downloading the report."), 400

    try:
        from_date = datetime.strptime(from_date_value, "%Y-%m-%d").date()
        to_date = datetime.strptime(to_date_value, "%Y-%m-%d").date()
        company_code = int(company_code_value)
        plant_id = int(plant_id_value)
    except ValueError:
        return jsonify(error="Use valid dates in YYYY-MM-DD format and numeric plant IDs."), 400

    if to_date < from_date:
        return jsonify(error="To Date cannot be earlier than From Date."), 400

    try:
        mappings = PlantMappingDataAccessObject().get_mappings_for_plant(plant_code)
        valid_pair = any(
            mapping["mantra_company_code"] == company_code
            and mapping["lumax_plant_id"] == plant_id
            for mapping in mappings
        )
        if not valid_pair:
            return jsonify(
                error="The selected Mantra code and Lumax plant ID do not match this plant code."
            ), 400

        service = ComparisonService()
        mantra_records = service.get_mantra_records(
            from_date, to_date, company_code
        )
        lumax_records = service.get_lumax_records(
            from_date, to_date, plant_id
        )
        report_path = ExcelReport.generate_excel(
            from_date,
            to_date,
            plant_code,
            mantra_records,
            lumax_records
        )
        return send_file(
            report_path,
            as_attachment=True,
            download_name=report_path.name,
            mimetype=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            )
        )
    except Exception:
        logger.exception("Could not generate attendance comparison report")
        return jsonify(
            error="Unable to generate the report. Check the server logs."
        ), 500


if __name__ == "__main__":
    app.run(debug=False)
