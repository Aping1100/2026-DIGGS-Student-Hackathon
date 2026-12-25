"""
Design tool routes: retaining wall, MSE wall, soil nail wall, pile foundation, footing settlement, liquefaction effects, cantilever excavation and
supported wall, plus the knowledge base they cite.

/api/design/<tool>/calculate returns the full report, figures included, so the page
can show everything before an Excel file is made.  /export-excel writes the same report.
"""
from flask import Blueprint, jsonify, request, send_file

import knowledge_base
from embedded_wall import cantilever_report, supported_report
from excavation_movement import analyse as movement_report
from foundation_settlement import analyse as settlement_report
from liquefaction_effects import analyse as liquefaction_effects_report
from mse_wall import analyse as mse_report
from pile_foundation import analyse as pile_report
from retaining_wall import analyse as wall_report
from slope_stability import analyse as slope_report
from soil_nail import analyse as nail_report
from support_design import analyse as support_report

design_bp = Blueprint("design", __name__, url_prefix="/api")

TOOLS = {
    "retaining-wall": (wall_report, "Retaining_Wall_Report.xlsx"),
    "mse-wall": (mse_report, "MSE_Wall_Report.xlsx"),
    "soil-nail-wall": (nail_report, "Soil_Nail_Wall_Report.xlsx"),
    "pile-foundation": (pile_report, "Pile_Foundation_Report.xlsx"),
    "liquefaction-effects": (liquefaction_effects_report, "Liquefaction_Settlement_and_Spreading_Report.xlsx"),
    "foundation-settlement": (settlement_report, "Foundation_Settlement_Report.xlsx"),
    "excavation-movement": (movement_report, "Excavation_Movement_Report.xlsx"),
    "support-design": (support_report, "Anchor_and_Strut_Report.xlsx"),
    "slope-stability": (slope_report, "Slope_Stability_Report.xlsx"),
    "cantilever-excavation": (cantilever_report, "Cantilever_Excavation_Report.xlsx"),
    "supported-wall": (supported_report, "Supported_Wall_Report.xlsx"),
}


def _run(tool, respond):
    if tool not in TOOLS:
        return jsonify({"status": "error", "message": "Unknown tool"}), 404
    data = request.get_json(silent=True)
    if not isinstance(data, dict) or not data:
        return jsonify({"status": "error", "message": "Request body is required (JSON)"}), 400
    analyse, filename = TOOLS[tool]
    try:
        return respond(analyse(data), filename)
    except ValueError as e:
        return jsonify({"status": "error", "message": str(e)}), 400
    except Exception as e:
        print(f"{tool} error: {e!r}")
        return jsonify({"status": "error", "message": "The calculation failed. Please check the input values."}), 500


@design_bp.route("/design/<tool>/calculate", methods=["POST"])
def calculate(tool):
    return _run(tool, lambda report, _: jsonify(report.as_json()))


@design_bp.route("/design/<tool>/export-excel", methods=["POST"])
def export_excel(tool):
    return _run(tool, lambda report, filename: send_file(
        report.as_excel(), as_attachment=True, download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))


@design_bp.route("/kb")
def knowledge():
    return jsonify({
        "status": "success",
        "entries": knowledge_base.entries(request.args.get("topic"), request.args.get("tool")),
        "books": [s["full"] for s in knowledge_base.load()["sources"].values()],
    })
