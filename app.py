"""
Flask app for Render: POST /api/export with JSON body to run export and return Excel file or Google Sheet link.
"""
import json
import os
import tempfile

from flask import Flask, request, send_file, jsonify

app = Flask(__name__)

# Cap per request for safety (Render has longer timeouts than Vercel; you can raise this)
MAX_SAVED_ROWS_PER_REQUEST = 500


def _parse_request():
    data = request.get_json(force=True, silent=True) or {}
    if isinstance(data.get("roles"), list):
        roles = [str(r).strip() for r in data["roles"] if str(r).strip()]
    elif data.get("roles_csv"):
        roles = [r.strip() for r in str(data["roles_csv"]).split(",") if r.strip()]
    else:
        roles = []
    if isinstance(data.get("countries"), list):
        countries = [str(c).strip() for c in data["countries"] if str(c).strip()] or None
    elif data.get("country_csv"):
        countries = [c.strip() for c in str(data["country_csv"]).split(",") if c.strip()] or None
    else:
        countries = None
    max_results = min(int(data.get("max_results", 25)), MAX_SAVED_ROWS_PER_REQUEST)
    return roles, countries, max_results


@app.route("/")
@app.route("/api/export", methods=["GET"])
def info():
    return jsonify({
        "message": "RocketReach export API. POST /api/export with JSON: roles (list), countries (optional), max_results (optional).",
        "example": {"roles": ["Software Engineer"], "countries": ["Canada"], "max_results": 25},
        "max_results_per_request": MAX_SAVED_ROWS_PER_REQUEST,
    })


@app.route("/api/export", methods=["POST"])
def export():
    api_key = os.environ.get("ROCKETREACH_API_KEY", "").strip()
    if not api_key:
        return jsonify({"error": "ROCKETREACH_API_KEY is not set"}), 500

    try:
        roles, countries, max_results = _parse_request()
    except (ValueError, TypeError):
        return jsonify({"error": "Invalid JSON or max_results"}), 400

    if not roles:
        return jsonify({"error": "At least one role is required (e.g. roles: [\"Software Engineer\"])"}), 400

    from rocketreach_export import run_search_export

    fd, out_path = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    drive_folder_id = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "").strip()
    drive_creds_json = os.environ.get("GOOGLE_DRIVE_CREDENTIALS_JSON", "").strip()
    drive_creds = json.loads(drive_creds_json) if drive_creds_json else None
    want_sheet_link = bool(drive_folder_id and drive_creds)

    try:
        result = run_search_export(
            api_key=api_key,
            roles=roles,
            countries=countries,
            max_results=max_results,
            output_path=out_path,
            save_every=0,
            drive_folder_id=drive_folder_id or None,
            drive_credentials=drive_creds,
            return_rows=want_sheet_link,
        )
    except Exception as e:
        if os.path.exists(out_path):
            try:
                os.remove(out_path)
            except Exception:
                pass
        return jsonify({"error": str(e)}), 500

    if want_sheet_link:
        saved, _rows, sheet_link = result
        if sheet_link:
            try:
                os.remove(out_path)
            except Exception:
                pass
            return jsonify({"link": sheet_link, "saved": saved})
    else:
        saved = result if isinstance(result, int) else result[0]

    if not os.path.exists(out_path) and saved == 0:
        return jsonify({"error": "Export produced no file"}), 500

    try:
        return send_file(
            out_path,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="rocketreach_contacts.xlsx",
        )
    finally:
        try:
            os.remove(out_path)
        except Exception:
            pass


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8080))
    app.run(host="0.0.0.0", port=port)
