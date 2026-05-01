"""Flask app — Wikitext Table ⇄ CSV/XLSX converter."""

from flask import Flask, render_template, request, jsonify, send_file
from io import BytesIO

from converter import (
    parse_wikitext_tables,
    rows_to_wikitext,
    csv_to_rows,
    rows_to_csv,
    xlsx_to_rows,
    rows_to_xlsx,
)
from mediawiki import parse_wikitext

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024  # 10 MB cap


# ─── PAGES ─────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


# ─── WIKITEXT  →  TABLES (JSON for UI) ─────────────────────────────

@app.route("/api/wikitext-to-tables", methods=["POST"])
def api_wikitext_to_tables():
    body = request.get_json(silent=True) or {}
    text = body.get("wikitext", "")
    if not text.strip():
        return jsonify({"error": "Empty wikitext"}), 400

    try:
        tables = parse_wikitext_tables(text)
    except Exception as e:
        return jsonify({"error": f"Parse failed: {e}"}), 400

    return jsonify({
        "table_count": len(tables),
        "tables": tables,
        "row_counts": [len(t) for t in tables],
    })


# ─── WIKITEXT  →  CSV / XLSX (download) ────────────────────────────

@app.route("/api/wikitext-to-csv", methods=["POST"])
def api_wikitext_to_csv():
    body = request.get_json(silent=True) or {}
    text = body.get("wikitext", "")
    table_index = int(body.get("table_index", 0))

    tables = parse_wikitext_tables(text)
    if not tables:
        return jsonify({"error": "No tables found"}), 400
    if table_index >= len(tables):
        return jsonify({"error": "Invalid table index"}), 400

    csv_text = rows_to_csv(tables[table_index])
    return send_file(
        BytesIO(csv_text.encode("utf-8-sig")),
        mimetype="text/csv",
        as_attachment=True,
        download_name=f"table-{table_index + 1}.csv",
    )


@app.route("/api/wikitext-to-xlsx", methods=["POST"])
def api_wikitext_to_xlsx():
    body = request.get_json(silent=True) or {}
    text = body.get("wikitext", "")

    tables = parse_wikitext_tables(text)
    if not tables:
        return jsonify({"error": "No tables found"}), 400

    xlsx_bytes = rows_to_xlsx(tables)
    return send_file(
        BytesIO(xlsx_bytes),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="wikitables.xlsx",
    )


# ─── CSV / XLSX  →  WIKITEXT ───────────────────────────────────────

@app.route("/api/csv-to-wikitext", methods=["POST"])
def api_csv_to_wikitext():
    body = request.get_json(silent=True) or {}
    csv_text = body.get("csv", "")
    sortable = bool(body.get("sortable", True))
    caption = body.get("caption") or None

    rows = csv_to_rows(csv_text)
    if not rows:
        return jsonify({"error": "Empty CSV"}), 400

    return jsonify({
        "wikitext": rows_to_wikitext(rows, sortable=sortable, caption=caption),
        "row_count": len(rows),
        "col_count": len(rows[0]) if rows else 0,
    })


@app.route("/api/xlsx-to-wikitext", methods=["POST"])
def api_xlsx_to_wikitext():
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify({"error": "No file uploaded"}), 400

    sortable = request.form.get("sortable", "true").lower() == "true"

    try:
        rows = xlsx_to_rows(f.read())
    except Exception as e:
        return jsonify({"error": f"Could not read .xlsx: {e}"}), 400

    if not rows:
        return jsonify({"error": "Spreadsheet is empty"}), 400

    return jsonify({
        "wikitext": rows_to_wikitext(rows, sortable=sortable),
        "row_count": len(rows),
        "col_count": len(rows[0]),
    })


# ─── LIVE PREVIEW VIA MEDIAWIKI API ────────────────────────────────

@app.route("/api/preview", methods=["POST"])
def api_preview():
    body = request.get_json(silent=True) or {}
    text = body.get("wikitext", "")
    if not text.strip():
        return jsonify({"error": "Empty wikitext"}), 400

    try:
        result = parse_wikitext(text)
    except Exception as e:
        return jsonify({"error": f"MediaWiki API unreachable: {e}"}), 502

    if result.get("error"):
        return jsonify({"error": result["error"]}), 400

    return jsonify({"html": result["html"]})


@app.errorhandler(413)
def too_big(_e):
    return jsonify({"error": "File too large (10 MB max)"}), 413


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5002)