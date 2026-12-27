import os
from io import BytesIO
from datetime import datetime, timezone
from flask import Flask, render_template, request, send_file, jsonify
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 2 * 1024 * 1024

MAX_ROWS = 5000
MAX_CELL_CHARS = 500


def detect_device_info(user_agent: str) -> dict:
    ua = (user_agent or "").lower()

    if "iphone" in ua or "ipad" in ua or "ipod" in ua:
        os_name = "iOS"
    elif "android" in ua:
        os_name = "Android"
    elif "cros" in ua:
        os_name = "ChromeOS"
    elif "windows" in ua:
        os_name = "Windows"
    elif "mac os x" in ua or "macintosh" in ua:
        os_name = "macOS"
    elif "linux" in ua:
        os_name = "Linux"
    else:
        os_name = "Unknown OS"

    if "ipad" in ua or ("android" in ua and "mobile" not in ua) or "tablet" in ua:
        device_type = "Tablet"
    elif "mobile" in ua or "iphone" in ua or "ipod" in ua:
        device_type = "Mobile"
    else:
        device_type = "Laptop / Desktop"

    # Note: modern iPadOS Safari sends a Macintosh User-Agent with no
    # "ipad" token, so the server cannot reliably tell it from a Mac.
    # That case is corrected client-side in templates/index.html
    # (navigator.maxTouchPoints); the server values here are a best
    # effort from the User-Agent alone. No browser field is returned:
    # the template only reads device_type and os.
    return {
        "device_type": device_type,
        "os": os_name,
    }


def _cell(value) -> str:
    if value is None:
        return ""
    return str(value)[:MAX_CELL_CHARS]


def _norm_code(value) -> str:
    """Normalise a scanned code for duplicate comparison: trim whitespace,
    compare exactly (case-sensitive) after trimming."""
    if value is None:
        return ""
    return str(value).strip()


def _dedupe_rows(rows):
    """Drop duplicate scan rows, keeping the first occurrence.

    A row is a duplicate if its non-empty Barcode already appeared, or
    its non-empty QR Code already appeared, or the exact (Barcode,
    QRCode) pair already appeared. Returns (unique_rows, removed_count).
    """
    seen_barcodes = set()
    seen_qrs = set()
    seen_pairs = set()
    unique = []
    removed = 0
    for row in rows:
        barcode = _norm_code(row.get("Barcode", ""))
        qr = _norm_code(row.get("QRCode", ""))
        pair = (barcode, qr)
        if (barcode and barcode in seen_barcodes) or \
                (qr and qr in seen_qrs) or \
                (barcode and qr and pair in seen_pairs):
            removed += 1
            continue
        if barcode:
            seen_barcodes.add(barcode)
        if qr:
            seen_qrs.add(qr)
        if barcode and qr:
            seen_pairs.add(pair)
        unique.append(row)
    return unique, removed


@app.route("/")
def index():
    info = detect_device_info(request.headers.get("User-Agent", ""))
    return render_template("index.html", server_device=info)


@app.route("/health")
def health():
    return jsonify({"status": "ok"})


@app.route("/api/export-excel", methods=["POST"])
def export_excel():
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        return jsonify({"error": "Request body must be a JSON object"}), 400

    rows = payload.get("rows", [])
    if not isinstance(rows, list):
        return jsonify({"error": "'rows' must be a list"}), 400
    if len(rows) > MAX_ROWS:
        return jsonify({"error": f"Too many rows: maximum is {MAX_ROWS}"}), 400
    for row in rows:
        if not isinstance(row, dict):
            return jsonify({"error": "Each row must be an object"}), 400

    # Drop duplicate rows (same Barcode, same QR Code, or same pair),
    # keeping the first occurrence of each.
    rows, duplicates_removed = _dedupe_rows(rows)

    headers = [
        "Date",
        "Time",
        "Barcode",
        "QR Code",
        "KC/KD/KP/KP+ Name",
        "State",
        "LMP Number",
        "Sales Division",
        "Billed QTY",
        "Available QTY",
        "Invoice Number",
        "Device",
        "OS",
    ]

    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Scans"

        ws.append(headers)

        header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for r in rows:
            ws.append([
                _cell(r.get("Date", "")),
                _cell(r.get("Time", "")),
                _cell(r.get("Barcode", "")),
                _cell(r.get("QRCode", "")),
                _cell(r.get("Name", "")),
                _cell(r.get("State", "")),
                _cell(r.get("LMPNumber", "")),
                _cell(r.get("SalesDivision", "")),
                _cell(r.get("BilledQTY", "")),
                _cell(r.get("AvailableQTY", "")),
                _cell(r.get("InvoiceNumber", "")),
                _cell(r.get("Device", "")),
                _cell(r.get("OS", "")),
            ])

        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

        ws.freeze_panes = "A2"

        output = BytesIO()
        wb.save(output)
        output.seek(0)
    except Exception:
        return jsonify({"error": "Failed to generate Excel file"}), 500

    filename = f"QR_Barcode_Data_{datetime.now(timezone.utc).strftime('%Y-%m-%d')}.xlsx"
    response = send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response.headers["X-Rows-Exported"] = str(len(rows))
    response.headers["X-Duplicates-Removed"] = str(duplicates_removed)
    return response


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
