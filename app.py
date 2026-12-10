from io import BytesIO
from datetime import datetime
from flask import Flask, render_template, request, send_file, jsonify
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

app = Flask(__name__)


def detect_device_info(user_agent: str) -> dict:
    ua = (user_agent or "").lower()

    # OS detection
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

    # Device type detection
    if "ipad" in ua or ("android" in ua and "mobile" not in ua) or "tablet" in ua:
        device_type = "Tablet"
    elif "mobile" in ua or "iphone" in ua or "ipod" in ua:
        device_type = "Mobile"
    else:
        device_type = "Laptop / Desktop"

    # Browser detection
    if "edg/" in ua or "edga/" in ua or "edgios/" in ua:
        browser = "Edge"
    elif "firefox" in ua or "fxios" in ua:
        browser = "Firefox"
    elif "chrome" in ua or "crios" in ua:
        browser = "Chrome"
    elif "safari" in ua:
        browser = "Safari"
    else:
        browser = "Browser"

    return {
        "device_type": device_type,
        "os": os_name,
        "browser": browser,
    }


@app.route("/")
def index():
    info = detect_device_info(request.headers.get("User-Agent", ""))
    return render_template("index.html", server_device=info)


@app.route("/health")
def health():
    return jsonify({"status": "ok"})


@app.route("/api/export-excel", methods=["POST"])
def export_excel():
    payload = request.get_json(silent=True) or {}
    rows = payload.get("rows", [])

    wb = Workbook()
    ws = wb.active
    ws.title = "Scans"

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
            r.get("Date", ""),
            r.get("Time", ""),
            r.get("Barcode", ""),
            r.get("QRCode", ""),
            r.get("Name", ""),
            r.get("State", ""),
            r.get("LMPNumber", ""),
            r.get("SalesDivision", ""),
            r.get("BilledQTY", ""),
            r.get("AvailableQTY", ""),
            r.get("InvoiceNumber", ""),
            r.get("Device", ""),
            r.get("OS", ""),
        ])

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

    ws.freeze_panes = "A2"

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f"QR_Barcode_Data_{datetime.now().strftime('%Y-%m-%d')}.xlsx"
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
