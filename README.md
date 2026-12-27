# RR Kabel QR & Barcode Collector

A Flask web app that scans QR codes and barcodes (from a phone or desktop
camera) and exports the collected scan data to Excel.

Each scan row records Date, Time, Barcode, QR Code, KC/KD/KP/KP+ Name,
State, LMP Number, Sales Division, Billed QTY, Available QTY, Invoice
Number, Device and OS.

## How it works

- Flask serves `templates/index.html` at `/` — that is the only HTML
  template the app uses. (There used to be a stale copy at the repo root;
  it was removed.)
- The scanner front end collects scans in the browser and posts them to
  `POST /api/export-excel`, which returns an `.xlsx` file.
- `GET /health` returns `{"status": "ok"}`.

## Bulk Scan and duplicate blocking

- **Bulk Scan mode** (button in the Scan card): keeps the live scanner
  running and auto-saves each scanned pair straight away, ready for the
  next one. A live pill shows how many rows were saved and how many
  duplicates were blocked. Stop Bulk Scan ends the mode with a summary.
- **Bulk Entry** (card after the Scan card): paste one pair per line as
  `BARCODE,QRCODE` (comma or tab separated) and press Add Bulk Rows.
  Valid new rows are added with the saved mandatory details; invalid
  lines are skipped and counted in the summary toast.
- **Duplicates are blocked everywhere** — single scan, manual entry,
  bulk scan and bulk paste, and again on export. A code is compared
  exactly (case-sensitive) after trimming whitespace. A row is a
  duplicate if its non-empty Barcode, its non-empty QR Code, or the
  exact (Barcode, QR Code) pair was already saved. Blocked rows are
  not saved, and the app says which code duplicated.
- On export, the server dedupes once more before building the workbook
  and reports `X-Rows-Exported` and `X-Duplicates-Removed` headers;
  the page toasts how many duplicate rows were removed, if any.

## Run locally

```bash
pip install -r requirements.txt
flask run
# or
python app.py
```

`python app.py` listens on `0.0.0.0` and uses `$PORT` when set,
otherwise port 5000.

For production, use gunicorn (see `requirements.txt`):

```bash
gunicorn app:app
```

## Deployment

Deployment is configured in the Vercel project dashboard with framework
Flask. There is no `vercel.json` in this repo — do not add one without
checking the dashboard settings first, as a wrong one could break the
live deploy.
