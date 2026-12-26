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
