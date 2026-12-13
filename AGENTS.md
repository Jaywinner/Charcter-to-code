# Site Index

Lookup tool for a site database workbook (site ID, coordinates, FSE/engineer, status, ...).
Read-only: the spreadsheet is never modified.

## Run

    pip install -r requirements.txt
    python app.py                 # http://localhost:12000 (PORT env overrides)
    python site_lookup.py AB0001  # CLI lookup
    python site_lookup.py AB0001 --fields engineer,lat,long --json

## Data

- Any `.xlsx` / `.xlsm` / `.xlsb` / `.xls` / `.csv` in `data/` (or the project root) is loaded.
- `data/` is gitignored: the workbook holds operational data, never commit it.
- Users can also upload/replace the file from the web UI (`POST /upload`).
- `.xlsb` reads use `python-calamine` (falls back to `pyxlsb`).

## How it works

- `site_lookup.py` — engine. `SiteDatabase` reads every sheet, picks the header row,
  keeps only real site tables (needs a genuine Site ID column, so pivot/CP-ID sheets
  are skipped), and indexes rows by `id_key()`.
- Column detection: `KNOWN_FIELDS` hints + `EXCLUDES` guard words, scored exact >
  prefix/suffix > substring. `Field.score()` ranks user field filters (curated
  fields beat raw columns on ties).
- Matching tiers: exact ID > whole token (`SITE 4020`) > prefix > substring; multiple
  matches render a picker instead of guessing.
- `app.py` — Flask UI + `/api/site/<id>?fields=...`; reloads when the file changes.

## Conventions

- Keep the UI server-rendered, no build step, no external JS/CSS.
- Unknown columns are still displayed and searchable (label = original header).
