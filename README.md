# Site Index

Search a site database workbook by **Site ID** and see that site's record only —
optionally narrowed to the fields you actually need (engineer, coordinates, status, ...).

Built for field operations spreadsheets where a site is identified by an ID such as
`AB0001` or `T4020` and each row carries dozens of columns.

## Quick start

```bash
pip install -r requirements.txt
python app.py            # http://localhost:12000  (PORT overrides)
```

Put your workbook in `data/` (or the project root), or upload it from the page.
Any `.xlsx`, `.xlsm`, `.xlsb`, `.xls` or `.csv` file is picked up automatically, and
the app reloads when the file changes.

## Using it

| Search | Result |
|---|---|
| `T4020` | that one site |
| `4020` | a picker of every site whose ID contains it (`DL4020`, `LG4020`, `NI4020`, `T4020`) |
| `T4020` + fields `engineer, phone, status` | only the FSE name, FSE contact and site status |
| `T4020 lat long` | only the coordinates |

Fields can be typed, or picked from the chips under the search bar. Records with
coordinates also show a map and a Google Maps link.

## CLI and API

```bash
python site_lookup.py T4020
python site_lookup.py T4020 --fields engineer,lat,long
python site_lookup.py T4020 --json
python site_lookup.py --list-fields
```

```
GET /api/site/T4020?fields=engineer,status
GET /api/fields
```

## How it works

- Every sheet is read, but only real site tables are kept — a sheet must have a genuine
  Site ID column, so pivot tables and CP/Donor ID sheets are skipped.
- Column headers are matched against known concepts (`FSE NAME` → Maintenance Engineer,
  `Lat`/`Long`, `LGA`, `NEW REGION`, ...). Columns it does not recognise are still
  displayed and searchable under their original header.
- ID matching is tiered: exact → whole token → prefix → substring. When more than one
  site matches, it shows a picker instead of guessing.

## Data

The workbook is read-only and never leaves the machine it runs on. `data/` is
git-ignored — do not commit the source spreadsheet.
