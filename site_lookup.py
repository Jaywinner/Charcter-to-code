"""Site ID lookup engine for Excel/CSV site databases.

Loads a workbook, auto-detects the important columns (site id, latitude,
longitude, maintenance engineer, ...) and answers lookups for a single Site ID.
"""

from __future__ import annotations

import argparse
import datetime as dt
import difflib
import json
import math
import os
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

DATA_EXTENSIONS = (".xlsx", ".xlsm", ".xlsb", ".xls", ".csv")

# (key, label, hint names). Order matters: earlier entries claim columns first.
KNOWN_FIELDS: list[tuple[str, str, list[str]]] = [
    ("site_id", "Site ID", ["site id", "siteid", "site code", "site no", "site number", "physical site id", "id"]),
    ("site_name", "Site Name", ["site name", "sitename", "name of site", "name"]),
    ("latitude", "Latitude", ["latitude", "lat", "gps latitude"]),
    ("longitude", "Longitude", ["longitude", "long", "lon", "lng", "gps longitude"]),
    ("engineer", "Maintenance Engineer", [
        "fse name", "maintenance engineer", "maintainer engineer", "maintenance engineer name",
        "fse", "maintainer", "engineer name", "engineer", "technician", "field engineer",
    ]),
    ("engineer_contact", "Engineer Contact", [
        "fse contact no", "fse contact", "fse phone", "fse alternate no",
        "engineer phone", "engineer contact", "engineer number", "engineer mobile",
        "maintainer phone", "maintainer contact", "phone", "contact", "mobile", "telephone", "tel",
    ]),
    ("region", "Region", ["new region", "region", "zone", "district", "cluster"]),
    ("state", "State/Province", ["state", "province", "county"]),
    ("city", "City / LGA", ["city", "town", "lga", "locality", "area", "territory"]),
    ("address", "Address", ["site address", "address", "location", "description"]),
    ("status", "Status", ["site status", "status", "condition"]),
    ("technology", "Technology/Type", ["site type", "technology", "tech", "type", "category"]),
    ("date", "Date", ["last maintenance", "last visit", "commissioning date", "last updated", "date"]),
]

# Words that disqualify a column for a field (matched on word boundaries).
EXCLUDES: dict[str, list[str]] = {
    "site_id": ["donor", "tower", "cp", "hub", "old", "new", "cell"],
    "site_name": ["fse", "engineer", "manager", "sdm", "rdm", "contact", "tower co", "o/m", "rpm"],
    "engineer": ["contact", "phone", "number", "no", "alternate", "alt", "manager",
                 "sdm", "rdm", "rtm", "gm", "rpm", "o/m", "mtn"],
    "engineer_contact": ["alternate", "alt", "manager", "sdm", "rdm", "rtm", "gm", "rpm"],
    "region": ["old"],
    "city": ["area name"],
    "status": ["2g", "3g", "4g", "5g", "physical"],
    "date": ["maps", "insertion", "2g", "3g", "4g", "5g"],
}

SYNONYMS: dict[str, list[str]] = {
    "engineer": ["engineer", "maintainer", "technician", "fse", "owner"],
    "phone": ["phone", "contact", "mobile", "tel", "number"],
    "lat": ["latitude", "lat"],
    "lon": ["longitude", "long", "lon", "lng"],
    "coord": ["latitude", "longitude"],
    "gps": ["latitude", "longitude"],
    "map": ["latitude", "longitude"],
    "name": ["name"],
    "site": ["site"],
    "id": ["site id", "id"],
    "date": ["date"],
    "status": ["status", "condition"],
    "lga": ["lga", "city", "town"],
}

BLANK_TOKENS = {"", "nan", "none", "null", "n/a", "na", "-", "nat"}


# --------------------------------------------------------------------------- #
# helpers
# --------------------------------------------------------------------------- #
def norm(text: object) -> str:
    s = unicodedata.normalize("NFKD", str(text))
    return re.sub(r"[^a-z0-9]+", "", s.lower())


def is_blank(value: object) -> bool:
    if value is None or value is pd.NaT or value is pd.NA:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    return str(value).strip().lower() in BLANK_TOKENS


def clean_text(value: object) -> str:
    if is_blank(value):
        return ""
    if isinstance(value, (pd.Timestamp, dt.datetime, dt.date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def format_number(value: object) -> str:
    """Keep decimals for coordinates instead of rounding them away."""
    if is_blank(value):
        return ""
    try:
        num = float(str(value).replace(",", ""))
    except (TypeError, ValueError):
        return clean_text(value)
    text = f"{num:.6f}".rstrip("0").rstrip(".")
    return text or "0"


def id_key(value: object) -> str:
    """Normalised key so 4020, '4020', ' 4020 ' and 4020.0 all match."""
    if is_blank(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip().upper()
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".")[0]
    return re.sub(r"\s+", " ", text)


def _word_hit(raw: str, words: list[str]) -> bool:
    return any(re.search(rf"(?<![a-z0-9]){re.escape(w)}(?![a-z0-9])", raw) for w in words)


# --------------------------------------------------------------------------- #
# data model
# --------------------------------------------------------------------------- #
@dataclass
class Field:
    key: str
    label: str
    column: str

    @property
    def terms(self) -> set[str]:
        raw = f"{self.column} {self.label} {self.key}".lower()
        terms = {norm(self.column), norm(self.label), norm(self.key)}
        for synonym_key, words in SYNONYMS.items():
            if _word_hit(raw, words):
                terms.add(norm(synonym_key))
                terms.update(norm(w) for w in words)
        return {t for t in terms if t}

    def score(self, token: str) -> float:
        """How well a token names this field: 3 exact, 2 whole word, 1 synonym.

        Curated fields (Site Name, Maintenance Engineer, ...) outrank raw columns
        on a tie, so "name" resolves to Site Name rather than every *NAME column.
        """
        if token in (norm(self.label), norm(self.key)):
            base = 3
        elif token == norm(self.column):
            base = 2.75
        elif _word_hit(self.label.lower(), [token]):
            base = 2
        elif _word_hit(self.column.lower(), [token]):
            base = 1.75
        elif token in self.terms:
            base = 1
        elif len(token) >= 4 and any(token in t for t in self.terms):
            base = 0.5
        else:
            return 0
        return base + (0 if self.key.startswith("col:") else 0.25)


@dataclass
class SiteRecord:
    site_id: str
    sheet: str
    row: int
    fields: list[Field]
    values: dict[str, object]

    def get(self, key: str) -> str:
        raw = self.values.get(key)
        return format_number(raw) if key in ("latitude", "longitude") else clean_text(raw)

    def value(self, fld: Field) -> str:
        return self.get(fld.key)

    def select(self, wanted: list[str] | None = None) -> list[tuple[Field, str]]:
        fields = self.fields
        if wanted:
            keep: set[int] = set()
            for token in wanted:
                scored = [(f.score(token), i, f) for i, f in enumerate(fields)]
                top = max(score for score, _, _ in scored)
                if top == 0 and token.endswith("s"):
                    scored = [(f.score(token[:-1]), i, f) for i, f in enumerate(fields)]
                    top = max(score for score, _, _ in scored)
                if top > 0:
                    keep.update(i for score, i, _ in scored if score == top)
            if keep:
                fields = [f for i, f in enumerate(fields) if i in keep]
        return [(f, self.get(f.key)) for f in fields]

    def as_dict(self, wanted: list[str] | None = None) -> dict[str, str]:
        return {f.label: v for f, v in self.select(wanted)}

    @property
    def latitude(self) -> str:
        return self.get("latitude")

    @property
    def longitude(self) -> str:
        return self.get("longitude")

    def has_coords(self) -> bool:
        try:
            float(self.latitude), float(self.longitude)
            return True
        except (TypeError, ValueError):
            return False

    def shows_coords(self, wanted: list[str] | None = None) -> bool:
        if not self.has_coords():
            return False
        if not wanted:
            return True
        return {"Latitude", "Longitude"} <= {f.label for f, _ in self.select(wanted)}

    def map_url(self) -> str:
        return f"https://www.google.com/maps/search/?api=1&query={self.latitude},{self.longitude}"

    def map_embed_url(self) -> str:
        lat, lon = float(self.latitude), float(self.longitude)
        d = 0.01
        box = f"{lon - d},{lat - d},{lon + d},{lat + d}"
        return f"https://www.openstreetmap.org/export/embed.html?bbox={box}&layer=mapnik&marker={lat},{lon}"


@dataclass
class SearchResult:
    query: str
    status: str  # ok | multi | none | empty
    records: list[SiteRecord] = field(default_factory=list)
    suggestions: list[str] = field(default_factory=list)
    fields_shown: list[str] = field(default_factory=list)
    message: str = ""


# --------------------------------------------------------------------------- #
# database
# --------------------------------------------------------------------------- #
class SiteDatabase:
    def __init__(self, path: str | Path):
        self.path = Path(path)
        if not self.path.exists():
            raise FileNotFoundError(f"Data file not found: {self.path}")
        self.records: list[SiteRecord] = []
        self.by_id: dict[str, list[SiteRecord]] = {}
        self.all_fields: list[Field] = []
        self.sheets: list[str] = []
        self.skipped_sheets: list[str] = []
        self._load()

    # -- loading ---------------------------------------------------------- #
    def _read_raw(self) -> dict[str, pd.DataFrame]:
        suffix = self.path.suffix.lower()
        if suffix == ".csv":
            return {"CSV": pd.read_csv(self.path, header=None, dtype=object, skip_blank_lines=False)}
        options: dict = {"sheet_name": None, "header": None, "dtype": object}
        if suffix == ".xlsb":
            try:
                import python_calamine  # noqa: F401
                options["engine"] = "calamine"
            except ImportError:
                options["engine"] = "pyxlsb"
        return pd.read_excel(self.path, **options)

    def _pick_header_row(self, raw: pd.DataFrame) -> int:
        """Choose the row that reads most like a header (handles title rows above it)."""
        best_row, best_score = 0, -1
        for i in range(min(15, len(raw))):
            values = [v for v in raw.iloc[i].tolist() if not is_blank(v)]
            if len(values) < 2:
                continue
            strings = sum(1 for v in values if isinstance(v, str))
            if strings < max(2, len(values) * 0.6):
                continue
            mapping = detect_columns([str(v).strip() for v in values])
            score = len(mapping) + (8 if "site_id" in mapping else 0)
            if score > best_score:
                best_row, best_score = i, score
        return best_row

    def _load(self) -> None:
        for sheet_name, raw in self._read_raw().items():
            if raw.empty:
                continue
            header_row = self._pick_header_row(raw)
            columns = _dedupe([str(c).strip() if not is_blank(c) else f"Column {i + 1}"
                               for i, c in enumerate(raw.iloc[header_row].tolist())])
            body = raw.iloc[header_row + 1:].reset_index(drop=True)
            body.columns = columns

            mapping = detect_columns(columns)
            if not _is_site_table(mapping, columns):
                self.skipped_sheets.append(str(sheet_name))
                continue

            fields = build_fields(mapping, columns)
            positions = {col: i for i, col in enumerate(columns)}
            field_pos = [(f, positions[f.column]) for f in fields]
            site_pos = positions[mapping["site_id"]]
            added = 0
            for offset, row in enumerate(body.itertuples(index=False, name=None)):
                sid = id_key(row[site_pos])
                if not sid:
                    continue
                values = {f.key: row[pos] for f, pos in field_pos}
                if all(is_blank(v) for v in values.values()):
                    continue
                record = SiteRecord(site_id=sid, sheet=str(sheet_name),
                                    row=offset + header_row + 2, fields=fields, values=values)
                self.records.append(record)
                self.by_id.setdefault(sid, []).append(record)
                added += 1
            if added:
                self.sheets.append(str(sheet_name))
                if not self.all_fields:
                    self.all_fields = fields

    # -- queries ---------------------------------------------------------- #
    def field_names(self) -> list[str]:
        return [f.label for f in self.all_fields]

    def match_groups(self, text: str) -> tuple[str, list[str]]:
        """Best matching tier for text: exact, whole token, prefix or substring."""
        key = id_key(text)
        if not key:
            return "none", []
        if key in self.by_id:
            return "exact", [key]
        token = sorted(sid for sid in self.by_id if key in re.split(r"[\s\-_/.,]+", sid))
        if token:
            return "token", token
        prefix = sorted((sid for sid in self.by_id if sid.startswith(key)), key=_sort_key)
        if prefix:
            return "prefix", prefix
        inner = sorted((sid for sid in self.by_id if key in sid), key=_sort_key)
        return ("substring", inner) if inner else ("none", [])

    def find_ids(self, text: str) -> list[str]:
        return self.match_groups(text)[1]

    def search(self, query: str, fields: list[str] | None = None) -> SearchResult:
        query = (query or "").strip()
        if not self.records:
            return SearchResult(query, "empty", message="No data loaded.")

        wanted = _normalise_field_tokens(fields or [], split_words=False)
        if not query:
            return SearchResult(query, "empty", fields_shown=wanted, message="Enter a Site ID to search.")

        tokens = [t for t in re.split(r"[\s,;/]+", query) if t]
        site_token, field_tokens = self._split_query(query, tokens)
        auto = [t for t in _normalise_field_tokens(field_tokens)
                if t not in wanted and self._top_group_size(t) <= 8]
        wanted = wanted + auto

        if not site_token:
            return SearchResult(
                query, "none", fields_shown=wanted,
                suggestions=self.find_ids(tokens[0])[:12] if tokens else [],
                message="No Site ID in that search. Try just the ID, e.g. AB0001.",
            )

        tier, matches = self.match_groups(site_token)
        if tier == "none":
            return SearchResult(
                query, "none", fields_shown=wanted,
                suggestions=self._closest_ids(site_token),
                message=f"No site found for “{site_token}”.",
            )

        records = _dedupe_rows([r for sid in matches for r in self.by_id[sid]])
        if tier == "exact" or len(matches) == 1:
            return SearchResult(query, "ok", records=records, fields_shown=wanted)

        distinct = list(dict.fromkeys(matches))
        return SearchResult(
            query, "multi", records=[self.by_id[sid][0] for sid in distinct[:60]], fields_shown=wanted,
            message=f"{len(distinct)} sites match “{site_token}”. Pick the exact Site ID.",
        )

    def _split_query(self, query: str, tokens: list[str]) -> tuple[str, list[str]]:
        if id_key(query) in self.by_id:
            return query, []
        for i, token in enumerate(tokens):
            if id_key(token) in self.by_id:
                return token, tokens[:i] + tokens[i + 1:]
        for i, token in enumerate(tokens):
            if self.find_ids(token):
                return token, tokens[:i] + tokens[i + 1:]
        # Nothing matched: treat the first token as the ID so we can report it.
        return (tokens[0], tokens[1:]) if tokens else ("", [])

    def _top_group_size(self, token: str) -> int:
        """How many fields a word names equally well (used to drop generic words)."""
        scores = [f.score(token) for f in self.all_fields]
        top = max(scores) if scores else 0
        return sum(1 for s in scores if s == top) if top > 0 else 0

    def _closest_ids(self, token: str, limit: int = 8) -> list[str]:
        return difflib.get_close_matches(id_key(token), list(self.by_id), n=limit, cutoff=0.5)


# --------------------------------------------------------------------------- #
# column detection
# --------------------------------------------------------------------------- #
def _dedupe(names: list[str]) -> list[str]:
    seen: dict[str, int] = {}
    out = []
    for name in names:
        if name in seen:
            seen[name] += 1
            out.append(f"{name}.{seen[name]}")
        else:
            seen[name] = 0
            out.append(name)
    return out


def is_site_id_column(name: str) -> bool:
    """True only for columns that clearly identify a site (not CP ID, donor ID, ...)."""
    n = norm(name)
    if n in {"siteid", "sitecode", "siteno", "sitenumber", "id"}:
        return True
    return "site" in n and n.endswith(("id", "code", "no", "number"))


def _is_site_table(mapping: dict[str, str], columns: list[str]) -> bool:
    if "site_id" not in mapping or not is_site_id_column(mapping["site_id"]):
        return False
    if len(columns) < 3:
        return False
    others = {"site_name", "latitude", "longitude", "engineer", "state", "region", "status"}
    return bool(others & set(mapping))


def detect_columns(columns: list[str]) -> dict[str, str]:
    normed = {c: norm(c) for c in columns}
    lowered = {c: c.lower() for c in columns}
    mapping: dict[str, str] = {}
    used: set[str] = set()
    for key, _label, hints in KNOWN_FIELDS:
        blocked = EXCLUDES.get(key, [])
        best, best_score = None, 0
        for col in columns:
            if col in used or (blocked and _word_hit(lowered[col], blocked)):
                continue
            n = normed[col]
            for i, hint in enumerate(hints):
                h = norm(hint)
                if not h:
                    continue
                if n == h:
                    score = 1000 - i
                elif n.startswith(h) or n.endswith(h):
                    score = 700 - i
                elif len(h) >= 4 and h in n:
                    score = 500 - i
                else:
                    continue
                if score > best_score:
                    best, best_score = col, score
        if best:
            mapping[key] = best
            used.add(best)
    return mapping


def build_fields(mapping: dict[str, str], columns: list[str]) -> list[Field]:
    labels = {key: label for key, label, _ in KNOWN_FIELDS}
    fields = [Field(key, labels[key], col) for key, col in mapping.items() if col in columns]
    claimed = {f.column for f in fields}
    fields += [Field(f"col:{c}", c, c) for c in columns if c not in claimed]
    return fields


def _normalise_field_tokens(tokens: list[str], split_words: bool = True) -> list[str]:
    out: list[str] = []
    for token in tokens:
        parts = re.split(r"[\s,;/]+", str(token)) if split_words else [str(token)]
        for part in parts:
            n = norm(part)
            if n and n not in out:
                out.append(n)
    return out


def _dedupe_rows(records: list[SiteRecord]) -> list[SiteRecord]:
    """Drop rows that repeat the same site with identical values."""
    seen: set[tuple] = set()
    out = []
    for record in records:
        key = (record.site_id, tuple(record.values.values()))
        if key not in seen:
            seen.add(key)
            out.append(record)
    return out


def _sort_key(site_id: str) -> tuple:
    return (0, int(site_id)) if site_id.isdigit() else (1, site_id)


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def _data_files(folder: Path) -> list[Path]:
    if not folder.is_dir():
        return []
    return sorted(p for p in folder.iterdir()
                  if p.suffix.lower() in DATA_EXTENSIONS and not p.name.startswith("~$"))


def find_data_file(explicit: str | None = None) -> Path:
    if explicit:
        return Path(explicit)
    env = os.environ.get("SITE_DATA_FILE")
    if env:
        return Path(env)
    for folder in (Path.cwd() / "data", Path.cwd()):
        candidates = _data_files(folder)
        if len(candidates) == 1:
            return candidates[0]
        if len(candidates) > 1:
            raise FileNotFoundError(
                "Several data files found, choose one with --data:\n  "
                + "\n  ".join(str(p) for p in candidates)
            )
    raise FileNotFoundError("No .xlsx/.xls/.xlsb/.csv file found. Add your workbook to the project folder.")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Look up a single site by its Site ID.")
    parser.add_argument("site_id", nargs="?", help="Site ID to look up, e.g. AB0001")
    parser.add_argument("--data", help="Path to the Excel/CSV file")
    parser.add_argument("--fields", help="Comma separated fields, e.g. engineer,latitude")
    parser.add_argument("--json", action="store_true", help="Print JSON")
    parser.add_argument("--list-fields", action="store_true", help="List available fields")
    args = parser.parse_args(argv)

    try:
        db = SiteDatabase(find_data_file(args.data))
    except FileNotFoundError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2

    if args.list_fields:
        print("\n".join(db.field_names()))
        return 0
    if not args.site_id:
        parser.print_help()
        return 1

    result = db.search(args.site_id, args.fields.split(",") if args.fields else None)
    if args.json:
        print(json.dumps({
            "query": result.query,
            "status": result.status,
            "suggestions": result.suggestions,
            "records": [{"site_id": r.site_id, "sheet": r.sheet, **r.as_dict(result.fields_shown)}
                        for r in result.records],
        }, indent=2))
        return 0 if result.records else 1

    if result.status == "none":
        print(result.message)
        if result.suggestions:
            print("Did you mean: " + ", ".join(result.suggestions))
        return 1
    for record in result.records:
        print(f"Site {record.site_id}  (sheet: {record.sheet}, row {record.row})")
        for fld, value in record.select(result.fields_shown):
            print(f"  {fld.label:<26} {value or '—'}")
        print()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
