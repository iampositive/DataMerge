#!/usr/bin/env python3
"""DataMerge - merge messy CSV and Excel files into one cleaned, standardised workbook.

One self-contained script. Works locally and in Google Colab.

    Google Colab:   upload this file, then run a cell with   %run datamerge.py
                    (you'll be asked to upload your files; merged_output.xlsx downloads at the end)
    Local, guided:  python datamerge.py
    Local, CLI:     python datamerge.py a.csv b.xlsx --key uprn --yes -o merged_output.xlsx
    Help:           python datamerge.py --help

The output is ONE Excel workbook:
    Consolidated_Data  every source merged, with standardised headers
    Data_Quality       missing values, duplicate rows, repeated/missing keys, conflict counts
    Field_Mapping      how each original column was mapped, with confidence and approval
    Conflicts          keys/fields where sources disagree, the value from each, the value kept

How it works: headers are standardised; a canonical field is *suggested* for each column
(built-in aliases + fuzzy matching, with a confidence score); you approve, reject or
rename the suggestions; then files are appended, joined or consolidated on a shared key
such as UPRN (Unique Property Reference Number).

Needs pandas and openpyxl (both preinstalled in Colab). Optional: PyYAML for YAML
alias/mapping/config files (JSON always works), rapidfuzz for faster fuzzy matching.

MIT licence - https://opensource.org/licenses/MIT
"""

from __future__ import annotations

__version__ = "0.2.0"

from collections import Counter
from dataclasses import asdict, dataclass, field
from difflib import SequenceMatcher
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from pathlib import Path
from typing import Callable, Iterable
import argparse
import glob
import json
import os
import pandas as pd
import re
import sys
import unicodedata

try:  # PyYAML is preinstalled in Colab; without it, alias/mapping/config files must be JSON
    import yaml
except ImportError:  # pragma: no cover
    yaml = None

# ============================================================================
# Default field aliases
# ----------------------------------------------------------------------------
# Each key of "fields" is a canonical field name (the column name you want in
# the output); its list holds other names the same field turns up under.
# Matching uses standardised headers, so case, spaces and punctuation don't
# matter. Add your own with --aliases my_aliases.yaml (or .json), e.g.
#     {"uprn": ["Asset Ref"], "site_code": ["Depot Ref"]}
# "key_candidates" are tried, in order, as the join key when --key isn't given.
# ============================================================================
DEFAULT_ALIASES = {'key_candidates': ['uprn', 'usrn', 'record_id'],
 'fields': {'uprn': ['unique property reference number',
                     'property reference',
                     'property ref',
                     'property reference number',
                     'property id',
                     'prop ref',
                     'prop id',
                     'uprn number',
                     'uprn no',
                     'os uprn',
                     'blpu uprn'],
            'usrn': ['unique street reference number', 'street reference', 'street ref'],
            'record_id': ['id', 'record number', 'row id', 'reference', 'ref'],
            'address': ['full address',
                        'property address',
                        'site address',
                        'address text',
                        'single line address'],
            'address_line_1': ['address 1',
                               'address1',
                               'addr 1',
                               'addr line 1',
                               'line 1',
                               'street address',
                               'house and street'],
            'address_line_2': ['address 2', 'address2', 'addr 2', 'line 2', 'locality'],
            'town': ['town city', 'city', 'post town', 'posttown'],
            'county': ['county name'],
            'postcode': ['post code', 'postal code', 'zip', 'zip code', 'pcode', 'post cd'],
            'local_authority': ['council',
                                'local authority name',
                                'la name',
                                'billing authority',
                                'lad name'],
            'ward': ['ward name', 'electoral ward'],
            'easting': ['x coordinate', 'x coord'],
            'northing': ['y coordinate', 'y coord'],
            'latitude': ['lat'],
            'longitude': ['long', 'lon', 'lng'],
            'property_type': ['prop type',
                              'dwelling type',
                              'building type',
                              'type of property',
                              'house type'],
            'tenure': ['tenure type', 'ownership'],
            'bedrooms': ['number of bedrooms', 'no of bedrooms', 'beds', 'bedroom count'],
            'floor_area_sqm': ['floor area',
                               'total floor area',
                               'floor area m2',
                               'gross internal area',
                               'gia',
                               'square metres'],
            'build_year': ['year built', 'construction year', 'year of construction', 'built'],
            'council_tax_band': ['ct band', 'tax band', 'council tax', 'band'],
            'epc_rating': ['current energy rating',
                           'energy rating',
                           'epc',
                           'epc band',
                           'current epc rating'],
            'epc_score': ['current energy efficiency',
                          'energy efficiency score',
                          'sap score',
                          'sap rating'],
            'owner_name': ['owner', 'landlord', 'landlord name', 'proprietor'],
            'tenant_name': ['tenant', 'occupier', 'occupant', 'resident name'],
            'email': ['email address', 'e mail', 'contact email'],
            'phone': ['telephone',
                      'telephone number',
                      'phone number',
                      'tel',
                      'tel no',
                      'mobile',
                      'contact number'],
            'unit_price': ['price per unit',
                           'price each',
                           'unit cost',
                           'cost per unit',
                           'price unit'],
            'quantity': ['qty', 'units', 'number of units', 'count'],
            'total_price': ['total', 'total cost', 'line total', 'amount'],
            'sale_price': ['price paid', 'sold price', 'purchase price', 'sale amount'],
            'sale_date': ['date of sale', 'date sold', 'completion date', 'transfer date'],
            'current_rent': ['rent', 'weekly rent', 'monthly rent', 'rent amount'],
            'valuation': ['value', 'market value', 'estimated value', 'property value']}}


# ============================================================================
# headers: Header standardisation.
# ============================================================================

_CAMEL_1 = re.compile(r"([a-z0-9])([A-Z])")
_CAMEL_2 = re.compile(r"([A-Z]+)([A-Z][a-z])")
_NON_ALNUM = re.compile(r"[^0-9a-z]+")
_PANDAS_UNNAMED = re.compile(r"^unnamed:?\s*\d+(_level_\d+)?$", re.IGNORECASE)

# Common abbreviations expanded before fuzzy matching (not in the header itself).
ABBREVIATIONS = {
    "ref": "reference",
    "refno": "reference number",
    "no": "number",
    "num": "number",
    "nbr": "number",
    "qty": "quantity",
    "addr": "address",
    "add": "address",
    "prop": "property",
    "pc": "postcode",
    "tel": "telephone",
    "ph": "phone",
    "desc": "description",
    "amt": "amount",
    "dt": "date",
    "yr": "year",
    "beds": "bedrooms",
    "bed": "bedrooms",
    "sqm": "square metres",
    "sq": "square",
    "uprn": "uprn",
}


def standardise_header(name: object, position: int | None = None) -> str:
    """Return a clean ``snake_case`` version of a column header.

    >>> standardise_header("  Price per Unit (£) ")
    'price_per_unit'
    >>> standardise_header("UnitPrice")
    'unit_price'
    >>> standardise_header("UNIT_PRICE")
    'unit_price'

    Blank headers (and pandas' ``Unnamed: 3`` placeholders) become
    ``column_<n>`` where ``n`` is the 1-based ``position`` when given.
    """
    text = "" if name is None else str(name)
    if text.lower() == "nan":
        text = ""
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.replace("﻿", "").strip()
    if _PANDAS_UNNAMED.match(text):
        text = ""
    # Split camelCase / PascalCase before lower-casing.
    text = _CAMEL_2.sub(r"\1_\2", text)
    text = _CAMEL_1.sub(r"\1_\2", text)
    text = text.replace("&", " and ").replace("#", " number ").replace("%", " percent ")
    text = _NON_ALNUM.sub("_", text.lower()).strip("_")
    if not text:
        return f"column_{position}" if position is not None else "column"
    if text[0].isdigit():
        text = f"col_{text}"
    return text


def dedupe_headers(headers: Iterable[str]) -> list[str]:
    """Make headers unique by suffixing repeats: ``a, a, a`` -> ``a, a_2, a_3``."""
    seen: dict[str, int] = {}
    used: set[str] = set()
    out: list[str] = []
    for h in headers:
        count = seen.get(h, 0) + 1
        seen[h] = count
        candidate = h if count == 1 else f"{h}_{count}"
        while candidate in used:
            count += 1
            seen[h] = count
            candidate = f"{h}_{count}"
        used.add(candidate)
        out.append(candidate)
    return out


def standardise_headers(headers: Iterable[object]) -> list[str]:
    """Standardise a whole header row and de-duplicate it."""
    return dedupe_headers(standardise_header(h, i + 1) for i, h in enumerate(headers))


def match_tokens(name: str) -> str:
    """Words used for fuzzy matching: standardised, abbreviations expanded."""
    words = standardise_header(name).split("_")
    expanded = [ABBREVIATIONS.get(w, w) for w in words if w]
    return " ".join(expanded)


# ============================================================================
# readers: Reading CSV and Excel files into clean, all-text DataFrames.
# ============================================================================

NULL_TOKENS = {"", "na", "n/a", "nan", "null", "none", "-", "--", "#n/a", "nil", "?"}

ROW_COL = "_source_row"  # original spreadsheet row number, kept for reporting


@dataclass
class Source:
    """One input table."""

    name: str  # label used in the output (usually the file name)
    path: Path
    data: pd.DataFrame  # columns = standardised headers (+ ROW_COL)
    original_headers: list[str]
    standard_headers: list[str]
    sheet: str | None = None
    priority: int = 0  # lower = more trusted when values disagree
    notes: list[str] = field(default_factory=list)

    @property
    def header_pairs(self) -> list[tuple[str, str]]:
        return list(zip(self.original_headers, self.standard_headers))


def clean_value(value: object) -> object:
    """Strip whitespace; turn empty strings and null tokens into ``None``."""
    if value is None:
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    text = str(value).replace(" ", " ").strip()
    if text.lower() in NULL_TOKENS:
        return None
    if text.endswith(".0") and text[:-2].lstrip("-").isdigit():
        # Excel stores whole numbers as floats: 100023336956.0 -> 100023336956
        text = text[:-2]
    return text


def _blank(value: object) -> bool:
    return value is None or (not isinstance(value, str) and pd.isna(value))


def find_header_row(raw: pd.DataFrame, scan: int = 20) -> int | None:
    """Index of the header row: the first row that is at least half as full
    as the fullest of the first ``scan`` rows. This skips title rows and
    blank rows that people put above the real table."""
    filled = raw.notna().sum(axis=1)
    if not (filled > 0).any():
        return None
    widest = int(filled.iloc[:scan].max())
    needed = max(1, (widest + 1) // 2) if widest > 1 else 1
    needed = max(needed, 2) if widest >= 2 else needed
    for idx, n in filled.items():
        if n >= needed:
            return int(idx)
    return int(filled.idxmax())


def split_sheet(spec: str) -> tuple[str, str | None]:
    """Allow ``book.xlsx#Sheet2`` to choose a worksheet."""
    if "#" in spec and not Path(spec).exists():
        path, sheet = spec.rsplit("#", 1)
        return path, sheet or None
    return spec, None


def _read_raw(path: Path, sheet: str | None) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return pd.read_excel(path, sheet_name=sheet or 0, header=None, dtype=object)
    if suffix in {".csv", ".txt", ".tsv"}:
        last_error: Exception | None = None
        for encoding in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                return pd.read_csv(
                    path,
                    header=None,
                    dtype=str,
                    keep_default_na=False,
                    sep=None,
                    engine="python",
                    encoding=encoding,
                    skip_blank_lines=False,
                )
            except UnicodeDecodeError as exc:
                last_error = exc
        raise ValueError(f"Could not decode {path}: {last_error}")
    raise ValueError(f"Unsupported file type '{suffix}' for {path} (use .csv or .xlsx)")


def read_source(spec: str | Path, sheet: str | None = None, name: str | None = None,
                priority: int = 0) -> Source:
    """Read one CSV/Excel file into a :class:`Source`."""
    spec_str = str(spec)
    if sheet is None:
        spec_str, sheet = split_sheet(spec_str)
    path = Path(spec_str)
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")

    raw = _read_raw(path, sheet).astype(object)
    raw = raw.map(clean_value)

    header_idx = find_header_row(raw)
    if header_idx is None:
        raise ValueError(f"{path} contains no data")
    original = ["" if _blank(v) else str(v) for v in raw.iloc[header_idx].tolist()]
    body = raw.iloc[header_idx + 1:].copy()
    body.insert(0, ROW_COL, [int(i) + 1 for i in body.index])  # 1-based like Excel

    # Drop columns that have neither a header nor any data.
    keep = [True]
    for pos in range(len(original)):
        col = body.iloc[:, pos + 1]
        keep.append(bool(original[pos].strip()) or bool(col.notna().any()))
    body = body.loc[:, keep]
    original = [h for h, k in zip(original, keep[1:]) if k]

    standard = standardise_headers(original)
    body.columns = [ROW_COL] + standard
    # Drop rows that are completely empty.
    body = body[body[standard].notna().any(axis=1)].reset_index(drop=True)

    label = name or (f"{path.name}#{sheet}" if sheet else path.name)
    return Source(name=label, path=path, data=body, original_headers=original,
                  standard_headers=standard, sheet=sheet, priority=priority)


def unique_names(sources: list[Source]) -> None:
    """Ensure every source has a distinct label (in place)."""
    seen: dict[str, int] = {}
    for src in sources:
        n = seen.get(src.name, 0) + 1
        seen[src.name] = n
        if n > 1:
            src.name = f"{src.name} ({n})"


# ============================================================================
# matching: Field mapping: suggest which canonical field each source column belongs to.
# ============================================================================

try:  # optional, faster and slightly smarter
    from rapidfuzz import fuzz as _rf_fuzz
except ImportError:  # pragma: no cover - depends on environment
    _rf_fuzz = None

FUZZY_BACKEND = "rapidfuzz" if _rf_fuzz else "difflib"

# Method labels shown in the Field_Mapping sheet.
SAVED, EXACT, ALIAS, FUZZY, CROSS_FILE, NEW, MANUAL, DUPLICATE = (
    "saved", "exact", "alias", "fuzzy", "cross-file", "new field", "manual", "duplicate header")


# --------------------------------------------------------------------------
# Alias table
# --------------------------------------------------------------------------
@dataclass
class AliasTable:
    fields: dict[str, list[str]]
    key_candidates: list[str]

    def __post_init__(self) -> None:
        self._lookup: dict[str, str] = {}
        for canonical, aliases in self.fields.items():
            self._lookup.setdefault(standardise_header(canonical), canonical)
            for alias in aliases or []:
                self._lookup.setdefault(standardise_header(alias), canonical)

    @property
    def lookup(self) -> dict[str, str]:
        """Standardised alias -> canonical field."""
        return self._lookup

    def merged_with(self, other: "AliasTable") -> "AliasTable":
        """Return a table where ``other`` takes precedence over ``self``."""
        fields = {k: list(v or []) for k, v in other.fields.items()}
        for k, v in self.fields.items():
            fields.setdefault(k, [])
            fields[k] += [a for a in (v or []) if a not in fields[k]]
        keys = list(other.key_candidates) + [k for k in self.key_candidates
                                             if k not in other.key_candidates]
        # Aliases defined in `other` win: rebuild so its lookups come first.
        merged = AliasTable(fields={}, key_candidates=keys)
        merged.fields = fields
        merged._lookup = dict(other.lookup)
        for alias, canonical in self.lookup.items():
            merged._lookup.setdefault(alias, canonical)
        return merged


def _parse_structured(text: str, path: Path) -> dict:
    if path.suffix.lower() == ".json":
        return json.loads(text) or {}
    if yaml is None:
        raise ValueError(f"{path.name}: install PyYAML (pip install pyyaml) or use a .json file")
    return yaml.safe_load(text) or {}


def _load_structured(path: Path) -> dict:
    text = Path(path).read_text(encoding="utf-8-sig")
    return _parse_structured(text, Path(path))


def load_aliases(path: str | Path | None = None, include_defaults: bool = True) -> AliasTable:
    """Load the default alias table, optionally overlaid with a user file.

    A user file may use the same layout as ``DEFAULT_ALIASES``
    (``fields:`` + ``key_candidates:``) or simply map ``canonical: [aliases]``.
    """
    table: AliasTable | None = None
    if include_defaults:
        data = DEFAULT_ALIASES
        table = AliasTable(fields=data.get("fields", {}), key_candidates=data.get("key_candidates", []))
    if path:
        data = _load_structured(Path(path))
        if "fields" in data or "key_candidates" in data:
            fields, keys = data.get("fields", {}) or {}, data.get("key_candidates", []) or []
        else:
            fields, keys = data, []
        fields = {standardise_header(k): ([v] if isinstance(v, str) else list(v or []))
                  for k, v in fields.items()}
        user = AliasTable(fields=fields, key_candidates=[standardise_header(k) for k in keys])
        table = user if table is None else table.merged_with(user)
    return table or AliasTable(fields={}, key_candidates=[])


# --------------------------------------------------------------------------
# Similarity
# --------------------------------------------------------------------------
def similarity(a: str, b: str) -> float:
    """Similarity of two header names in [0, 1], after standardising and
    expanding abbreviations (``Prop Ref`` ~ ``property reference``)."""
    ta, tb = match_tokens(a), match_tokens(b)
    if not ta or not tb:
        return 0.0
    if ta == tb:
        return 1.0
    if _rf_fuzz is not None:
        score = max(_rf_fuzz.ratio(ta, tb), _rf_fuzz.token_sort_ratio(ta, tb)) / 100.0
    else:
        sa, sb = " ".join(sorted(ta.split())), " ".join(sorted(tb.split()))
        score = max(SequenceMatcher(None, ta, tb).ratio(), SequenceMatcher(None, sa, sb).ratio())
    return round(score, 3)


# --------------------------------------------------------------------------
# Mappings
# --------------------------------------------------------------------------
@dataclass
class FieldMapping:
    source_file: str
    original_header: str
    standardised_header: str
    suggested_field: str
    canonical_field: str
    confidence: float | None
    method: str
    approved: bool = False

    def to_row(self) -> dict:
        return asdict(self)


@dataclass
class SavedMappings:
    """Contents of a mapping file written by ``--save-mapping``."""

    by_source: dict[tuple[str, str], str]  # (source name, original header) -> field
    aliases: dict[str, list[str]]  # canonical -> original headers (any source)

    @property
    def alias_table(self) -> AliasTable:
        return AliasTable(fields=self.aliases, key_candidates=[])


def load_mapping_file(path: str | Path) -> SavedMappings:
    data = _load_structured(Path(path))
    by_source: dict[tuple[str, str], str] = {}
    for item in data.get("mappings", []) or []:
        by_source[(str(item["source"]), str(item["header"]))] = str(item["field"])
    aliases = {k: list(v or []) for k, v in (data.get("aliases", {}) or {}).items()}
    return SavedMappings(by_source=by_source, aliases=aliases)


def save_mapping_file(mappings: Iterable[FieldMapping], path: str | Path) -> Path:
    """Write approved mappings so the next run needs no review.

    The file has two parts: ``mappings`` (exact per-file decisions) and
    ``aliases`` (the same decisions generalised, so a new file with the same
    header names maps automatically). Hand-editing is encouraged.
    """
    path = Path(path)
    rows, aliases = [], {}
    for m in mappings:
        # Every decision is recorded (a rejected suggestion = keep own name)...
        rows.append({"source": m.source_file, "header": m.original_header, "field": m.canonical_field})
        # ...but only accepted renames become reusable aliases.
        if m.approved and standardise_header(m.original_header) != m.canonical_field:
            names = aliases.setdefault(m.canonical_field, [])
            if m.original_header not in names:
                names.append(m.original_header)
    payload = {"mappings": rows, "aliases": aliases}
    if path.suffix.lower() == ".json" or yaml is None:
        path = path.with_suffix(".json")
        path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    else:
        header = ("# DataMerge field mapping - approved decisions from a previous run.\n"
                  "# Reuse with:  datamerge --mapping " + path.name + " ...\n")
        path.write_text(header + yaml.safe_dump(payload, sort_keys=False, allow_unicode=True),
                        encoding="utf-8")
    return path


def suggest_mappings(
    sources: list[Source],
    aliases: AliasTable,
    saved: SavedMappings | None = None,
    min_score: float = 0.6,
    auto_approve: float = 0.85,
) -> list[FieldMapping]:
    """Suggest a canonical field for every column of every source.

    ``min_score``: fuzzy matches below this are not suggested at all.
    ``auto_approve``: suggestions at or above this confidence start approved
    (they are what non-interactive runs use; interactive review can override).
    """
    table = aliases
    if saved and saved.aliases:
        table = aliases.merged_with(saved.alias_table)
    lookup = table.lookup
    alias_names = list(lookup.items())  # (standardised alias, canonical)

    introduced: dict[str, str] = {}  # new field name -> source that introduced it
    results: list[FieldMapping] = []

    for src in sources:
        this_file: dict[str, FieldMapping] = {}
        for pos, (original, std) in enumerate(src.header_pairs, start=1):
            suggestion, conf, method = std, None, NEW
            base = standardise_header(original, pos)

            if saved and (src.name, original) in saved.by_source:
                suggestion, conf, method = saved.by_source[(src.name, original)], 1.0, SAVED
            elif base != std and base in this_file:
                # A repeated header ("Owner", "Owner") is the same field twice:
                # map it like the first one; consolidate mode coalesces them.
                first = this_file[base]
                results.append(FieldMapping(
                    source_file=src.name, original_header=original, standardised_header=std,
                    suggested_field=first.suggested_field, canonical_field=first.canonical_field,
                    confidence=first.confidence, method=DUPLICATE, approved=first.approved))
                continue
            elif not original.strip():
                pass  # a blank header: nothing to match on, keep column_<n>
            elif std in lookup:
                canonical = lookup[std]
                suggestion, conf = canonical, 1.0
                method = EXACT if std == standardise_header(canonical) else ALIAS
            else:
                best, best_score = None, 0.0
                for alias, canonical in alias_names:
                    s = similarity(std, alias)
                    if s > best_score:
                        best, best_score = canonical, s
                cross, cross_score = None, 0.0
                for name, owner in introduced.items():
                    if owner == src.name:
                        continue
                    s = similarity(std, name)
                    if s > cross_score:
                        cross, cross_score = name, s
                if cross_score > best_score and cross_score >= min_score:
                    suggestion, conf, method = cross, cross_score, CROSS_FILE
                    if cross_score == 1.0:
                        method = EXACT
                elif best is not None and best_score >= min_score:
                    suggestion, conf, method = best, best_score, FUZZY

            if method == NEW:
                introduced.setdefault(std, src.name)
                if any(std == r.canonical_field and r.source_file != src.name for r in results):
                    method, conf = EXACT, 1.0
            approved = method == NEW or (conf is not None and conf >= auto_approve)
            canonical = suggestion if approved else std
            if not approved:
                introduced.setdefault(std, src.name)
            results.append(FieldMapping(
                source_file=src.name, original_header=original, standardised_header=std,
                suggested_field=suggestion, canonical_field=canonical,
                confidence=conf, method=method, approved=approved))
            this_file.setdefault(std, results[-1])
    return results


def detect_key(mappings: list[FieldMapping], sources: list[Source], aliases: AliasTable) -> str | None:
    """Pick a join key: the first key candidate present in every source."""
    per_source: dict[str, set[str]] = {s.name: set() for s in sources}
    for m in mappings:
        per_source.setdefault(m.source_file, set()).add(m.canonical_field)
    if not per_source:
        return None
    common = set.intersection(*per_source.values())
    for candidate in aliases.key_candidates:
        if candidate in common:
            return candidate
    return None


# ============================================================================
# integrate: Combining sources: append, join and consolidate.
# ============================================================================

MODES = ("append", "join", "consolidate")
JOIN_TYPES = ("outer", "inner", "left", "right")

SOURCE_FILE_COL = "source_file"
SOURCES_COL = "source_files"

_NUM_STRIP = re.compile(r"[£$€,\s]")
_NON_ALNUM = re.compile(r"[^0-9a-z]+")


@dataclass
class Conflict:
    key: str
    field: str
    values: dict[str, str]  # source label -> value
    resolved: str | None

    def to_row(self, labels: list[str]) -> dict:
        row = {"key": self.key, "field": self.field}
        for label in labels:
            row[label] = self.values.get(label)
        row["resolved_value"] = self.resolved
        return row


@dataclass
class Prepared:
    """A source after mapping, ready to combine."""

    name: str
    data: pd.DataFrame  # canonical columns + ROW_COL
    fields: list[str]
    internal_conflicts: list[Conflict] = field(default_factory=list)


# --------------------------------------------------------------------------
# Value helpers
# --------------------------------------------------------------------------
def comparison_token(value: object) -> str | None:
    """Normalise a value for *comparison only*: numbers compare numerically
    (``£250,000`` == ``250000.00``), text ignores case, spacing and punctuation
    (``SW1A 1AA`` == ``sw1a1aa``)."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None
    text = str(value).strip()
    if not text:
        return None
    numeric = _NUM_STRIP.sub("", text)
    try:
        return f"n:{float(numeric):.10g}"
    except ValueError:
        pass
    return "t:" + _NON_ALNUM.sub("", text.casefold())


def normalise_key(value: object) -> str | None:
    """Join keys compare as trimmed text without internal spaces."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None
    text = re.sub(r"\s+", "", str(value))
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text.upper() or None


def _first_non_null(frame: pd.DataFrame) -> pd.Series:
    result = frame.iloc[:, 0].copy()
    for col in frame.columns[1:]:
        result = result.where(result.notna(), frame[col])
    return result


def _distinct_by_token(values: list) -> list:
    seen, out = set(), []
    for v in values:
        tok = comparison_token(v)
        if tok is None or tok in seen:
            continue
        seen.add(tok)
        out.append(v)
    return out


# --------------------------------------------------------------------------
# Mapping
# --------------------------------------------------------------------------
def apply_mappings(source: Source, mappings: list[FieldMapping], key: str | None = None,
                   coalesce_duplicates: bool = True) -> Prepared:
    """Rename a source's columns to canonical fields.

    If two columns of the same file map to the same field (e.g. ``Phone`` and
    ``Telephone``) they are coalesced left-to-right when ``coalesce_duplicates``
    is true (disagreements become conflicts), otherwise suffixed ``_2``, ``_3``.
    """
    lookup = {m.standardised_header: m.canonical_field
              for m in mappings if m.source_file == source.name}
    df = source.data
    groups: dict[str, list[str]] = {}
    for col in source.standard_headers:
        groups.setdefault(lookup.get(col, col), []).append(col)

    out = pd.DataFrame({ROW_COL: df[ROW_COL]})
    merged_groups: list[tuple[str, list[str]]] = []
    for canonical, cols in groups.items():
        if len(cols) == 1 or not coalesce_duplicates:
            for i, col in enumerate(cols):
                name = canonical if i == 0 else f"{canonical}_{i + 1}"
                while name in out.columns:
                    name += "_"
                out[name] = df[col]
        else:
            out[canonical] = _first_non_null(df[cols])
            merged_groups.append((canonical, cols))
    if key and key in out.columns:
        out[key] = out[key].map(normalise_key)

    conflicts: list[Conflict] = []
    for canonical, cols in merged_groups:
        for idx, row in df[cols].iterrows():
            if len(_distinct_by_token(list(row.values))) < 2:
                continue
            labels = {f"{source.name} [{c}]": row[c] for c in cols if row[c] is not None}
            key_val = out.at[idx, key] if key and key in out.columns else None
            conflicts.append(Conflict(
                key=str(key_val) if key_val is not None else f"row {df.at[idx, ROW_COL]}",
                field=canonical, values=labels, resolved=out.at[idx, canonical]))
    fields = [c for c in out.columns if c != ROW_COL]
    return Prepared(name=source.name, data=out, fields=fields, internal_conflicts=conflicts)


# --------------------------------------------------------------------------
# Append
# --------------------------------------------------------------------------
def append_sources(prepared: list[Prepared]) -> pd.DataFrame:
    """Stack all records, adding a ``source_file`` column."""
    frames = []
    for p in prepared:
        f = p.data.drop(columns=[ROW_COL]).copy()
        f.insert(0, SOURCE_FILE_COL, p.name)
        frames.append(f)
    order: list[str] = [SOURCE_FILE_COL]
    for f in frames:
        order += [c for c in f.columns if c not in order]
    if not frames:
        return pd.DataFrame(columns=order)
    combined = pd.concat(frames, ignore_index=True, sort=False)
    return combined.reindex(columns=order).astype(object).where(combined.notna(), None)


# --------------------------------------------------------------------------
# Key-based helpers shared by join, consolidate and conflict detection
# --------------------------------------------------------------------------
def collapse_by_key(p: Prepared, key: str) -> tuple[pd.DataFrame, list[Conflict]]:
    """One row per key: first non-null value per field; repeated keys whose
    rows disagree are reported as conflicts within the same source."""
    df = p.data[p.data[key].notna()]
    fields = [f for f in p.fields if f != key]
    conflicts: list[Conflict] = []
    if df.empty:
        return pd.DataFrame(columns=fields, index=pd.Index([], name=key)), conflicts
    dup_mask = df[key].duplicated(keep=False)
    simple = df[~dup_mask].set_index(key)[fields]
    pieces = [simple]
    if dup_mask.any():
        rows = []
        for k, grp in df[dup_mask].groupby(key, sort=False):
            row = {}
            for f in fields:
                vals = [v for v in grp[f].tolist() if v is not None and not pd.isna(v)]
                row[f] = vals[0] if vals else None
                distinct = _distinct_by_token(vals)
                if len(distinct) > 1:
                    conflicts.append(Conflict(
                        key=str(k), field=f,
                        values={p.name: " | ".join(str(v) for v in distinct)},
                        resolved=row[f]))
            rows.append(pd.Series(row, name=k))
        pieces.append(pd.DataFrame(rows, columns=fields))
    collapsed = pd.concat(pieces) if len(pieces) > 1 else simple
    collapsed = collapsed.reindex(list(dict.fromkeys(df[key])))  # keep file order
    collapsed.index.name = key
    return collapsed.astype(object), conflicts


def key_universe(collapsed: dict[str, pd.DataFrame], how: str) -> list[str]:
    names = list(collapsed)
    keysets = [list(collapsed[n].index) for n in names]
    if how == "inner":
        common = set(keysets[0]).intersection(*map(set, keysets[1:])) if keysets else set()
        return [k for k in keysets[0] if k in common]
    if how == "left":
        return list(dict.fromkeys(keysets[0])) if keysets else []
    if how == "right":
        return list(dict.fromkeys(keysets[-1])) if keysets else []
    seen: dict[str, None] = {}
    for ks in keysets:
        for k in ks:
            seen.setdefault(k, None)
    return list(seen)


def field_order(prepared: list[Prepared], key: str | None) -> list[str]:
    order: list[str] = []
    for p in prepared:
        order += [f for f in p.fields if f not in order and f != key]
    return order


def find_conflicts(prepared: list[Prepared], key: str) -> tuple[list[Conflict], dict[str, pd.DataFrame]]:
    """Conflicting values for the same key and field across (and within) sources.

    Returns the conflicts and the per-source collapsed frames (one row per key).
    """
    conflicts: list[Conflict] = []
    collapsed: dict[str, pd.DataFrame] = {}
    for p in prepared:
        conflicts += p.internal_conflicts
        if key not in p.data.columns:
            continue
        frame, internal = collapse_by_key(p, key)
        collapsed[p.name] = frame
        conflicts += internal
    keys = key_universe(collapsed, "outer")
    for f in field_order(prepared, key):
        holders = [n for n in collapsed if f in collapsed[n].columns]
        if len(holders) < 2:
            continue
        panel = pd.DataFrame({n: collapsed[n][f].reindex(keys) for n in holders}, index=keys)
        tokens = panel.map(comparison_token)
        differing = tokens.nunique(axis=1, dropna=True) > 1
        if not differing.any():
            continue
        resolved = _first_non_null(panel)
        for k in panel.index[differing]:
            vals = {n: panel.at[k, n] for n in holders
                    if panel.at[k, n] is not None and not pd.isna(panel.at[k, n])}
            conflicts.append(Conflict(key=str(k), field=f, values=vals, resolved=resolved.at[k]))
    return conflicts, collapsed


def _presence(collapsed: dict[str, pd.DataFrame], keys: list[str]) -> pd.Series:
    labels = {k: [] for k in keys}
    for name, frame in collapsed.items():
        present = set(frame.index)
        for k in keys:
            if k in present:
                labels[k].append(name)
    return pd.Series({k: "; ".join(v) for k, v in labels.items()}, dtype=object)


# --------------------------------------------------------------------------
# Join
# --------------------------------------------------------------------------
def join_sources(prepared: list[Prepared], key: str, how: str = "outer") -> pd.DataFrame:
    """SQL-style join of all sources on ``key``.

    Fields that appear in more than one source are kept side by side as
    ``field [source]`` (use consolidate mode to merge them into one column).
    Repeated keys multiply rows exactly as a database join would.
    """
    if how not in JOIN_TYPES:
        raise ValueError(f"Unknown join type '{how}', choose from {JOIN_TYPES}")
    missing = [p.name for p in prepared if key not in p.data.columns]
    if missing:
        raise ValueError(f"Join key '{key}' not found in: {', '.join(missing)}")
    counts: dict[str, int] = {}
    for p in prepared:
        for f in p.fields:
            counts[f] = counts.get(f, 0) + 1
    result: pd.DataFrame | None = None
    for p in prepared:
        f = p.data[p.data[key].notna()].drop(columns=[ROW_COL]).copy()
        f = f.rename(columns={c: f"{c} [{p.name}]" for c in f.columns
                              if c != key and counts.get(c, 0) > 1})
        f[f"__in_{p.name}"] = p.name
        result = f if result is None else result.merge(f, on=key, how=how)
    assert result is not None
    flags = [c for c in result.columns if c.startswith("__in_")]
    present = result[flags].apply(lambda r: "; ".join(v for v in r if isinstance(v, str)), axis=1)
    result = result.drop(columns=flags)
    result[SOURCES_COL] = present
    cols = [key] + [c for c in result.columns if c not in (key, SOURCES_COL)] + [SOURCES_COL]
    result = result[cols].reset_index(drop=True).astype(object)
    return result.where(result.notna(), None)


# --------------------------------------------------------------------------
# Consolidate
# --------------------------------------------------------------------------
def consolidate_sources(prepared: list[Prepared], key: str, how: str = "outer",
                collapsed: dict[str, pd.DataFrame] | None = None) -> pd.DataFrame:
    """One row per key and one column per field.

    Each value is the first non-empty value in source priority order
    (the order the files were given, or their ``priority`` in a config file).
    Disagreements are reported by :func:`find_conflicts`. Rows with an empty
    key cannot be matched and are kept at the end, unchanged.
    """
    if how not in JOIN_TYPES:
        raise ValueError(f"Unknown join type '{how}', choose from {JOIN_TYPES}")
    if collapsed is None:
        collapsed = {p.name: collapse_by_key(p, key)[0] for p in prepared if key in p.data.columns}
    missing = [p.name for p in prepared if key not in p.data.columns]
    if missing:
        raise ValueError(f"Join key '{key}' not found in: {', '.join(missing)}")
    keys = key_universe(collapsed, how)
    fields = field_order(prepared, key)
    data = {key: keys}
    for f in fields:
        holders = [n for n in collapsed if f in collapsed[n].columns]
        panel = pd.DataFrame({n: collapsed[n][f].reindex(keys) for n in holders}, index=keys)
        data[f] = _first_non_null(panel).tolist() if holders else [None] * len(keys)
    result = pd.DataFrame(data, columns=[key] + fields)
    result[SOURCES_COL] = _presence(collapsed, keys).tolist() if keys else []

    if how == "outer":  # keep rows whose key is blank rather than silently losing them
        orphans = []
        for p in prepared:
            o = p.data[p.data[key].isna()].drop(columns=[ROW_COL]).copy()
            if not o.empty:
                o[SOURCES_COL] = p.name
                orphans.append(o)
        if orphans:
            result = pd.concat([result] + orphans, ignore_index=True, sort=False)
            result = result.reindex(columns=[key] + fields + [SOURCES_COL])
    result = result.astype(object)
    return result.where(result.notna(), None)


# ============================================================================
# quality: Data quality checks, reported as one tidy table (the ``Data_Quality`` sheet).
# ============================================================================

COLUMNS = ["check", "source", "field", "value", "count", "percent", "detail"]
OUTPUT = "(output)"
MAX_ROWS_LISTED = 10


def _row(check, source="", field="", value="", count=None, percent=None, detail="") -> dict:
    return {"check": check, "source": source, "field": field, "value": value,
            "count": count, "percent": None if percent is None else round(percent, 1),
            "detail": detail}


def _rows_text(rows: list[int]) -> str:
    shown = ", ".join(str(r) for r in rows[:MAX_ROWS_LISTED])
    more = len(rows) - MAX_ROWS_LISTED
    return f"rows {shown}" + (f" (+{more} more)" if more > 0 else "")


def missing_values(df: pd.DataFrame, source: str, skip: set[str] = frozenset()) -> list[dict]:
    rows = []
    total = len(df)
    for col in df.columns:
        if col == ROW_COL or col in skip:
            continue
        n = int(df[col].isna().sum())
        rows.append(_row("missing_values", source, col, count=n,
                         percent=(100.0 * n / total) if total else 0.0,
                         detail=f"{n} of {total} empty"))
    return rows


def duplicate_records(df: pd.DataFrame, source: str, ignore: set[str] = frozenset()) -> list[dict]:
    cols = [c for c in df.columns if c != ROW_COL and c not in ignore]
    if not cols or df.empty:
        return []
    dup = df.duplicated(subset=cols, keep="first")
    n = int(dup.sum())
    if not n:
        return [_row("duplicate_records", source, count=0, percent=0.0, detail="no exact duplicate rows")]
    if ROW_COL in df.columns:
        detail = "repeats at spreadsheet " + _rows_text(df.loc[dup, ROW_COL].astype(int).tolist())
    else:
        detail = f"{n} rows repeat an earlier row exactly"
    return [_row("duplicate_records", source, count=n, percent=100.0 * n / len(df), detail=detail)]


def repeated_keys(p: Prepared, key: str) -> list[dict]:
    if key not in p.data.columns:
        return [_row("join_key_missing_column", p.name, key, detail=f"'{key}' is not a column in this file")]
    rows = []
    keys = p.data[key]
    blank = int(keys.isna().sum())
    if blank:
        rows.append(_row("missing_join_key", p.name, key, count=blank,
                         percent=100.0 * blank / len(keys),
                         detail="rows without a key cannot be matched; "
                                + _rows_text(p.data.loc[keys.isna(), ROW_COL].astype(int).tolist())))
    counts = Counter(keys.dropna())
    for value, n in counts.items():
        if n > 1:
            where = p.data.loc[keys == value, ROW_COL].astype(int).tolist()
            rows.append(_row("repeated_join_key", p.name, key, value=value, count=n,
                             detail=f"key appears {n} times at spreadsheet {_rows_text(where)}"))
    if not rows:
        rows.append(_row("repeated_join_key", p.name, key, count=0, detail="every key is unique"))
    return rows


def unmatched_keys(collapsed: dict[str, pd.DataFrame], key: str) -> list[dict]:
    if len(collapsed) < 2:
        return []
    rows = []
    sets = {n: set(f.index) for n, f in collapsed.items()}
    everywhere = set.intersection(*sets.values())
    for name, ks in sets.items():
        others = set().union(*(s for n, s in sets.items() if n != name))
        only = sorted(ks - others)
        rows.append(_row("keys_only_in_this_source", name, key, count=len(only),
                         percent=100.0 * len(only) / len(ks) if ks else 0.0,
                         detail=(", ".join(map(str, only[:MAX_ROWS_LISTED]))
                                 + (" ..." if len(only) > MAX_ROWS_LISTED else "")) or "none"))
    rows.append(_row("keys_in_all_sources", "", key, count=len(everywhere)))
    return rows


def conflict_summary(conflicts: list[Conflict]) -> list[dict]:
    if not conflicts:
        return [_row("conflicting_values", count=0, detail="no disagreements between sources")]
    per_field = Counter(c.field for c in conflicts)
    return [_row("conflicting_values", "", f, count=n,
                 detail=f"{n} key(s) where sources disagree - see Conflicts sheet")
            for f, n in per_field.most_common()]


def build_report(*, prepared: list[Prepared], output: pd.DataFrame, mode: str,
                 key: str | None, how: str | None, conflicts: list[Conflict],
                 collapsed: dict[str, pd.DataFrame] | None) -> pd.DataFrame:
    rows: list[dict] = []
    rows.append(_row("summary", detail=f"mode={mode}" + (f", key={key}, join={how}" if key else "")))
    for p in prepared:
        rows.append(_row("rows_read", p.name, count=len(p.data),
                         detail=f"{len(p.fields)} columns"))
    rows.append(_row("rows_output", OUTPUT, count=len(output), detail=f"{output.shape[1]} columns"))

    for p in prepared:
        rows += missing_values(p.data, p.name)
    rows += missing_values(output, OUTPUT, skip={SOURCE_FILE_COL, SOURCES_COL})

    for p in prepared:
        rows += duplicate_records(p.data, p.name)
    rows += duplicate_records(output, OUTPUT, ignore={SOURCE_FILE_COL, SOURCES_COL})

    if key:
        for p in prepared:
            rows += repeated_keys(p, key)
        if collapsed:
            rows += unmatched_keys(collapsed, key)
        rows += conflict_summary(conflicts)
    else:
        rows.append(_row("conflicting_values", detail="no join key, so values are not compared across sources"))
    return pd.DataFrame(rows, columns=COLUMNS)


# ============================================================================
# writer: Writing the four-sheet Excel workbook.
# ============================================================================

SHEETS = ("Consolidated_Data", "Data_Quality", "Field_Mapping", "Conflicts")

_HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
_LEADING_ZERO = re.compile(r"^-?0\d")
_FORMATTED_NUMBER = re.compile(r"^-?[£$€]?-?\d{1,3}(,\d{3})+(\.\d+)?$|^-?[£$€]-?\d+(\.\d+)?$")


def infer_numbers(df: pd.DataFrame, text_columns: set[str] = frozenset()) -> pd.DataFrame:
    """Turn all-numeric text columns into real numbers so Excel can sum them.

    Columns in ``text_columns`` (join keys, identifiers) and columns where any
    value has a leading zero (``007``, phone numbers) stay as text.
    """
    out = df.copy()
    for col in out.columns:
        if col in text_columns:
            continue
        values = out[col].dropna()
        if values.empty:
            continue
        as_text = values.astype(str)
        if as_text.str.match(_LEADING_ZERO).any():
            continue
        if as_text.str.match(_FORMATTED_NUMBER).any():
            # "1,845.20" / "£250,000": drop the formatting if every value is a number
            as_text = as_text.str.replace(r"[£$€,]", "", regex=True)
        numbers = pd.to_numeric(as_text, errors="coerce")
        if numbers.isna().any():
            continue
        if (numbers.abs() >= 1e15).any():  # Excel would lose digits
            continue
        converted = pd.Series([None] * len(out), index=out.index, dtype=object)
        for idx, num in numbers.items():
            converted[idx] = int(num) if float(num).is_integer() and "." not in as_text[idx] else float(num)
        out[col] = converted
    return out


def _format_sheet(ws) -> None:
    ws.freeze_panes = "A2"
    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = _HEADER_FILL
    for col_idx, column in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 500)), start=1):
        width = max((len(str(c.value)) for c in column if c.value is not None), default=8)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width + 2, 8), 60)


def write_workbook(path: str | Path, *, data: pd.DataFrame, quality: pd.DataFrame,
                   mapping: pd.DataFrame, conflicts: pd.DataFrame,
                   text_columns: set[str] = frozenset()) -> Path:
    path = Path(path)
    if path.suffix.lower() != ".xlsx":
        path = path.with_suffix(".xlsx")
    path.parent.mkdir(parents=True, exist_ok=True)
    frames = {
        "Consolidated_Data": infer_numbers(data, text_columns),
        "Data_Quality": quality,
        "Field_Mapping": mapping,
        "Conflicts": conflicts,
    }
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for name in SHEETS:
            frames[name].to_excel(xw, sheet_name=name, index=False)
            _format_sheet(xw.sheets[name])
        # Keep identifiers as text so Excel doesn't show 1.00023E+11.
        ws = xw.sheets["Consolidated_Data"]
        for col_idx, col in enumerate(frames["Consolidated_Data"].columns, start=1):
            if col in text_columns:
                for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                    row[0].number_format = "@"
    return path


# ============================================================================
# pipeline: The end-to-end run: read -> suggest mappings -> (review) -> combine -> check -> write.
# ============================================================================

@dataclass
class InputSpec:
    path: str
    sheet: str | None = None
    name: str | None = None
    priority: int | None = None


@dataclass
class Settings:
    inputs: list[InputSpec]
    output: str = "merged_output.xlsx"
    mode: str = "auto"  # auto | append | join | consolidate
    key: str | None = None
    how: str = "outer"
    aliases: str | None = None
    use_default_aliases: bool = True
    mapping: str | None = None
    save_mapping: str | None = None
    min_score: float = 0.6
    auto_approve: float = 0.85
    overrides: dict[str, str] = field(default_factory=dict)  # header -> field, any source


@dataclass
class Result:
    output_path: Path | None
    data: pd.DataFrame
    quality: pd.DataFrame
    mappings: list[FieldMapping]
    conflicts: list[Conflict]
    mode: str
    key: str | None
    sources: list[Source]


Reviewer = Callable[[list[FieldMapping], list[Source]], list[FieldMapping]]


def load_sources(settings: Settings) -> list[Source]:
    specs = list(settings.inputs)
    ordered = sorted(enumerate(specs), key=lambda t: (t[1].priority if t[1].priority is not None else t[0], t[0]))
    sources = []
    for rank, (_, spec) in enumerate(ordered):
        sources.append(read_source(spec.path, sheet=spec.sheet, name=spec.name, priority=rank))
    unique_names(sources)
    return sources


def build_mappings(sources: list[Source], settings: Settings) -> tuple[list[FieldMapping], AliasTable]:
    aliases = load_aliases(settings.aliases, include_defaults=settings.use_default_aliases)
    saved = load_mapping_file(settings.mapping) if settings.mapping else None
    mappings = suggest_mappings(sources, aliases, saved=saved,
                                min_score=settings.min_score, auto_approve=settings.auto_approve)
    for m in mappings:
        target = settings.overrides.get(m.original_header) or settings.overrides.get(m.standardised_header)
        if target:
            m.canonical_field = standardise_header(target)
            m.method, m.approved = "manual", True
    return mappings, aliases


def resolve_mode(settings: Settings, key: str | None) -> str:
    mode = settings.mode
    if mode == "auto":
        return "consolidate" if key else "append"
    if mode not in MODES:
        raise ValueError(f"Unknown mode '{mode}', choose from auto, {', '.join(MODES)}")
    if mode in ("join", "consolidate") and not key:
        raise ValueError(f"Mode '{mode}' needs a join key: pass --key (e.g. --key uprn)")
    return mode


def combine(sources: list[Source], mappings: list[FieldMapping], settings: Settings,
            aliases: AliasTable) -> Result:
    if settings.how not in JOIN_TYPES:
        raise ValueError(f"Unknown join type '{settings.how}', choose from {', '.join(JOIN_TYPES)}")
    key = standardise_header(settings.key) if settings.key else None
    if key is None and settings.mode in ("auto", "join", "consolidate"):
        key = detect_key(mappings, sources, aliases)
    mode = resolve_mode(settings, key)

    prepared = [apply_mappings(s, mappings, key=key, coalesce_duplicates=(mode == "consolidate"))
                for s in sources]
    conflicts: list[Conflict] = []
    collapsed = None
    if key:
        conflicts, collapsed = find_conflicts(prepared, key)
    else:
        for p in prepared:
            conflicts += p.internal_conflicts

    if mode == "append":
        data = append_sources(prepared)
    elif mode == "join":
        data = join_sources(prepared, key, settings.how)
    else:
        data = consolidate_sources(prepared, key, settings.how, collapsed=collapsed)

    report = build_report(prepared=prepared, output=data, mode=mode, key=key,
                                  how=settings.how if mode != "append" else None,
                                  conflicts=conflicts, collapsed=collapsed)
    return Result(output_path=None, data=data, quality=report, mappings=mappings,
                  conflicts=conflicts, mode=mode, key=key, sources=sources)


def mapping_frame(mappings: list[FieldMapping]) -> pd.DataFrame:
    cols = ["source_file", "original_header", "standardised_header", "suggested_field",
            "canonical_field", "confidence", "method", "approved"]
    df = pd.DataFrame([m.to_row() for m in mappings], columns=cols)
    df["approved"] = df["approved"].map({True: "yes", False: "no"})
    return df


def conflict_frame(conflicts: list[Conflict], sources: list[Source]) -> pd.DataFrame:
    labels: list[str] = [s.name for s in sources]
    for c in conflicts:
        labels += [label for label in c.values if label not in labels]
    used = [label for label in labels if any(label in c.values for c in conflicts)]
    cols = ["key", "field"] + used + ["resolved_value"]
    return pd.DataFrame([c.to_row(used) for c in conflicts], columns=cols)


def run(settings: Settings, reviewer: Reviewer | None = None, write: bool = True) -> Result:
    """Run DataMerge. ``reviewer`` may edit/approve mappings before combining."""
    if not settings.inputs:
        raise ValueError("No input files given")
    sources = load_sources(settings)
    mappings, aliases = build_mappings(sources, settings)
    if reviewer is not None:
        mappings = reviewer(mappings, sources)
    result = combine(sources, mappings, settings, aliases)
    if settings.save_mapping:
        save_mapping_file(mappings, settings.save_mapping)
    if write:
        result.output_path = write_workbook(
            settings.output, data=result.data, quality=result.quality,
            mapping=mapping_frame(mappings), conflicts=conflict_frame(result.conflicts, sources),
            text_columns={result.key} if result.key else set())
    return result


# ============================================================================
# config: Config files (YAML or JSON) for repeatable, non-interactive runs.
# ============================================================================

_KNOWN = {"inputs", "output", "mode", "key", "how", "aliases", "use_default_aliases",
          "mapping", "save_mapping", "min_score", "auto_approve", "overrides"}


def load_config(path: str | Path) -> Settings:
    path = Path(path)
    text = path.read_text(encoding="utf-8-sig")
    data = _parse_structured(text, path)
    data = data or {}
    unknown = set(data) - _KNOWN
    if unknown:
        raise ValueError(f"Unknown setting(s) in {path.name}: {', '.join(sorted(unknown))}")
    base = path.parent

    def resolve(p: str | None) -> str | None:
        if not p:
            return p
        pp = Path(p)
        return os.path.normpath(pp if pp.is_absolute() else base / pp)

    inputs = []
    for item in data.get("inputs", []) or []:
        if isinstance(item, str):
            item = {"path": item}
        inputs.append(InputSpec(path=resolve(item["path"]), sheet=item.get("sheet"),
                                name=item.get("name"), priority=item.get("priority")))
    settings = Settings(inputs=inputs)
    for name in ("mode", "key", "how", "min_score", "auto_approve", "use_default_aliases"):
        if name in data and data[name] is not None:
            setattr(settings, name, data[name])
    for name in ("output", "aliases", "mapping", "save_mapping"):
        if data.get(name):
            setattr(settings, name, resolve(data[name]))
    settings.overrides = {str(k): str(v) for k, v in (data.get("overrides") or {}).items()}
    return settings


# ============================================================================
# review: Interactive review of suggested field mappings.
# ============================================================================

class Console:
    def __init__(self, ask: Callable[[str], str] = input, say: Callable[[str], None] = print):
        self._ask, self._say = ask, say

    def say(self, text: str = "") -> None:
        self._say(text)

    def ask(self, prompt: str, default: str | None = None) -> str:
        suffix = f" [{default}]" if default not in (None, "") else ""
        try:
            answer = self._ask(f"{prompt}{suffix}: ").strip()
        except EOFError:
            answer = ""
        return answer or (default or "")

    def choose(self, prompt: str, options: list[tuple[str, str]], default: str) -> str:
        """``options`` = [(value, description)]; accepts the number or the value."""
        for i, (value, desc) in enumerate(options, start=1):
            self.say(f"  {i}) {value:<12} {desc}")
        while True:
            answer = self.ask(prompt, default).lower()
            for i, (value, _) in enumerate(options, start=1):
                if answer in (str(i), value.lower()):
                    return value
            self.say(f"  Please pick 1-{len(options)}.")

    def yes(self, prompt: str, default: bool = True) -> bool:
        answer = self.ask(f"{prompt} (y/n)", "y" if default else "n").lower()
        return answer.startswith("y")


def _fmt_conf(m: FieldMapping) -> str:
    return "  -  " if m.confidence is None else f"{m.confidence:4.0%}"


def print_mapping_table(mappings: list[FieldMapping], console: Console) -> None:
    current = None
    for i, m in enumerate(mappings, start=1):
        if m.source_file != current:
            current = m.source_file
            console.say(f"\n  {current}")
        mark = "ok" if m.approved else "??"
        target = m.canonical_field if m.approved else f"{m.suggested_field} (suggested)"
        console.say(f"   {i:>3}. [{mark}] {m.original_header!r:<30} -> {target:<28} "
                    f"{_fmt_conf(m)}  {m.method}")


def review_mappings(mappings: list[FieldMapping], sources: list[Source],
                    console: Console | None = None, review_all: bool = False) -> list[FieldMapping]:
    """Walk the user through suggestions.

    By default only suggestions that are not yet approved are asked about
    (fuzzy matches below the auto-approve threshold); ``review_all`` asks
    about every mapped column. Afterwards the user can edit any line by number.
    """
    console = console or Console()
    console.say("\nSuggested field mappings  ([ok] = approved, [??] = needs your decision)")
    print_mapping_table(mappings, console)

    pending = [m for m in mappings if not m.approved and m.suggested_field != m.standardised_header]
    if review_all:
        pending = [m for m in mappings if m.method != NEW or not m.approved]
    if pending:
        console.say(f"\n{len(pending)} suggestion(s) to check. For each: "
                    "Enter/y = accept, n = keep own name, or type a field name.")
    for m in pending:
        console.say(f"\n  {m.source_file}: {m.original_header!r}")
        console.say(f"    suggested field: {m.suggested_field}  (confidence {_fmt_conf(m).strip()}, {m.method})")
        answer = console.ask("    accept?", "y")
        _apply_answer(m, answer)

    while True:
        console.say("")
        answer = console.ask("Edit a line? Enter its number, 'list' to show all, or press Enter to continue", "")
        if not answer:
            break
        if answer.lower() in ("l", "list"):
            print_mapping_table(mappings, console)
            continue
        if not answer.isdigit() or not 1 <= int(answer) <= len(mappings):
            console.say("  Not a line number.")
            continue
        m = mappings[int(answer) - 1]
        console.say(f"  {m.source_file}: {m.original_header!r} currently -> {m.canonical_field}")
        new = console.ask("  New field name (y = accept suggestion "
                          f"'{m.suggested_field}', n = keep '{m.standardised_header}')", "")
        if new:
            _apply_answer(m, new)
    return mappings


def _apply_answer(m: FieldMapping, answer: str) -> None:
    a = answer.strip()
    if a.lower() in ("", "y", "yes"):
        m.canonical_field, m.approved = m.suggested_field, True
    elif a.lower() in ("n", "no"):
        m.canonical_field, m.approved = m.standardised_header, False
    else:
        m.canonical_field, m.approved, m.method = standardise_header(a), True, "manual"


# ============================================================================
# cli: Command line interface.
# ============================================================================

EPILOG = """examples:
  python datamerge.py                                guided mode: answer a few questions
  python datamerge.py sales.csv crm.xlsx             review suggested mappings, then merge
  python datamerge.py *.csv --key uprn --yes         no questions (scripts, schedulers)
  python datamerge.py a.csv b.csv --suggest-only --save-mapping mapping.yaml
  python datamerge.py a.csv b.csv --mapping mapping.yaml --yes
  python datamerge.py --config job.yaml --yes

In Google Colab:  %run datamerge.py   (upload files when asked; the result downloads)
"""


# --------------------------------------------------------------------------
# Google Colab support
# --------------------------------------------------------------------------
def colab_files():
    """``google.colab.files`` when running inside a Colab notebook kernel
    (``%run datamerge.py`` or ``import datamerge``), else ``None``.

    Under ``!python datamerge.py`` the script runs outside the kernel, so
    uploads/downloads aren't possible: use the Files pane and file paths.
    """
    try:
        from IPython import get_ipython
        if get_ipython() is None or "google.colab" not in sys.modules:
            return None
        from google.colab import files
        return files
    except Exception:
        return None


def in_notebook() -> bool:
    try:
        from IPython import get_ipython
        return get_ipython() is not None
    except Exception:
        return False


DATA_SUFFIXES = {".csv", ".txt", ".tsv", ".xlsx", ".xlsm", ".xls"}


def upload_files(console: "Console", uploader) -> list[str]:
    """Ask Colab for files from the user's computer; returns saved paths."""
    console.say("  Click 'Choose Files' below and pick one or more CSV/Excel files "
                "(hold Ctrl/Cmd to select several).")
    uploaded = uploader.upload() or {}
    paths = []
    for name, content in uploaded.items():
        path = Path(name)
        if not path.exists():  # Colab normally saves uploads already
            path.write_bytes(content)
        paths.append(str(path))
    return paths


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="datamerge.py",
        description="Merge messy CSV and Excel files into one cleaned Excel workbook "
                    "(Consolidated_Data, Data_Quality, Field_Mapping, Conflicts).",
        epilog=EPILOG, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("files", nargs="*", help="CSV/Excel files (globs allowed; book.xlsx#Sheet picks a sheet)")
    p.add_argument("-o", "--output", help="output workbook (default: merged_output.xlsx)")
    p.add_argument("-c", "--config", help="YAML/JSON config file (command line flags override it)")
    p.add_argument("-m", "--mode", choices=("auto",) + MODES,
                   help="append = stack rows; join = side by side on a key; consolidate = one row "
                        "and one column per field (default auto: consolidate if a key is found, else append)")
    p.add_argument("-k", "--key", help="join key field, e.g. uprn (default: detected)")
    p.add_argument("--how", choices=JOIN_TYPES, help="join type for join/consolidate (default outer)")
    p.add_argument("-a", "--aliases", help="extra alias file (YAML/JSON) merged over the defaults")
    p.add_argument("--no-default-aliases", action="store_true", help="use only --aliases, not the built-in list")
    p.add_argument("--mapping", help="reuse a mapping file saved by --save-mapping")
    p.add_argument("--save-mapping", help="write the approved mappings to this YAML/JSON file")
    p.add_argument("--map", action="append", default=[], metavar="HEADER=FIELD",
                   help="force a mapping, e.g. --map \"Prop Ref=uprn\" (repeatable)")
    p.add_argument("--auto-approve", type=float, help="confidence needed to accept a suggestion "
                                                       "without asking (default 0.85)")
    p.add_argument("--min-score", type=float, help="ignore fuzzy matches below this (default 0.6)")
    p.add_argument("-y", "--yes", action="store_true",
                   help="non-interactive: accept suggestions at/above --auto-approve, keep the rest as-is")
    p.add_argument("--review-all", action="store_true", help="ask about every suggestion, not just uncertain ones")
    p.add_argument("--suggest-only", action="store_true",
                   help="print suggested mappings (and save them with --save-mapping), then stop")
    p.add_argument("-g", "--guided", action="store_true", help="step-by-step questions")
    p.add_argument("--version", action="version", version=f"datamerge {__version__}")
    return p


def expand_files(patterns: list[str]) -> list[str]:
    files: list[str] = []
    for pat in patterns:
        matches = sorted(glob.glob(pat)) if any(ch in pat for ch in "*?[") else []
        files += matches or [pat]
    return files


def settings_from_args(args: argparse.Namespace) -> Settings:
    settings = load_config(args.config) if args.config else Settings(inputs=[])
    if args.files:
        settings.inputs = [InputSpec(path=f) for f in expand_files(args.files)]
    for name in ("output", "mode", "key", "how", "aliases", "mapping", "save_mapping",
                 "auto_approve", "min_score"):
        value = getattr(args, name)
        if value is not None:
            setattr(settings, name, value)
    if args.no_default_aliases:
        settings.use_default_aliases = False
    for item in args.map:
        if "=" not in item:
            raise SystemExit(f"--map expects HEADER=FIELD, got {item!r}")
        header, fld = item.split("=", 1)
        settings.overrides[header.strip()] = fld.strip()
    return settings


def print_summary(result: Result, console: Console) -> None:
    q = result.quality
    console.say("")
    console.say(f"Done: {len(result.data)} rows x {result.data.shape[1]} columns "
                f"(mode={result.mode}{', key=' + result.key if result.key else ''})")
    dupes = q[(q["check"] == "duplicate_records") & (q["source"] != "(output)")]["count"].fillna(0).sum()
    repeated = (q["check"] == "repeated_join_key").sum() - (
        (q["check"] == "repeated_join_key") & (q["count"] == 0)).sum()
    console.say(f"  conflicts: {len(result.conflicts)}   duplicate rows in inputs: {int(dupes)}   "
                f"repeated keys: {int(repeated)}")
    if result.output_path:
        console.say(f"  written to {result.output_path}")


# --------------------------------------------------------------------------
# Guided mode
# --------------------------------------------------------------------------
def guided_upload(console: Console, settings: Settings, uploader) -> None:
    """Colab: open the upload button straight away; repeat until the user is done.
    Typing a path instead (e.g. a file already in /content or Google Drive) also works."""
    while True:
        added = [f for f in upload_files(console, uploader) if Path(f).suffix.lower() in DATA_SUFFIXES]
        for f in added:
            settings.inputs.append(InputSpec(path=f))
            console.say(f"    added {f}")
        if settings.inputs:
            more = console.ask("  Upload more files? (y = upload, n = continue, or type a path)", "n")
        else:
            console.say("  No CSV or Excel files were uploaded.")
            more = console.ask("  Press Enter to try again, or type a path", "y")
        more = more.strip().strip('"')
        if more.lower() in ("n", "no", "done") and settings.inputs:
            return
        if more.lower() in ("", "y", "yes"):
            continue
        ok = [f for f in expand_files([more]) if Path(f).exists()]
        if not ok:
            console.say(f"  Can't find {more!r}.")
        for f in ok:
            settings.inputs.append(InputSpec(path=f))
            console.say(f"    added {f}")
        if settings.inputs and not console.yes("  Upload more files?", False):
            return


def guided(console: Console, settings: Settings, uploader=None) -> Settings:
    console.say("DataMerge - guided mode")
    console.say("I'll ask a few questions, suggest how the columns line up, and you approve them.\n")

    console.say("Step 1 of 5 - Which files do you want to merge?")
    if settings.inputs:
        console.say("  Already given: " + ", ".join(i.path for i in settings.inputs))
    else:
        console.say("  The first file is treated as the most trusted when values disagree.")
        if uploader is not None:
            guided_upload(console, settings, uploader)
            return settings
        console.say("  Enter one file path (or pattern like data/*.csv) per line. Blank line when done.")
        while True:
            entry = console.ask(f"  file {len(settings.inputs) + 1}", "").strip().strip('"')
            if not entry:
                if len(settings.inputs) >= 1:
                    break
                console.say("  Please give at least one file.")
                continue
            found = expand_files([entry])
            ok = [f for f in found if Path(f.rsplit('#', 1)[0] if '#' in f and not Path(f).exists() else f).exists()]
            if not ok:
                console.say(f"  Can't find {entry!r} - check the path and try again.")
                continue
            settings.inputs += [InputSpec(path=f) for f in ok]
            for f in ok:
                console.say(f"    added {f}")
    return settings


def guided_options(console: Console, settings: Settings, key_guess: str | None, fields: list[str]) -> None:
    console.say("\nStep 3 of 5 - How should the files be combined?")
    default_mode = "consolidate" if key_guess else "append"
    settings.mode = console.choose("  choice", [
        ("append", "stack all rows one under another (same kind of records)"),
        ("join", "line records up side by side on a shared ID, keeping every source's columns"),
        ("consolidate", "line records up on a shared ID and merge into one clean column per field"),
    ], default_mode)

    if settings.mode in ("join", "consolidate"):
        console.say("\nStep 4 of 5 - Which field identifies the same record in every file?")
        if fields:
            console.say("  Fields found in every file: " + ", ".join(fields))
        settings.key = console.ask("  key field", key_guess or (fields[0] if fields else "")) or None
        console.say("  Keep which records?")
        settings.how = console.choose("  choice", [
            ("outer", "all records from all files (recommended)"),
            ("inner", "only records found in every file"),
            ("left", "only records in the first file"),
            ("right", "only records in the last file"),
        ], "outer")
    else:
        console.say("\nStep 4 of 5 - (no key needed for append)")

    console.say("\nStep 5 of 5 - Where should the workbook be saved?")
    settings.output = console.ask("  output file", settings.output or "merged_output.xlsx")
    if console.yes("  Also save your mapping decisions to reuse next time?", False):
        default = str(Path(settings.output).with_name("datamerge_mapping.yaml"))
        settings.save_mapping = console.ask("  mapping file", settings.save_mapping or default)


def main(argv: list[str] | None = None, console: Console | None = None, uploader="auto") -> int:
    """Run DataMerge. In a Colab notebook, files are uploaded through the
    browser and the merged workbook is downloaded at the end."""
    parser = build_parser()
    args = parser.parse_args(argv)
    console = console or Console()
    if uploader == "auto":
        uploader = colab_files()
    try:
        settings = settings_from_args(args)
        interactive = not args.yes
        use_guided = args.guided or (not settings.inputs and not args.config)
        if use_guided and args.yes:
            parser.error("no input files given (pass files or --config, or drop --yes for guided mode)")

        if use_guided:
            settings = guided(console, settings, uploader)

        if args.suggest_only:
            sources = load_sources(settings)
            mappings, _ = build_mappings(sources, settings)
            console.say(f"Suggested mappings (fuzzy matching: {FUZZY_BACKEND})")
            print_mapping_table(mappings, console)
            if settings.save_mapping:
                save_mapping_file(mappings, settings.save_mapping)
                console.say(f"\nSaved to {settings.save_mapping} - edit it, then run with --mapping.")
            return 0

        def reviewer(mappings, sources):
            if use_guided:
                console.say("\nStep 2 of 5 - Check how the columns line up")
            if interactive:
                review_mappings(mappings, sources, console, review_all=args.review_all)
            if use_guided:
                aliases = load_aliases(settings.aliases, include_defaults=settings.use_default_aliases)
                per_source = {}
                for m in mappings:
                    per_source.setdefault(m.source_file, set()).add(m.canonical_field)
                common = sorted(set.intersection(*per_source.values())) if per_source else []
                guess = standardise_key(settings.key) or detect_key(mappings, sources, aliases)
                guided_options(console, settings, guess, common)
            return mappings

        result = run(settings, reviewer=reviewer)
        print_summary(result, console)
        if settings.save_mapping:
            console.say(f"  mappings saved to {settings.save_mapping}")
        if uploader is not None and result.output_path:
            console.say("  starting download...")
            uploader.download(str(result.output_path))
        return 0
    except (FileNotFoundError, ValueError) as exc:
        console.say(f"error: {exc}")
        return 2
    except KeyboardInterrupt:
        console.say("\ncancelled")
        return 130


def standardise_key(key: str | None) -> str | None:
    return standardise_header(key) if key else None


def run_colab() -> int:
    """Notebook entry point: ``import datamerge; datamerge.run_colab()``."""
    return main([])


if __name__ == "__main__":  # pragma: no cover
    if in_notebook():  # %run datamerge.py - don't raise SystemExit in the notebook
        main()
    else:
        sys.exit(main())
