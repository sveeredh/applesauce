"""
batch_detect.py -- read an uploaded batch file without insisting on its layout.

A batch file does not have to say "Competitor Parts" / "Competitor Name". When
those headers are missing, the two columns are found by what is in them: the
competitor column is the one whose cells name companies in the alias table,
and the part column is the one whose cells turn up in that competitor's
database. Title rows, header rows with any wording, no header row at all,
extra columns and any column order are all fine.

Used by api.py:
    batch_df, detected = read_batch_file(request.files["file"], all_dfs)
"""

import contextlib
import io
import re

import pandas as pd

from applesauce import get_competitor_specs_leniently, _COMPETITOR_NAME_ALIASES

BATCH_PART_COL = "Competitor Parts"
BATCH_NAME_COL = "Competitor Name"

_DETECT_SCAN_ROWS = 500      # rows examined when scoring columns
_PART_SAMPLE_SIZE = 12       # database lookups per candidate part column
_MIN_NAME_RATIO = 0.5        # share of cells that must name a known competitor
_MIN_PART_RATIO = 0.25       # share of sampled cells that must be real parts

# Header text accepted as-is, so a file in the documented format skips detection.
# Lowercase only: header cells are lowercased before they are looked up, so a
# hint with a capital in it could never match. Ordered most specific first --
# the first hint that matches wins, so "manufacturer number mpn" is tried
# before the bare "mpn" that also appears over a quote block.
_PART_HEADERS = ("competitor parts", "competitor part", "part names", "part name",
                 "manufacturer number mpn", "manufacturer part number",
                 "manufacturer number", "manufacturer part", "mfr part",
                 "mfg part", "part number", "mpn")
_NAME_HEADERS = ("competitor name", "competitor", "manufacturer name",
                 "mfr name", "supplier name", "vendor name", "manufacturer")

# Headers naming someone else's part or a proposed replacement, never the
# competitor part being crossed.
_HEADER_EXCLUDE = ("approved", "alternative", "alternate", "cross", "roadmap",
                   "recommend", "replacement", "existing", "availability",
                   "inventory", "price", "vendor no")

_ALIAS_TO_KEY = {}
for _canonical, _aliases in _COMPETITOR_NAME_ALIASES.items():
    _ALIAS_TO_KEY[_canonical.lower()] = _aliases[0]
    for _alias in _aliases:
        _ALIAS_TO_KEY[_alias.lower()] = _aliases[0]

# Searched inside longer text ("Littelfuse Inc." -> littelfuse). Short aliases
# like "lf", "az" and "yj" are exact-match only: inside other text they turn up
# in part numbers ("SMBJ5.0A-LF") and would make a part column look like a
# competitor column.
_ALIAS_SEARCH = sorted(
    ((alias, key) for alias, key in _ALIAS_TO_KEY.items() if len(alias) >= 4),
    key=lambda pair: -len(pair[0]),
)

_PART_LIKE_RE = re.compile(r"^(?=.*\d)[A-Za-z0-9][A-Za-z0-9.\-_/+#,() ]{1,39}$")


def competitor_key(value):
    """Cell text -> the lookup key of the competitor it names, or None."""
    text = re.sub(r"\s+", " ", str(value if value is not None else "")).strip().lower()
    if not text or text == "nan":
        return None
    if text in _ALIAS_TO_KEY:
        return _ALIAS_TO_KEY[text]
    for alias, key in _ALIAS_SEARCH:
        if re.search(r"(?<!\w)" + re.escape(alias) + r"(?!\w)", text):
            return key
    return None


def _looks_like_part(value):
    text = str(value if value is not None else "").strip()
    return bool(_PART_LIKE_RE.match(text)) and text.count(" ") <= 2


def _norm_pn(text):
    return re.sub(r"[\W_]+", "", str(text)).upper()


def _is_known_part(part, key, all_dfs):
    """
    Whether the part is in that competitor's database. The dispatcher matches
    leniently (partial, fuzzy), so a hit only counts when the part it resolved
    to is the input or a prefix/extension of it -- "SMBJ5.0A-13-F" against
    "SMBJ5.0A" is a hit, a description column fuzzy-matching some random part
    is not.
    """
    try:
        # The dispatcher narrates every lookup; a dozen misses per column would
        # bury the real log. redirect_stdout is process-wide, so a batch job's
        # prints in another thread go quiet for the second this takes.
        with contextlib.redirect_stdout(io.StringIO()):
            specs = get_competitor_specs_leniently(part, key, all_dfs)
    except Exception:
        return False
    if not specs:
        return False
    found, wanted = _norm_pn(specs.get("Device Name", "")), _norm_pn(part)
    return bool(found) and bool(wanted) and (wanted.startswith(found) or found.startswith(wanted))


def _column_label(raw, col, header_row):
    """What to call a column in a message: its header text, else its letter."""
    if header_row is not None:
        text = str(raw.iat[header_row, col]).strip()
        if text and text.lower() != "nan":
            return f"'{text}'"
    letters, n = "", col + 1
    while n:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return f"column {letters}"


def _detect_batch_columns(raw, all_dfs):
    """
    raw: the sheet read with header=None and dtype=str.
    Returns (part_col, name_col, first_data_row, header_row) as positions, or
    raises ValueError saying what could not be found.
    """
    cell = lambda r, c: str(raw.iat[r, c]).strip() if pd.notna(raw.iat[r, c]) else ""

    # Fast path: a recognisable header, anywhere in the first few rows. An exact
    # hit wins over a substring one, so "Manufacturer name" is preferred to
    # "Manufacturer name (secondary)"; the leftmost column wins a tie, which on
    # a wide RFQ is the real column rather than a later quote block.
    def _pick(headers, hints):
        for h in hints:
            for text, c in headers:
                if text == h:
                    return c
        for h in hints:
            for text, c in headers:
                if h in text:
                    return c
        return None

    for r in range(min(10, len(raw))):
        headers = []
        for c in range(raw.shape[1]):
            text = re.sub(r"\s+", " ", cell(r, c)).strip().lower()
            if text and not any(x in text for x in _HEADER_EXCLUDE):
                headers.append((text, c))
        part_col = _pick(headers, _PART_HEADERS)
        name_col = _pick(headers, _NAME_HEADERS)
        if part_col is not None and name_col is not None and part_col != name_col:
            print(f"Batch detect: header row {r} -> part column {part_col}, "
                  f"competitor column {name_col}.")
            return part_col, name_col, r + 1, r

    scan = range(min(_DETECT_SCAN_ROWS, len(raw)))

    # Competitor column: the one whose cells most often name a known competitor.
    best_name = None
    for c in range(raw.shape[1]):
        filled = [cell(r, c) for r in scan if cell(r, c)]
        if not filled:
            continue
        hits = sum(1 for v in filled if competitor_key(v))
        ratio = hits / len(filled)
        if hits and ratio >= _MIN_NAME_RATIO and (best_name is None or (ratio, hits) > best_name[1:]):
            best_name = (c, ratio, hits)
    if best_name is None:
        raise ValueError(
            "Couldn't find a column of competitor names. Add a column naming the "
            "manufacturer of each part (e.g. 'Nexperia', 'onsemi', 'lf')."
        )
    name_col = best_name[0]

    # Data starts at the first row that names a competitor; anything above it
    # is a title or header row.
    first_data_row = next(r for r in range(len(raw)) if competitor_key(cell(r, name_col)))
    header_row = first_data_row - 1 if first_data_row > 0 else None

    rows = [r for r in range(first_data_row, len(raw)) if competitor_key(cell(r, name_col))]

    # Part column: of the columns whose cells look like part numbers, the one
    # whose cells are actually found in the named competitor's database.
    # Sampled evenly across the file, not just the top, so a block of odd
    # rows at the start can't decide it.
    best_part = None
    for c in range(raw.shape[1]):
        if c == name_col:
            continue
        candidates = [r for r in rows if _looks_like_part(cell(r, c))]
        if len(candidates) < max(1, len(rows) // 2):
            continue
        step = max(1, len(candidates) // _PART_SAMPLE_SIZE)
        sample = candidates[::step][:_PART_SAMPLE_SIZE]
        hits = sum(1 for r in sample
                   if _is_known_part(cell(r, c), competitor_key(cell(r, name_col)), all_dfs))
        ratio = hits / len(sample)
        if hits and ratio >= _MIN_PART_RATIO and (best_part is None or (ratio, hits) > best_part[1:]):
            best_part = (c, ratio, hits)
    if best_part is None:
        raise ValueError(
            f"Found competitor names in {_column_label(raw, name_col, header_row)}, but no "
            "column whose values match parts in those competitors' databases."
        )

    return best_part[0], name_col, first_data_row, header_row


_TI_KEYS = {k for k in (competitor_key("texas instruments"), competitor_key("ti")) if k}


def _sheet_rank(raw):
    """Score a sheet: (non-TI competitor cells, all competitor cells) of its best column.

    Workbooks often lead with a TI-only tab and keep the real RFQ further along.
    The tab worth crossing is the one naming the most non-TI manufacturers.
    """
    best = (0, 0)
    for col in raw.columns:
        keys = [competitor_key(v) for v in raw[col]]
        keys = [k for k in keys if k]
        if not keys:
            continue
        rank = (sum(1 for k in keys if k not in _TI_KEYS), len(keys))
        if rank > best:
            best = rank
    return best


def read_batch_file(upload, all_dfs):
    """Uploaded file -> (DataFrame with the two standard columns, detection note)."""
    data = upload.read()
    sheet_name = None
    if upload.filename.lower().endswith(".csv"):
        raw = pd.read_csv(io.BytesIO(data), header=None, dtype=str,
                          encoding="utf-8-sig", on_bad_lines="skip")
        raw = raw.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
        raw.columns = range(raw.shape[1])
        if raw.empty:
            raise ValueError("The file is empty.")
        part_col, name_col, start, header_row = _detect_batch_columns(raw, all_dfs)
    else:
        sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None, dtype=str)
        candidates = []
        for name, sheet in sheets.items():
            sheet = sheet.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
            if sheet.empty:
                continue
            sheet.columns = range(sheet.shape[1])
            candidates.append((name, sheet))
        if not candidates:
            raise ValueError("The file is empty.")
        candidates.sort(key=lambda item: _sheet_rank(item[1]), reverse=True)
        if len(candidates) > 1:
            print("Sheets found: "
                  + ", ".join(f"'{n}' ({len(s)} rows)" for n, s in candidates))
        raw = None
        last_error = None
        for name, sheet in candidates:
            try:
                part_col, name_col, start, header_row = _detect_batch_columns(sheet, all_dfs)
            except ValueError as exc:
                last_error = exc
                continue
            raw, sheet_name = sheet, name
            print(f"Reading sheet '{name}'.")
            break
        if raw is None:
            raise last_error or ValueError("The file is empty.")

    body = raw.iloc[start:]
    batch_df = pd.DataFrame({
        BATCH_PART_COL: body[part_col].fillna("").astype(str).str.strip(),
        BATCH_NAME_COL: body[name_col].fillna("").astype(str).str.strip(),
    })
    batch_df = batch_df[(batch_df[BATCH_PART_COL] != "") | (batch_df[BATCH_NAME_COL] != "")]
    batch_df = batch_df.reset_index(drop=True)

    detected = {
        "part_column": _column_label(raw, part_col, header_row),
        "competitor_column": _column_label(raw, name_col, header_row),
    }
    if sheet_name:
        detected["sheet"] = sheet_name
    return batch_df, detected