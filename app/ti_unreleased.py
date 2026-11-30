"""
ti_unreleased.py -- read the unreleased (plan) TI parts workbook.

ti_unreleased_specs.xlsx is the roadmap sheet, not a parametric export: it is
laid out for people, with a banner row, merged pillar cells and only the few
parameters that are decided this early. This module turns it into two frames
shaped like ti_specs.xlsx and ti_zener_specs.xlsx, so the ordinary matcher can
score these parts alongside released ones.

What is derived rather than read:
  Package     from the OPN's suffix (ESD2CANFD60DBZRQ1 -> DBZR -> SOT-23-3),
              with the sheet's own Package Name column as the fallback.
  GPN         the OPN with that suffix removed (-> ESD2CANFD60-Q1), so
              _generate_ti_opn rebuilds the orderable number as the sheet has it.
  Zener?      from the Pillars column, which is merged and so filled downward.
  RTM         from the "NPDE - RTM Qn" banner the rows sit under.
  Sampling    the quarter in the Samples column ("4Q26 - EO Nov" -> 4Q27).

Used by applesauce.load_all_dfs:
    tvs_df, zener_df = load_ti_unreleased(TI_UNRELEASED_SPECS_FILE)
"""

import os
import re

import pandas as pd

# The plan year every quarter in this file belongs to. Both dates are reported
# as a quarter of this year, whatever year the cell itself names.
UNRELEASED_PLAN_YEAR = "27"

RELEASED_RTM_TEXT = "Available now!"

# Header text -> the field it feeds. Matched against the header rows at the top
# of the sheet, lowercased, so column order can change without breaking this.
_HEADER_KEYS = {
    "opn": ("opns", "opn"),
    "polarity": ("polarity",),
    "package": ("package name", "package"),
    "channels": ("number of channels", "channels"),
    "vrwm": ("vrwm(v) or vz", "vrwm(v)", "vrwm", "vz"),
    "cap": ("cap (pf)", "cap(pf)", "cap"),
    "samples": ("samples", "sampling"),
    "pillar": ("pillars", "pillar"),
    "quarter": ("quarter",),
}

_QUARTER_RE = re.compile(r"([1-4])\s*Q", re.IGNORECASE)      # 4Q26, 1Q, 4 Q 26
_RTM_RE = re.compile(r"RTM\D{0,6}([1-4])", re.IGNORECASE)    # NPDE - RTM Q1
_SUFFIX_RE = re.compile(r"([A-Z]{4})$")


def _text(value):
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def _quarter_of(value):
    """"4Q26 - EO Nov" -> "4Q27". Anything with no quarter in it -> ""."""
    match = _QUARTER_RE.search(_text(value))
    return f"{match.group(1)}Q{UNRELEASED_PLAN_YEAR}" if match else ""


def _direction(value):
    """BiDi / UniDi -> the wording the TI sheets use, which the matcher reads."""
    text = _text(value).lower().replace("-", "")
    if text.startswith("bi"):
        return "Bi-directional"
    if text.startswith("uni"):
        return "Uni-Directional"
    return ""


def _number(value):
    """A plain number out of a cell, or None. Blank and "N/A" give None."""
    text = _text(value)
    if not text or text.upper() in ("N/A", "NA", "-", "TBD"):
        return None
    match = re.search(r"\d+(?:\.\d+)?", text.replace(",", ""))
    return float(match.group(0)) if match else None


def _suffix_tables():
    """
    (suffix -> [canonical codes], canonical -> TI package name, -> pin count).

    Imported from applesauce here rather than at module scope: applesauce
    imports this module, so a top-level import would be circular. By the time
    anything calls in, applesauce is loaded.
    """
    from applesauce import CANONICAL_SUFFIX_MAP, _canonical_to_ti_pkg

    by_suffix = {}
    for canonical, suffix in CANONICAL_SUFFIX_MAP.items():
        by_suffix.setdefault(suffix.upper(), []).append(canonical)
    return by_suffix, _canonical_to_ti_pkg


def _split_opn(opn, package_code, channels):
    """
    OPN -> (GPN, TI package name, pin count).

    The automotive Q1 is stripped first, so the four letters before it are the
    package suffix rather than "ARQ1". A suffix shared by several pin counts
    (DRLR is every SOT-5X3) is settled by the channel count where there is one,
    since a part needs a pin per channel plus a ground.
    """
    by_suffix, canonical_to_pkg = _suffix_tables()

    flat = re.sub(r"[^A-Z0-9]", "", _text(opn).upper())
    base, auto = (flat[:-2], True) if flat.endswith("Q1") else (flat, False)

    suffix_match = _SUFFIX_RE.search(base)
    suffix = suffix_match.group(1) if suffix_match else ""
    if suffix not in by_suffix:
        # The sheet's own Package Name column holds the three-letter code.
        code = re.sub(r"[^A-Z]", "", _text(package_code).upper())
        suffix = f"{code}R" if f"{code}R" in by_suffix else ""

    gpn = base[:-4] if (suffix_match and suffix == suffix_match.group(1)) else base
    if auto:
        gpn += "-Q1"

    candidates = by_suffix.get(suffix, [])
    canonical = None
    if len(candidates) == 1:
        canonical = candidates[0]
    elif candidates:
        wanted = (channels or 0) + 1
        by_pins = sorted(candidates, key=lambda c: int(c.rsplit("_", 1)[1]))
        canonical = next((c for c in by_pins if int(c.rsplit("_", 1)[1]) >= wanted),
                         by_pins[0])

    if not canonical:
        return gpn, _text(package_code) or "-", None
    return gpn, canonical_to_pkg(canonical), int(canonical.rsplit("_", 1)[1])


def _column_map(raw, scan_rows=6):
    """Field name -> column index, read off whichever top rows hold headers."""
    found = {}
    for row in range(min(scan_rows, len(raw))):
        for col in range(raw.shape[1]):
            cell = _text(raw.iat[row, col]).lower()
            if not cell:
                continue
            for field, names in _HEADER_KEYS.items():
                if field in found:
                    continue
                if any(cell == name or cell.startswith(name) for name in names):
                    found[field] = col
    return found


def load_ti_unreleased(path):
    """
    The plan workbook -> (tvs_df, zener_df), both shaped like the TI sheets and
    carrying Sampling Date, RTM Date and an Unreleased flag. Missing file or
    unreadable layout gives two empty frames, so the tool runs without it.
    """
    if not path or not os.path.exists(path):
        return pd.DataFrame(), pd.DataFrame()

    try:
        raw = pd.read_excel(path, header=None, dtype=object)
    except Exception as exc:
        print(f"Warning: could not read '{path}': {exc}")
        return pd.DataFrame(), pd.DataFrame()

    cols = _column_map(raw)
    if "opn" not in cols:
        print(f"Warning: no OPNs column found in '{path}'.")
        return pd.DataFrame(), pd.DataFrame()

    tvs_rows, zener_rows = [], []
    pillar = ""
    rtm = ""

    for row in range(len(raw)):
        cell = lambda field: (raw.iat[row, cols[field]] if field in cols else None)

        # The banner the block sits under carries the RTM quarter. Only a cell
        # naming RTM may set it -- a group label like "ESD2IVN48-Q1" also holds
        # a Q and a digit.
        quarter_cell = _text(cell("quarter"))
        rtm_match = _RTM_RE.search(quarter_cell) or (
            _QUARTER_RE.search(quarter_cell) if "rtm" in quarter_cell.lower() else None)
        if rtm_match:
            rtm = f"{rtm_match.group(1)}Q{UNRELEASED_PLAN_YEAR}"

        # Pillars is merged down its block, so it only reads on the first row.
        if _text(cell("pillar")):
            pillar = _text(cell("pillar"))

        opn = _text(cell("opn"))
        if not opn or opn.lower() in ("opns", "opn"):
            continue

        channels = _number(cell("channels"))
        gpn, package, pins = _split_opn(opn, cell("package"), channels)
        vrwm = _number(cell("vrwm"))

        record = {
            "Product or Part number": gpn,
            "Package name": package,
            "Pin count": pins,
            "Sampling Date": _quarter_of(cell("samples")),
            "RTM Date": rtm,
            "Unreleased": True,
        }

        if "zener" in pillar.lower():
            record["Vz (nom) (V)"] = vrwm
            zener_rows.append(record)
            continue

        cap = _number(cell("cap"))
        record.update({
            "Vrwm (V)": vrwm,
            "IO capacitance (typ) (pF)": cap,
            "Bi-/uni-directional": _direction(cell("polarity")),
            "Number of channels": int(channels) if channels else None,
        })
        tvs_rows.append(record)

    tvs_df = pd.DataFrame(tvs_rows)
    zener_df = pd.DataFrame(zener_rows)
    print(f"Loaded {len(tvs_df)} unreleased ESD/TVS and {len(zener_df)} "
          f"unreleased Zener parts from '{os.path.basename(path)}'.")
    return tvs_df, zener_df


def merge_unreleased(released_df, unreleased_df):
    """
    Appends the plan rows to a TI sheet. Columns the plan does not state are
    added as blanks, which the matcher already reads as "not stated".
    """
    if unreleased_df is None or unreleased_df.empty:
        return released_df
    if released_df is None or released_df.empty:
        return unreleased_df.copy()
    merged = pd.concat([released_df, unreleased_df], ignore_index=True, sort=False)
    if "Unreleased" in merged.columns:
        merged["Unreleased"] = merged["Unreleased"].fillna(False)
    return merged