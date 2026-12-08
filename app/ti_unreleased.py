"""
ti_unreleased.py -- read the unreleased (plan) TI parts workbook.

ti_unreleased_specs is the roadmap sheet, not a parametric export: it carries
only the few parameters that are decided this early. This module turns it into
two frames shaped like ti_specs.xlsx and ti_zener_specs.xlsx, so the ordinary
matcher can score these parts alongside released ones.

The sheet is read as a plain table -- one header row, one part per row:

    Pillars | OPNs | Polarity | Package Name | Number of Channels |
    Vrwm(V) | Cap (pF) | Samples | RTM

What is derived rather than read:
  Zener?      from the Pillars column: "Zeners" routes to the Zener frame,
              everything else (ESD, TVS) to the TVS frame.
  Package     from the Package Name column, worked backwards: the sheet's
              three-letter code plus R is the OPN suffix (DBZ -> DBZR ->
              SOT-23-3), with the suffix on the OPN itself as the fallback.
  GPN         the OPN with that suffix removed (-> ESD2CANFD60-Q1), so
              _generate_ti_opn rebuilds the orderable number as the sheet
              has it.

Samples and RTM are passed through exactly as typed. A row with no Vrwm is
skipped: without it there is nothing to cross on.

Used by applesauce.load_all_dfs:
    tvs_df, zener_df = load_ti_unreleased(TI_UNRELEASED_SPECS_FILE)
"""

import os
import re

import pandas as pd

RELEASED_RTM_TEXT = "Available now!"

# Header text -> the field it feeds. Matched against the header row lowercased,
# so column order can change without breaking this.
_HEADER_KEYS = {
    "pillar": ("pillars", "pillar"),
    "opn": ("opns", "opn"),
    "polarity": ("polarity",),
    "package": ("package name", "package"),
    "channels": ("number of channels", "channels"),
    "vrwm": ("vrwm(v) or vz", "vrwm(v)", "vrwm", "vz"),
    "cap": ("cap (pf)", "cap(pf)", "cap"),
    "samples": ("samples", "sampling"),
    "rtm": ("rtm",),
}

# The workbook may be saved in any of these; .xlsb needs the pyxlsb engine.
_EXTENSIONS = (".xlsx", ".xlsb", ".xlsm", ".xls")
_SUFFIX_RE = re.compile(r"([A-Z]{4})$")

# Every TI Zener is a 5% part, so the plan sheet does not carry a tolerance
# column; the figure is the same for all of them.
ZENER_TOLERANCE = "5"

# Zener power is a property of the body, not of the voltage -- the related
# products table on the datasheet gives one figure per package for the whole
# family. Keyed on the canonical code's body so it does not depend on how the
# package name happens to be spelled.
#   BZX84Cx   SOT-23    430 mW      SZMM3Zx  SOD-323  300 mW
#   BZX84WCx  SC-70     360 mW      SZMM5Zx  SOD-523  290 mW
#   BZX884Cx  DFN1006   250 mW
ZENER_PD_BY_PACKAGE = {
    "SOT233": 0.43,
    "SC703": 0.36,
    "DFN1006": 0.25,
    "SOD323": 0.30,
    "SOD523": 0.29,
}

# An unreleased column is renamed to whatever the released sheet calls the same
# thing before the two are concatenated. Without this a near-miss in spelling
# makes a second column, and the matcher's "first column containing tolerance"
# lookup finds the released one, reading every plan row as blank.
_COLUMN_ALIASES = {
    "Product or Part number": ("product or part number",),
    "Package name": ("package name",),
    "Pin count": ("pin count",),
    "Tolerance": ("tolerance",),
    "Pd (max) (W)": ("pd (max)",),
    "Vz (nom) (V)": ("vz (nom)", "vz(", "vz "),
    "Vrwm (V)": ("vrwm",),
    "IO capacitance (typ) (pF)": ("io capacitance",),
    "Bi-/uni-directional": ("bi-/uni", "directional"),
    "Number of channels": ("number of channels",),
}


def _text(value):
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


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
    (suffix -> [canonical codes], canonical -> TI package name).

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
    OPN + the sheet's package code -> (GPN, TI package name, pin count,
    canonical code).

    The sheet's Package Name column holds the three-letter code, and the OPN
    suffix is that code plus R -- so the package is read from the column and
    the suffix only has to be recognised at the end of the OPN to be stripped
    off. Where the column is blank the four letters of the OPN are used
    instead. The automotive Q1 comes off first, so those four letters are the
    package suffix rather than "ARQ1". A suffix shared by several pin counts
    (DRLR is every SOT-5X3) is settled by the channel count, since a part
    needs a pin per channel plus a ground.
    """
    by_suffix, canonical_to_pkg = _suffix_tables()

    flat = re.sub(r"[^A-Z0-9]", "", _text(opn).upper())
    base, auto = (flat[:-2], True) if flat.endswith("Q1") else (flat, False)

    # Package Name first, the OPN's own last four letters second.
    code = re.sub(r"[^A-Z]", "", _text(package_code).upper())
    suffix = f"{code}R" if f"{code}R" in by_suffix else ""
    if not suffix:
        match = _SUFFIX_RE.search(base)
        if match and match.group(1) in by_suffix:
            suffix = match.group(1)

    gpn = base[:-len(suffix)] if (suffix and base.endswith(suffix)) else base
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
        return gpn, _text(package_code) or "-", None, None
    return gpn, canonical_to_pkg(canonical), int(canonical.rsplit("_", 1)[1]), canonical


def _zener_pd(canonical, package_name):
    """Pd in watts for a Zener body, or None for a package not in the table."""
    body = canonical.rsplit("_", 1)[0] if canonical else ""
    if body not in ZENER_PD_BY_PACKAGE:
        # No canonical code -- fall back to the package name with its
        # punctuation taken out, so "SOD-323" still finds "SOD323".
        body = re.sub(r"[^A-Z0-9]", "", _text(package_name).upper())
    return ZENER_PD_BY_PACKAGE.get(body)


def _resolve_path(path):
    """
    The given path, or the same name under another spreadsheet extension.
    Lets the file be saved as .xlsb or .xlsx without touching the constant.
    """
    if not path:
        return None
    if os.path.exists(path):
        return path
    stem = os.path.splitext(path)[0]
    for ext in _EXTENSIONS:
        if os.path.exists(stem + ext):
            return stem + ext
    return None


def _read_workbook(path):
    """The whole sheet, unheadered. .xlsb needs pyxlsb, which may be absent."""
    # na_filter off so Samples and RTM come through as typed: pandas otherwise
    # reads "N/A" as a missing value and the cell would report blank.
    kwargs = {"header": None, "dtype": object, "na_filter": False}
    if path.lower().endswith(".xlsb"):
        kwargs["engine"] = "pyxlsb"
    return pd.read_excel(path, **kwargs)


def _header_row(raw, scan_rows=10):
    """(row index, {field: column}) for the first row that looks like headers."""
    for row in range(min(scan_rows, len(raw))):
        found = {}
        for col in range(raw.shape[1]):
            cell = _text(raw.iat[row, col]).lower()
            if not cell:
                continue
            for field, names in _HEADER_KEYS.items():
                if field not in found and any(cell == name or cell.startswith(name)
                                              for name in names):
                    found[field] = col
        if "opn" in found and "vrwm" in found:
            return row, found
    return None, {}


def load_ti_unreleased(path):
    """
    The plan workbook -> (tvs_df, zener_df), both shaped like the TI sheets and
    carrying Sampling Date, RTM Date and an Unreleased flag. Missing file or
    unreadable layout gives two empty frames, so the tool runs without it.
    """
    resolved = _resolve_path(path)
    if not resolved:
        return pd.DataFrame(), pd.DataFrame()

    try:
        raw = _read_workbook(resolved)
    except ImportError:
        print(f"Warning: '{os.path.basename(resolved)}' is an .xlsb file; "
              f"run 'pip install pyxlsb' or save it as .xlsx.")
        return pd.DataFrame(), pd.DataFrame()
    except Exception as exc:
        print(f"Warning: could not read '{resolved}': {exc}")
        return pd.DataFrame(), pd.DataFrame()

    header_row, cols = _header_row(raw)
    if header_row is None:
        print(f"Warning: no OPNs/Vrwm header row found in '{resolved}'.")
        return pd.DataFrame(), pd.DataFrame()

    tvs_rows, zener_rows = [], []
    skipped_no_vrwm = 0
    pillar = ""

    for row in range(header_row + 1, len(raw)):
        cell = lambda field: (raw.iat[row, cols[field]] if field in cols else None)

        # One pillar per row now, but a blank carries the last one down rather
        # than silently filing an ESD part as a Zener or the reverse.
        if _text(cell("pillar")):
            pillar = _text(cell("pillar"))

        opn = _text(cell("opn"))
        if not opn:
            continue

        # No working voltage, nothing to cross on -- the part is not offered.
        vrwm = _number(cell("vrwm"))
        if vrwm is None:
            skipped_no_vrwm += 1
            continue

        channels = _number(cell("channels"))
        gpn, package, pins, canonical = _split_opn(opn, cell("package"), channels)

        record = {
            "Product or Part number": gpn,
            "Package name": package,
            "Pin count": pins,
            # Both pass through exactly as typed, "N/A" and blanks included.
            "Sampling Date": _text(cell("samples")),
            "RTM Date": _text(cell("rtm")),
            "Unreleased": True,
        }

        if "zener" in pillar.lower():
            record["Vz (nom) (V)"] = vrwm
            record["Tolerance"] = ZENER_TOLERANCE
            record["Pd (max) (W)"] = _zener_pd(canonical, package)
            zener_rows.append(record)
            continue

        record.update({
            "Vrwm (V)": vrwm,
            "IO capacitance (typ) (pF)": _number(cell("cap")),
            "Bi-/uni-directional": _direction(cell("polarity")),
            "Number of channels": int(channels) if channels else None,
        })
        tvs_rows.append(record)

    tvs_df = pd.DataFrame(tvs_rows)
    zener_df = pd.DataFrame(zener_rows)
    skipped = f", skipped {skipped_no_vrwm} with no Vrwm" if skipped_no_vrwm else ""
    print(f"Loaded {len(tvs_df)} unreleased ESD/TVS and {len(zener_df)} "
          f"unreleased Zener parts from '{os.path.basename(resolved)}'{skipped}.")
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

    # Line each column up with the released sheet's own spelling first.
    renames = {}
    for col, aliases in _COLUMN_ALIASES.items():
        if col not in unreleased_df.columns or col in released_df.columns:
            continue
        existing = next((c for c in released_df.columns
                         if any(alias in str(c).lower() for alias in aliases)), None)
        if existing:
            renames[col] = existing
    if renames:
        unreleased_df = unreleased_df.rename(columns=renames)

    merged = pd.concat([released_df, unreleased_df], ignore_index=True, sort=False)
    if "Unreleased" in merged.columns:
        merged["Unreleased"] = merged["Unreleased"].fillna(False)
    return merged