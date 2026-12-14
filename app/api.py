"""
api.py -- Flask backend for the Cross Reference Tool frontend.
Run with: python api.py

Database loading goes through applesauce.load_all_dfs(), the same call main()
and categorize_crosses.load_context() make. This file deliberately keeps NO
per-competitor file constants and builds NO all_dfs tuple of its own: that
tuple is positional and get_competitor_specs_leniently unpacks it by position,
so a second copy here drifts out of step the moment a competitor is added, and
every lookup after the drift silently reads the wrong database.
"""

import io
import os
import re
import threading
import uuid
from ti_unreleased import RELEASED_RTM_TEXT
import pandas as pd
from flask import Flask, jsonify, request, send_from_directory
from flask_cors import CORS
from batch_detect import read_batch_file, competitor_key

from applesauce import (
    get_competitor_specs_leniently,
    _COMPETITOR_NAME_ALIASES,
    find_ti_alternatives,
    find_ti_zener_alternatives,
    find_mmbz_direct_cross,
    _generate_ti_opn,
    _get_replacement_type,
    _canonical_to_ti_pkg,
    _canonical_to_ti_pkg_with_pins,
    _classify_digikey_package,
    _classify_ti_package,
    canonical_competitor_name,
    PACKAGE_DISPLAY_MAP,
    NO_CROSS_REASON_KEY,
    load_all_dfs,
    manage_data_files,
    order_by_replacement_code
)
from ti_scrape import fetch_ti_specs_from_excel
from ti_zener_scrape import fetch_ti_zener_specs_from_excel
from parsing import normalize_package

app = Flask(__name__)
CORS(app)

# The frontend is served from here rather than opened as a file:// page, so it
# is always same-origin with the API and there is no second copy of index.html
# to go stale. Caching is off: an edited page should show on refresh, not on
# whenever the browser feels like revalidating.
BASE_DIR = os.path.dirname(os.path.abspath(__file__))


@app.after_request
def _no_cache(response):
    if request.path == "/" or request.path.endswith(".html"):
        response.headers["Cache-Control"] = "no-store, max-age=0"
    return response


@app.route("/", methods=["GET"])
def index():
    return send_from_directory(BASE_DIR, "index.html")

@app.route("/ti.png", methods=["GET"])
def logo():
    return send_from_directory(BASE_DIR, "ti.png")


jobs = {}

# -- Load databases ----------------------------------------------------------
manage_data_files(force_reload=False)
_data = load_all_dfs(force_reload=False)
all_dfs = _data.all_dfs
ti_specs_df = _data.ti_specs_df
ti_zener_specs_df = _data.ti_zener_specs_df

print("All databases loaded. API ready.")

# -- Param keys --------------------------------------------------------------
PARAM_KEYS_TVS = [
    ("Device Name",                      "Device Name"),
    ("Direction",                        "Direction"),
    ("Package",                          "Package"),
    ("Voltage - Reverse Standoff (Typ)", "Vrwm (V)"),
    ("Voltage - Clamping (Max) @ Ipp",   "Vcl @ Ipp (Max)"),
    ("Capacitance",                      "Capacitance"),
    ("Channels",                         "Channels"),
    ("IEC 61000-4-5",                    "IEC 61000-4-5"),
    ("IEC 61000-4-2",                    "IEC 61000-4-2"),
    ("Power Dissipation (Pd)",           "Peak Pulse Power"),
    ("Price ($/ku)",                     "Price ($/ku)"),
    ("Sampling Date",                    "Sampling"),
    ("RTM Date",                         "RTM"),
]
PARAM_KEYS_ZENER = [
    ("Device Name",                      "Device Name"),
    ("Package",                          "Package"),
    ("Voltage - Reverse Standoff (Typ)", "Vz (V)"),
    ("Tolerance",                        "Tolerance"),
    ("Power Dissipation (Pd)",           "Power (Pd)"),
    ("Price ($/ku)",                     "Price ($/ku)"),
    ("Sampling Date",                    "Sampling"),
    ("RTM Date",                         "RTM"),
]


# Batch input columns, matching applesauce modes 2 and 4 and the output of
# build_batch_input.py.
BATCH_PART_COL = "Competitor Parts"
BATCH_NAME_COL = "Competitor Name"

_W_VALUE_RE = re.compile(r'^\s*([\d.]+)\s*W?\s*$', re.IGNORECASE)

# SMA/SMB/SMC TVS diodes are rated on the 10/1000 us surge waveform; only the
# data-line parts use 8/20 us. The scrapers label everything 8/20, so the
# waveform is corrected for these bodies at display time.
_SURGE_8_20_RE = re.compile(r"\(\s*8\s*/\s*20\s*[µu]?s\s*\)", re.IGNORECASE)
_SMX_SURGE_TEXT = "(10/1000µs)"
_SMX_BODIES = ("SMA", "SMB", "SMC")


def _fix_smx_surge(specs):
    """Rewrite the surge waveform on an SMx part, in place."""
    if normalize_package(specs.get("Package", "")) not in _SMX_BODIES:
        return
    surge = str(specs.get("IEC 61000-4-5", "-")).strip()
    if not surge or surge == "-":
        return
    fixed, count = _SURGE_8_20_RE.subn(_SMX_SURGE_TEXT, surge)
    specs["IEC 61000-4-5"] = fixed if count else f"{surge} {_SMX_SURGE_TEXT}"

# -- Helpers -----------------------------------------------------------------
def _format_watts(val_str):
    """TI power figure -> "25 W". Both TI sheets already state power in watts."""
    if not val_str or val_str == "-":
        return val_str
    match = _W_VALUE_RE.match(str(val_str))
    if match:
        try:
            return f"{float(match.group(1)):g} W"
        except ValueError:
            pass
    return val_str


# Why a batch row came back without a cross. One of these lands in the
# "reason" column of every un-crossed row.
REASON_NO_PART = "No part number"
REASON_NO_COMPETITOR = "No competitor name"
REASON_UNKNOWN_COMPETITOR = "Competitor not in database"
REASON_PART_NOT_FOUND = "No specs found for part"
REASON_SPEC_GAP = "Cannot compete: spec gap"
REASON_ERROR = "Error during lookup"

# The finders write NO_CROSS_REASON_KEY onto comp_specs themselves and say
# exactly which gate stopped the part ("through-hole diode...", "SOD-123
# package...", "no TI part within standoff voltage (Vrwm)"). There is no local
# copy of that logic here: a second guess could only mirror the gates
# approximately, and would overwrite the precise reason with a vaguer one.


# -- Shared cross logic ------------------------------------------------------
def _run_cross(part, competitor):
    """
    One competitor part -> (comp_specs, param_keys, alt_specs_list, codes).
    Returns (None, None, [], []) when the part is not in any database.
    """
    comp_specs = get_competitor_specs_leniently(part, competitor, all_dfs)
    if not comp_specs:
        return None, None, [], []

    is_zener = "zener" in str(comp_specs.get("Source File", "")).lower()

    original_pkg = comp_specs.get("Package", "-")
    # Kept so a no-cross reason can name the package the way the sheet spells
    # it ("SOD-123"), not the normalized "SOD123".
    comp_specs["Original Package"] = original_pkg
    comp_specs["Package"] = _canonical_to_ti_pkg_with_pins(
        comp_specs.get("Canonical Package") or _classify_digikey_package(original_pkg, "")
    ) or normalize_package(original_pkg)

        # An MMBZ clamp crosses to the TI part of the same name, ahead of any
    # parametric search. It also has to be looked up in the ESD/TVS database
    # whatever the competitor's own sheet calls it: onsemi files MMBZ15VALT1G
    # as a zener, while TI keeps the MMBZ family on the ESD/TVS side.
    alts = find_mmbz_direct_cross(comp_specs, ti_specs_df)
    if alts:
        is_zener = False
    else:
        alts = (find_ti_zener_alternatives(comp_specs, ti_zener_specs_df) if is_zener
                else find_ti_alternatives(comp_specs, ti_specs_df))
    if not alts:
        # The finder has already recorded why. setdefault only covers an empty
        # list arriving without one.
        comp_specs.setdefault(NO_CROSS_REASON_KEY, REASON_SPEC_GAP)

    param_keys = PARAM_KEYS_ZENER if is_zener else PARAM_KEYS_TVS
    src_df = ti_zener_specs_df if is_zener else ti_specs_df

    pn_col = pin_col = ppp_col = None
    if src_df is not None and not src_df.empty:
        pn_col = next((c for c in src_df.columns if "product or part number" in c.lower()), None)
        pin_col = next((c for c in src_df.columns if "pin count" in c.lower()), None)
        ppp_col = next((c for c in src_df.columns
                        if "peak pulse" in c.lower() or "pd (max)" in c.lower()), None)

    alt_specs_list = []
    alt_codes = []
    for alt in alts[:3]:
        gpn = alt["part_number"]
        specs = (fetch_ti_zener_specs_from_excel(gpn, ti_zener_specs_df, param_keys) if is_zener
                 else fetch_ti_specs_from_excel(gpn, ti_specs_df, param_keys))
        if not specs:
            continue

                # The package cell of the row the matcher actually chose. A GPN can be
        # listed once per body -- ESDS5V0U is in the plan twice, as DPY
        # (DFN1006) and DYA (SOD523) -- and both fetch_ti_specs_from_excel and
        # the plan_rows pick below take the FIRST row for the GPN, which need
        # not be the one that matched the competitor. Everything that depends
        # on the body (displayed package, pin count, OPN suffix) is taken from
        # this cell instead.
        matched_pkg_cell = str(alt.get("package") or "").strip()

        ti_pin_str = "-"
        specs["Sampling Date"] = ""
        specs["RTM Date"] = RELEASED_RTM_TEXT
        if pn_col:
            match_row = src_df[src_df[pn_col].astype(str).str.strip() == gpn.strip()]
            if not match_row.empty:
                # Narrow to the matched body first, so the pin count and dates
                # come off that row rather than off whichever row sorts first.
                pkg_col = next((c for c in src_df.columns
                                if "package name" in str(c).lower()), None)
                if matched_pkg_cell and pkg_col:
                    same_body = match_row[
                        match_row[pkg_col].astype(str).str.strip() == matched_pkg_cell]
                    if not same_body.empty:
                        match_row = same_body
                # A GPN can be in both sheets -- a released part the plan also
                # carries. The plan row is the one with dates on it, so prefer
                # it; without this the released copy comes first and wins.
                plan_rows = (match_row[match_row["Unreleased"] == True]
                             if "Unreleased" in match_row.columns
                             else match_row.iloc[0:0])
                ti_row = plan_rows.iloc[0] if not plan_rows.empty else match_row.iloc[0]
                if pin_col:
                    ti_pin_str = str(ti_row[pin_col])
                if ppp_col:
                    ppp_val = str(ti_row[ppp_col]).strip()
                    if ppp_val not in ("-", "nan", ""):
                        specs["Power Dissipation (Pd)"] = _format_watts(ppp_val)
                if ti_row.get("Unreleased", False) == True:
                    specs["Sampling Date"] = str(ti_row.get("Sampling Date", "") or "")
                    specs["RTM Date"] = str(ti_row.get("RTM Date", "") or "")
        # The matched row's body wins over whatever the GPN lookup returned, so
        # the OPN suffix is generated for the package that actually matched.
        if matched_pkg_cell:
            specs["Package"] = matched_pkg_cell
        specs["OPN"] = _generate_ti_opn(
            gpn, specs.get("Package", "-"), ti_pin_str,
            comp_specs.get("Package", ""), comp_specs.get("Canonical Package"))

        # A TI row can list several bodies; show the one the competitor matched.
        pkg_str = specs.get("Package", "-")
        if pkg_str != "-":
            pkg_list = [p.strip() for p in pkg_str.split(",") if p.strip()]
            comp_canonical = comp_specs.get("Canonical Package") or next(
                (_classify_digikey_package(normalize_package(p.strip()), "")
                 for p in original_pkg.split(",")
                 if _classify_digikey_package(normalize_package(p.strip()), "")), None)
            # `comp_canonical and` matters: an unclassifiable competitor package
            # leaves it None, and _classify_ti_package also returns None for a
            # body it cannot classify, so without the guard the first
            # unclassifiable TI body "matches" None and wins.
            chosen = (next((p for p in pkg_list
                            if comp_canonical
                            and _classify_ti_package(p, None) == comp_canonical), None)
                      or pkg_list[0])
            specs["Package"] = PACKAGE_DISPLAY_MAP.get(normalize_package(chosen), chosen)
        _fix_smx_surge(specs) 
        alt_specs_list.append(specs)
                # A name match fixes its own grade; everything else is judged on specs.
        alt_codes.append(
            alt.get("force_replacement_code")
            or _get_replacement_type(comp_specs, specs, is_zener,
                                     alt.get("is_package_match", False))
            or "-"
        )
    comp_specs["Package"] = _canonical_to_ti_pkg(comp_specs.get("Canonical Package")) or original_pkg
    _fix_smx_surge(comp_specs)   
    alt_specs_list, alt_codes = order_by_replacement_code(alt_specs_list, alt_codes)
    return comp_specs, param_keys, alt_specs_list, alt_codes


def _alt_names(alt_specs_list):
    return [s.get("OPN", s.get("Device Name", "-")) for s in alt_specs_list]

# S/Q/P spelled out, for the batch sheet. The single-part table shows the bare
# letter in its own row; a batch row has no legend beside it, so it carries the
# meaning with it.
REPLACEMENT_CODE_MEANING = {
    "S": "Drop-in replacement",
    "Q": "Pin-to-pin replacement",
    "P": "Similar functionality",
}

# Cells the plan sheet passes through as typed and that say nothing.
_BLANKISH = ("", "-", "N/A", "NA", "NAN", "NONE", "TBD")


def _cross_meaning(code):
    text = str(code or "").strip().upper()
    meaning = REPLACEMENT_CODE_MEANING.get(text)
    return f"{text}: {meaning}" if meaning else "-"


def _availability(specs):
    """
    One cell saying when the part can be had. _run_cross has already stamped
    every alternative with Sampling Date and RTM Date -- RELEASED_RTM_TEXT and a
    blank sampling date for a released part, the plan sheet's own strings for an
    unreleased one, which may be "N/A" or empty.
    """
    rtm = str(specs.get("RTM Date", "") or "").strip()
    sampling = str(specs.get("Sampling Date", "") or "").strip()
    if rtm == RELEASED_RTM_TEXT:
        return RELEASED_RTM_TEXT
    parts = []
    if sampling.upper() not in _BLANKISH:
        parts.append(f"Sampling {sampling}")
    if rtm.upper() not in _BLANKISH:
        parts.append(f"RTM {rtm}")
    return " / ".join(parts) or "-"

# -- Endpoints ---------------------------------------------------------------
@app.route("/competitors", methods=["GET"])
def competitors():
    """
    The competitor picker's source list. Each entry carries the display name,
    the lookup token to send back on /cross and /specs, and every alias the
    dispatcher accepts so the frontend can match on "lf" or "littelfuse" and
    still show "Littelfuse Inc".
    """
    return jsonify({
        "competitors": [
            {"name": canonical, "key": aliases[0], "aliases": list(aliases)}
            for canonical, aliases in _COMPETITOR_NAME_ALIASES.items()
        ]
    })


@app.route("/cross", methods=["POST"])
def cross():
    data = request.json or {}
    part = (data.get("part") or "").strip()
    competitor = (data.get("competitor") or "").strip().lower()
    if not part or not competitor:
        return jsonify({"error": "part and competitor are required"}), 400

    comp_specs, _, alt_specs_list, alt_codes = _run_cross(part, competitor)
    if comp_specs is None:
        return jsonify({"error": f"Could not find specs for '{part}'"}), 404

    return jsonify({
        "competitor_part": part,
        "competitor_name": canonical_competitor_name(competitor),
        "alternatives": _alt_names(alt_specs_list),
        "replacement_codes": alt_codes,
        "no_cross_reason": (comp_specs.get(NO_CROSS_REASON_KEY)
                            if not alt_specs_list else None),
    })


@app.route("/specs", methods=["POST"])
def specs():
    data = request.json or {}
    part = (data.get("part") or "").strip()
    competitor = (data.get("competitor") or "").strip().lower()
    if not part or not competitor:
        return jsonify({"error": "part and competitor are required"}), 400

    comp_specs, param_keys, alt_specs_list, alt_codes = _run_cross(part, competitor)
    if comp_specs is None:
        return jsonify({"error": f"Could not find specs for '{part}'"}), 404

    if not alt_specs_list:
        # Nothing to compare against, so there is no comparison table. A grid
        # of dashes says nothing the reason does not say better. The
        # competitor's own specs still go back, so the page can show the part
        # it found alongside why it has no cross.
        return jsonify({
            "competitor_part": part,
            "competitor_name": canonical_competitor_name(competitor),
            "no_cross": True,
            "no_cross_reason": comp_specs.get(NO_CROSS_REASON_KEY, REASON_SPEC_GAP),
            "competitor_rows": [
                {"label": label,
                 "comp": (str(comp_specs.get(key, "-")).upper()
                          if key == "Device Name" else comp_specs.get(key, "-"))}
                for key, label in param_keys
            ],
            "rows": [],
            "alt_names": [],
        })

    rows = []
    for key, label in param_keys:
        comp_val = comp_specs.get(key, "-")
        if key == "Device Name":
            comp_val = str(comp_val).upper()
        row = {"label": label, "comp": comp_val}
        for i, alt in enumerate(alt_specs_list):
            row[f"alt{i + 1}"] = (alt.get("OPN", alt.get("Device Name", "-"))
                                  if key == "Device Name" else alt.get(key, "-"))
        for i in range(len(alt_specs_list), 3):
            row[f"alt{i + 1}"] = "-"
        rows.append(row)

    code_row = {"label": "Replacement Code", "comp": "-"}
    for i in range(3):
        code_row[f"alt{i + 1}"] = alt_codes[i] if i < len(alt_codes) else "-"
    rows.append(code_row)

    return jsonify({
        "competitor_part": part,
        "competitor_name": canonical_competitor_name(competitor),
        "rows": rows,
        "alt_names": _alt_names(alt_specs_list),
    })


def _process_batch_job(job_id, df):
    CHUNK_SIZE = 2000  # Change to 10000 for production
    chunk_results = []
    chunk_index = 1

    for index, row in df.iterrows():
        part = str(row[BATCH_PART_COL]).strip()
        raw_name = str(row[BATCH_NAME_COL]).strip()
        # "Alpha & Omega Semiconductor Ltd" -> "aos". The dispatcher matches
        # alias tokens, so a formal name has to be converted before lookup.
        competitor = competitor_key(raw_name) or raw_name.lower()
        result = {
            "part": part,
            "competitor": canonical_competitor_name(competitor),
            "alt1": "-", "code1": "-", "cross1": "-", "avail1": "-",
            "alt2": "-", "code2": "-", "cross2": "-", "avail2": "-",
            "reason": "",
        }
        if not part or part.lower() == "nan":
            result["reason"] = REASON_NO_PART
        elif not raw_name or raw_name.lower() == "nan":
            result["reason"] = REASON_NO_COMPETITOR
        else:
            try:
                comp_specs, _, alt_specs_list, alt_codes = _run_cross(part, competitor)
            except Exception as exc:
                # One bad part must not take the whole job down.
                print(f"[Batch {job_id}] '{part}' ({competitor}) failed: {exc}")
                comp_specs, alt_specs_list, alt_codes = None, [], []
                result["reason"] = REASON_ERROR

            if not result["reason"]:
                if comp_specs is None:
                    # A known competitor whose database lacks the part, versus a
                    # name the tool has no database for at all.
                    result["reason"] = (REASON_PART_NOT_FOUND if competitor_key(raw_name)
                                        else REASON_UNKNOWN_COMPETITOR)
                elif not alt_specs_list:
                    result["reason"] = comp_specs.get(NO_CROSS_REASON_KEY) or REASON_SPEC_GAP

                    # Two alternates, not three. The slice happens HERE and not in
            # _run_cross: that function orders by S/Q/P only after fetching all
            # three, so cutting earlier would drop an S that ranked third on
            # score. By this point the list is already S, Q, P.
            opns = _alt_names(alt_specs_list) + ["-", "-"]
            codes = list(alt_codes) + ["-", "-"]
            avails = [_availability(s) for s in alt_specs_list] + ["-", "-"]
            result.update({
                "alt1": opns[0], "code1": codes[0],
                "cross1": _cross_meaning(codes[0]), "avail1": avails[0],
                "alt2": opns[1], "code2": codes[1],
                "cross2": _cross_meaning(codes[1]), "avail2": avails[1],
            })

        chunk_results.append(result)
        jobs[job_id]["results"].append(result)
        jobs[job_id]["progress"] = index + 1

        if len(chunk_results) == CHUNK_SIZE:
            _save_chunk(job_id, chunk_results, chunk_index)
            chunk_index += 1
            chunk_results = []

    if chunk_results:
        _save_chunk(job_id, chunk_results, chunk_index)

    jobs[job_id]["status"] = "complete"


def _save_chunk(job_id, results, chunk_index):
    downloads_dir = os.path.join(os.path.expanduser("~"), "Downloads", "batch_output")
    os.makedirs(downloads_dir, exist_ok=True)
    filename = os.path.join(downloads_dir, f"results_{job_id}_part{chunk_index}.xlsx")
    pd.DataFrame(results).to_excel(filename, index=False)
    print(f"[Batch {job_id}] Saved chunk {chunk_index} ({len(results)} parts) -> {filename}")
    jobs[job_id].setdefault("saved_files", []).append(filename)


@app.route("/batch_start", methods=["POST"])
def batch_start():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400
    try:
        batch_df, detected = read_batch_file(request.files["file"], all_dfs)
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        return jsonify({"error": f"Could not read the file: {exc}"}), 400

    print(f"Batch columns: parts from {detected['part_column']}, "
          f"competitors from {detected['competitor_column']}")

    job_id = str(uuid.uuid4())
    jobs[job_id] = {"progress": 0, "total": len(batch_df), "status": "processing", "results": []}
    threading.Thread(target=_process_batch_job, args=(job_id, batch_df), daemon=True).start()
    return jsonify({"job_id": job_id, "detected": detected})

@app.route("/batch_files/<job_id>", methods=["GET"])
def batch_files(job_id):
    job = jobs.get(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404
    return jsonify({"saved_files": job.get("saved_files", [])})


@app.route("/batch_status/<job_id>", methods=["GET"])
def batch_status(job_id):
    job = jobs.get(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404
    return jsonify(job)


if __name__ == "__main__":
    app.run(debug=False, port=5000)