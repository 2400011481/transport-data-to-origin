# -*- coding: utf-8 -*-
"""LabVIEW text-file inspection and conservative segment detection.

The measurement VIs write plain tab-separated text.  This module is deliberately
read-only: it inventories files and reports what can be inferred from the file
itself without silently turning an ambiguous trace into a derived quantity.
"""
from __future__ import annotations

import hashlib
import json
import math
import re
from pathlib import Path


PROFILES = {
    "iv8": {
        "columns": ("Temp (K)", "Field (Oe)", "Count", "current (A)",
                     "ch1 voltage (V)", "ch2 voltage (V)", "offset (V)", "time (ms)"),
        "roles": ("temp", "field", "count", "current", "ch1_voltage",
                   "ch2_voltage", "offset", "time"),
    },
    "contact7": {
        "columns": ("Temp (K)", "Field (Oe)", "Count", "current (A)",
                     "voltage (V)", "offset (V)", "time (ms)"),
        "roles": ("temp", "field", "count", "current", "voltage", "offset", "time"),
    },
    "rt11": {
        "columns": ("Temp (K)", "Field (Oe)", "current (A)",
                     "ch1 voltage (V)", "ch1 Offset (V)",
                     "ch1 Resistance (Ohm)", "ch2 voltage (V)",
                     "ch2 Offset (V)", "ch2 Resistance (Ohm)",
                     "time (ms)", "V0 (V)"),
        "roles": ("temp", "field", "current", "ch1_voltage", "ch1_offset",
                   "ch1_resistance", "ch2_voltage", "ch2_offset",
                   "ch2_resistance", "time", "v0"),
    },
    "logic5": {
        "columns": ("time (s)", "I1 (A)", "I2 (A)", "V sample (V)", "V R (V)"),
        "roles": ("time", "i1", "i2", "sample_voltage", "r_voltage"),
    },
}


def _header_key(header):
    return tuple(str(x).strip() for x in header)


def identify_header(header):
    """Return the exact LabVIEW profile, or ``unknown``.

    Exact ordered matches are preferred; a profile with extra columns is
    reported as ``unknown`` so that a new format cannot be accidentally treated
    as an old one.
    """
    key = _header_key(header)
    for name, profile in PROFILES.items():
        if key == profile["columns"]:
            return name
    return "unknown"


def _to_float(cell):
    try:
        value = float(cell.strip())
    except (AttributeError, ValueError):
        return None
    return value if math.isfinite(value) else None


def _guess_kind(path, profile):
    text = str(path).lower()
    if profile == "logic5" or "logic" in text:
        return "logic"
    if any(x in text for x in ("rth", "rt h", "rh")):
        return "rth/rh"
    if any(x in text for x in ("rotator", "hall", "deg")):
        return "angle/hall"
    if "rt" in text and "iv" not in text:
        return "rt"
    if "iv" in text:
        return "iv"
    return "measurement"


def _line_rows(path, encoding="utf-8", sep="\t"):
    with open(path, "r", encoding=encoding, errors="replace", newline="") as fh:
        return [(n, line.rstrip("\r\n")) for n, line in enumerate(fh, 1)
                if line.strip()]


def _segment_records(header, rows, sep):
    segments = []
    current = []
    for line_no, line in rows:
        cells = [x.strip() for x in line.split(sep)]
        if cells == list(header):
            if current:
                segments.append(current)
            current = []
            continue
        current.append((line_no, cells))
    if current:
        segments.append(current)
    return segments


def _numeric_stats(header, segments):
    by_name = {name: [] for name in header}
    missing = []
    nonnumeric = []
    rows = 0
    for seg in segments:
        for line_no, cells in seg:
            rows += 1
            for i, name in enumerate(header):
                cell = cells[i] if i < len(cells) else ""
                if not cell:
                    by_name[name].append(None)
                    missing.append({"line": line_no, "column": name})
                else:
                    value = _to_float(cell)
                    by_name[name].append(value)
                    if value is None:
                        nonnumeric.append({"line": line_no, "column": name, "value": cell})
    return by_name, rows, missing, nonnumeric


def _sweep_segments(header, values, line_numbers):
    """Describe direction changes in a current trace without assigning physics."""
    if "current (A)" not in header:
        return []
    currents = values["current (A)"]
    if not currents:
        return []
    cuts = [0]
    direction = []
    for i in range(1, len(currents)):
        a, b = currents[i - 1], currents[i]
        if a is None or b is None:
            direction.append(0)
        elif b > a:
            direction.append(1)
        elif b < a:
            direction.append(-1)
        else:
            direction.append(0)
    last_direction = 0
    for i, d in enumerate(direction, 1):
        # Zeros do not reset the previous nonzero direction. Keeping that
        # state avoids rescanning an ever-growing prefix on long sweeps.
        if d and last_direction and d != last_direction:
            cuts.append(i - 1)
        if d:
            last_direction = d
    cuts.append(len(currents))
    cuts = sorted(set(x for x in cuts if 0 <= x < len(currents))) + [len(currents)]
    out = []
    for a, b in zip(cuts, cuts[1:]):
        cur = [x for x in currents[a:b] if x is not None]
        if not cur:
            continue
        out.append({
            "row_start": line_numbers[a],
            "row_end": line_numbers[b - 1],
            "rows": b - a,
            "current_min_a": min(cur),
            "current_max_a": max(cur),
            "direction": "increasing" if cur[-1] > cur[0] else
                         "decreasing" if cur[-1] < cur[0] else "constant",
            "has_zero_current": any(x == 0 for x in cur),
        })
    return out


def inspect_file(path, encoding="utf-8", sep="\t"):
    """Inspect one file and return a JSON-serialisable report."""
    path = Path(path).resolve()
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(block)
    rows = _line_rows(path, encoding=encoding, sep=sep)
    if not rows:
        return {"path": str(path), "sha256": digest.hexdigest(), "profile": "empty",
                "kind": "unknown", "warnings": ["empty file"]}
    header = tuple(x.strip() for x in rows[0][1].split(sep))
    profile = identify_header(header)
    segments = _segment_records(header, rows[1:], sep)
    values, nrows, missing, nonnumeric = _numeric_stats(header, segments)
    line_numbers = [line for seg in segments for line, _ in seg]
    warnings = []
    if profile == "unknown":
        warnings.append("header does not exactly match a registered LabVIEW format")
    if missing:
        warnings.append(f"{len(missing)} missing cells; rows remain aligned")
    if nonnumeric:
        warnings.append(f"{len(nonnumeric)} non-numeric cells")
    if len(segments) > 1:
        warnings.append(f"{len(segments)} data segments separated by repeated headers")
    if "current (A)" in values and any(x == 0 for x in values["current (A)"] if x is not None):
        warnings.append("contains zero-current samples")
    filename_text = path.as_posix().lower()
    if profile == "logic5" and any(x in filename_text for x in ("iv", "rth")):
        warnings.append("filename suggests IV/RTH but header is logic5")
    if profile in ("iv8", "contact7") and "logic" in filename_text:
        warnings.append("filename suggests logic but header is IV/contact")
    report = {
        "path": str(path),
        "sha256": digest.hexdigest(),
        "bytes": path.stat().st_size,
        "header": list(header),
        "columns": len(header),
        "profile": profile,
        "kind": _guess_kind(path, profile),
        "rows": nrows,
        "data_segments": len(segments),
        "source_lines": line_numbers,
        "missing_cells": missing,
        "nonnumeric_cells": nonnumeric,
        "sweep_segments": _sweep_segments(header, values, line_numbers),
        "warnings": warnings,
    }
    # The generic direction report is useful for every current trace.  For an
    # IV/contact file, add the stricter mirror-sweep audit already used by the
    # Origin planner, including physical source line ranges and rejection
    # reasons.  This is still an audit only; it never edits or drops rows.
    if profile in ("iv8", "contact7"):
        try:
            from .analysis import split_iv_file
            complete, skipped = split_iv_file(str(path), {"sep": sep, "header_rows": 1,
                                                          "encoding": encoding})
            report["complete_iv_segments"] = complete
            report["skipped_iv_segments"] = skipped
            if skipped:
                warnings.append(f"{len(skipped)} current segments rejected by mirror-IV checks")
        except Exception as exc:
            report["iv_audit_error"] = str(exc)
            warnings.append(f"mirror-IV audit unavailable: {exc}")
    return report


def inspect_tree(root, extensions=(".txt", ".dat", ".csv")):
    root = Path(root).resolve()
    paths = [p for p in root.rglob("*") if p.is_file() and p.suffix.lower() in extensions]
    return [inspect_file(p) for p in sorted(paths, key=lambda p: str(p).lower())]


def render_report(reports):
    lines = ["# LabVIEW 数据格式检查报告", "", f"文件数：{len(reports)}", ""]
    counts = {}
    for report in reports:
        counts[report.get("profile", "unknown")] = counts.get(report.get("profile", "unknown"), 0) + 1
    lines.append("格式统计：" + ", ".join(f"{k}={v}" for k, v in sorted(counts.items())))
    lines.append("")
    for report in reports:
        lines += [f"## {report['path']}", "",
                  f"- profile: `{report.get('profile')}`; kind: `{report.get('kind')}`; rows: {report.get('rows', 0)}",
                  f"- sha256: `{report.get('sha256', '')}`",
                  f"- data segments: {report.get('data_segments', 0)}"]
        if report.get("sweep_segments"):
            lines.append("- sweep segments:")
            for seg in report["sweep_segments"]:
                lines.append(f"  - lines {seg['row_start']}-{seg['row_end']}, "
                             f"{seg['direction']}, {seg['current_min_a']:.6g}..{seg['current_max_a']:.6g} A")
        if report.get("complete_iv_segments"):
            lines.append(f"- complete mirror-IV segments: {len(report['complete_iv_segments'])}")
        if report.get("skipped_iv_segments"):
            lines.append("- skipped IV segments:")
            for seg in report["skipped_iv_segments"]:
                lines.append(f"  - lines {seg.get('line_range')}: {seg.get('reason', 'rejected')}")
        if report.get("warnings"):
            lines.append("- warnings:")
            lines.extend(f"  - {w}" for w in report["warnings"])
        lines.append("")
    return "\n".join(lines)


def json_text(reports):
    return json.dumps(reports, ensure_ascii=False, indent=2)
