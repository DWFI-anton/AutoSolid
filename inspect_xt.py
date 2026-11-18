#!/usr/bin/env python3
"""Collect simple, non-CAD diagnostics from a Parasolid XT text file.

This script does not try to fully parse Parasolid.  Its purpose is to produce
repeatable evidence for designing an XT classifier.

Examples:
    python inspect_xt.py STENKA-ZADNYAYA.x_t
    python inspect_xt.py --dir path/to/xt-files --json
"""

from __future__ import annotations

import argparse
import html
import json
import math
import re
import sys
from collections import Counter
from pathlib import Path


NUMBER_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$")
FLOAT_RE = re.compile(r"^[+-]?(?:\d+\.\d*|\.\d+)(?:[eE][+-]?\d+)?$")
KEYWORD_RE = re.compile(
    r"(?i)(plane|line|circle|arc|ellipse|cylinder|cone|sphere|torus|spline|bspline|nurbs|surface|curve|face|edge|vertex|body|shell|lump|solid)"
)
COMPLEX_RE = re.compile(
    r"(?i)(circle|arc|ellipse|cylinder|cone|sphere|torus|spline|bspline|nurbs|helix|fillet|chamfer|hole|thread)"
)


def read_text(path: Path) -> str:
    raw = path.read_bytes()
    # XT is normally ASCII-like.  Replacement keeps diagnostics usable for
    # files containing a vendor-specific non-ASCII attribute.
    return html.unescape(raw.decode("utf-8", errors="replace"))


def analyse(path: Path) -> dict:
    raw = path.read_bytes()
    text = html.unescape(raw.decode("utf-8", errors="replace"))
    lines = text.splitlines()
    tokens = re.findall(r"\S+", text)
    numbers = [float(t) for t in tokens if NUMBER_RE.match(t)]
    decimals = [float(t) for t in tokens if FLOAT_RE.match(t)]

    header_end = next(
        (i for i, line in enumerate(lines) if "END_OF_HEADER" in line), None
    )
    header = lines[: header_end + 1] if header_end is not None else lines[:20]

    keywords = Counter(m.group(1).lower() for m in KEYWORD_RE.finditer(text))
    complex_hits = Counter(m.group(1).lower() for m in COMPLEX_RE.finditer(text))

    # The first integer on a line is useful as a corpus fingerprint for XT
    # variants, but it is intentionally not interpreted as a Parasolid type.
    line_prefixes = Counter()
    for line in lines:
        m = re.match(r"^\s*([+-]?\d+)\b", line)
        if m:
            line_prefixes[m.group(1)] += 1

    result = {
        "path": str(path.resolve()),
        "bytes": len(raw),
        "lines": len(lines),
        "tokens": len(tokens),
        "has_parasolid_header": any("PARASOLID" in x.upper() for x in header),
        "header_end_line": header_end + 1 if header_end is not None else None,
        "header": header,
        "keyword_counts": dict(keywords),
        "complex_keyword_counts": dict(complex_hits),
        "decimal_count": len(decimals),
        "decimal_min": min(decimals) if decimals else None,
        "decimal_max": max(decimals) if decimals else None,
        "line_prefix_counts_top20": line_prefixes.most_common(20),
        "contains_replacement_char": "\ufffd" in text,
    }

    # These are deliberately only hints.  XT numeric codes are schema/version
    # dependent and must not be treated as entity types without a real parser.
    hints = []
    if not result["has_parasolid_header"]:
        hints.append("missing_or_stripped_header")
    if complex_hits:
        hints.append("complex_geometry_words_present")
    if result["bytes"] < 10_000:
        hints.append("small_file")
    elif result["bytes"] > 1_000_000:
        hints.append("large_file")
    if not complex_hits and keywords.get("body", 0):
        hints.append("no_obvious_complex_geometry_words")
    result["heuristic_hints"] = hints
    return result


def print_report(report: dict) -> None:
    print(f"FILE: {report['path']}")
    print(f"SIZE: {report['bytes']} bytes ({report['bytes'] / 1024:.1f} KiB)")
    print(f"LINES/TOKENS: {report['lines']} / {report['tokens']}")
    print(f"PARASOLID HEADER: {'yes' if report['has_parasolid_header'] else 'no'}")
    if report["header_end_line"]:
        print(f"HEADER END: line {report['header_end_line']}")
    print(f"DECIMAL TOKENS: {report['decimal_count']}")
    print(f"DECIMAL RANGE: {report['decimal_min']} .. {report['decimal_max']}")
    print("KEYWORDS:", report["keyword_counts"] or "none")
    print("COMPLEXITY WORDS:", report["complex_keyword_counts"] or "none")
    print("LINE PREFIXES:", report["line_prefix_counts_top20"])
    print("HINTS:", ", ".join(report["heuristic_hints"]) or "none")
    print("\nHEADER/BEGINNING:")
    for line in report["header"][:12]:
        print(line)


def main() -> None:
    # Windows consoles may still use cp1251/cp866.  Reports are UTF-8 so
    # filenames and vendor attributes cannot make JSON generation fail.
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser()
    parser.add_argument("path", nargs="?", type=Path)
    parser.add_argument("--dir", type=Path, help="analyse all .x_t files in a directory")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()

    paths = []
    if args.path:
        paths.append(args.path)
    if args.dir:
        paths.extend(sorted(args.dir.glob("*.x_t")))
    if not paths:
        parser.error("provide a file path or --dir")

    reports = [analyse(p) for p in paths]
    if args.json:
        print(json.dumps(reports if len(reports) > 1 else reports[0], ensure_ascii=False, indent=2))
    else:
        for i, report in enumerate(reports):
            if i:
                print("\n" + "=" * 72 + "\n")
            print_report(report)

        if len(reports) > 1:
            sizes = [r["bytes"] for r in reports]
            print("\nCORPUS SIZE SUMMARY:")
            print(f"files={len(sizes)} min={min(sizes)} max={max(sizes)} avg={sum(sizes)/len(sizes):.0f}")


if __name__ == "__main__":
    main()
