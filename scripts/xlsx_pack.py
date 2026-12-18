#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""
xlsx_pack.py — Pack a working directory back into a valid xlsx file.

Usage:
    python3 xlsx_pack.py <source_dir> <output.xlsx>
    python3 xlsx_pack.py <source_dir> <output.xlsx> --allow-gridlines

Requirements:
    - source_dir must contain [Content_Types].xml at its root
    - All XML files are re-validated for well-formedness before packing
    - Every worksheet <sheetView> must set showGridLines="0"; run
      xlsx_hide_gridlines.py first, or pass --allow-gridlines when the user
      explicitly wants gridlines visible

The resulting xlsx is a valid ZIP archive with correct OOXML structure.
"""

import argparse
import sys
import os
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import ooxml_check


def _safe_symbol(symbol: str, fallback: str) -> str:
    encoding = getattr(sys.stdout, "encoding", None) or "utf-8"
    try:
        symbol.encode(encoding)
        return symbol
    except UnicodeEncodeError:
        return fallback


def validate_xml_files(source_dir: str) -> list[str]:
    """Return list of XML files that fail to parse."""
    bad = []
    for dirpath, _, filenames in os.walk(source_dir):
        for fname in filenames:
            if fname.endswith(".xml") or fname.endswith(".rels"):
                fpath = os.path.join(dirpath, fname)
                try:
                    ET.parse(fpath)
                except ET.ParseError as e:
                    rel = os.path.relpath(fpath, source_dir)
                    bad.append(f"{rel}: {e}")
    return bad


def pack(source_dir: str, xlsx_path: str, *, allow_gridlines: bool = False) -> None:
    if not os.path.isdir(source_dir):
        print(f"ERROR: Directory not found: {source_dir}", file=sys.stderr)
        sys.exit(1)

    content_types = os.path.join(source_dir, "[Content_Types].xml")
    if not os.path.isfile(content_types):
        print(
            f"ERROR: Missing [Content_Types].xml in {source_dir}\n"
            "  This file is required at the root of every valid xlsx package.",
            file=sys.stderr,
        )
        sys.exit(1)

    # Validate XML well-formedness before packing
    print("Validating XML files...")
    bad_files = validate_xml_files(source_dir)
    if bad_files:
        print("ERROR: The following files have XML parse errors:", file=sys.stderr)
        for b in bad_files:
            print(f"  {b}", file=sys.stderr)
        print(
            "\nFix all XML errors before packing. "
            "A malformed xlsx cannot be opened by Excel or LibreOffice.",
            file=sys.stderr,
        )
        sys.exit(1)

    print(f"{_safe_symbol('✓', 'PASS -')} All XML files are well-formed")

    print("Validating OOXML structure...")
    structural_result = ooxml_check.run_checks(
        Path(source_dir).resolve(), allow_gridlines=allow_gridlines
    )
    if structural_result["errors"]:
        print("ERROR: The following OOXML structural errors were found:", file=sys.stderr)
        for err in structural_result["errors"]:
            print(
                f"  {err['part']}: {err['type']}: {err['message']}",
                file=sys.stderr,
            )
        print(
            "\nFix all structural errors before packing. "
            "Well-formed XML can still trigger Excel repair prompts when OOXML "
            "element order or package relationships are invalid.",
            file=sys.stderr,
        )
        if any(
            err["type"] == "gridlines_visible"
            for err in structural_result["errors"]
        ):
            print(
                "\nGridlines: run xlsx_hide_gridlines.py <source_dir> before packing, "
                "or pass --allow-gridlines when the user explicitly wants gridlines visible.",
                file=sys.stderr,
            )
        sys.exit(1)

    print("PASS - OOXML structure checks passed")
    warnings = structural_result.get("warnings", [])
    if warnings:
        print("OOXML warnings:")
        for warn in warnings:
            print(f"  {warn['part']}: {warn['type']}: {warn['message']}")

    # Count files to pack
    file_count = sum(len(files) for _, _, files in os.walk(source_dir))

    with zipfile.ZipFile(xlsx_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for dirpath, _, filenames in os.walk(source_dir):
            for fname in filenames:
                fpath = os.path.join(dirpath, fname)
                arcname = os.path.relpath(fpath, source_dir)
                z.write(fpath, arcname)

    size = os.path.getsize(xlsx_path)
    print(f"Packed {file_count} files → '{xlsx_path}' ({size:,} bytes)")
    print("\nNext step: run formula_check.py to validate formulas:")
    print(f"  python3 formula_check.py {xlsx_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Pack an unpacked xlsx directory into a valid .xlsx package."
    )
    parser.add_argument("source_dir", help="Unpacked xlsx directory")
    parser.add_argument("output", help="Output .xlsx path")
    parser.add_argument(
        "--allow-gridlines",
        action="store_true",
        help=(
            'Skip the gridline rule. Every worksheet <sheetView> must set '
            'showGridLines="0" unless the user explicitly wants gridlines visible.'
        ),
    )
    args = parser.parse_args()
    pack(args.source_dir, args.output, allow_gridlines=args.allow_gridlines)
