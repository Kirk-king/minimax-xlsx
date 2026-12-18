#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""
ooxml_check.py - Structural OOXML validator for .xlsx packages.

This catches schema-level issues that are still well-formed XML but can make
Excel show "We found a problem with some content" and repair the workbook.

Usage:
    python3 ooxml_check.py <input.xlsx | unpacked_xlsx_dir>
    python3 ooxml_check.py <input.xlsx | unpacked_xlsx_dir> --json
    python3 ooxml_check.py <input.xlsx | unpacked_xlsx_dir> --strict-fonts
    python3 ooxml_check.py <input.xlsx | unpacked_xlsx_dir> --allow-gridlines

Gridline rule: delivered workbooks must set showGridLines="0" on every
worksheet <sheetView> (Excel/WPS 视图 → 网格线 unchecked). Use
xlsx_hide_gridlines.py on an unpacked directory to fix it, or
--allow-gridlines when the user explicitly wants gridlines visible.
"""

from __future__ import annotations

import argparse
import io
import json
import os
from pathlib import Path
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET


SSML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
OD_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
SSML = f"{{{SSML_NS}}}"
DEFAULT_FONT_NAME = "\u6977\u4f53"


# Partial CT_Worksheet child order from ISO/IEC 29500. The list contains the
# elements this skill commonly writes plus nearby elements that affect order.
WORKSHEET_ORDER = {
    "sheetPr": 0,
    "dimension": 1,
    "sheetViews": 2,
    "sheetFormatPr": 3,
    "cols": 4,
    "sheetData": 5,
    "sheetCalcPr": 6,
    "sheetProtection": 7,
    "protectedRanges": 8,
    "scenarios": 9,
    "autoFilter": 10,
    "sortState": 11,
    "dataConsolidate": 12,
    "customSheetViews": 13,
    "mergeCells": 14,
    "phoneticPr": 15,
    "conditionalFormatting": 16,
    "dataValidations": 17,
    "hyperlinks": 18,
    "printOptions": 19,
    "pageMargins": 20,
    "pageSetup": 21,
    "headerFooter": 22,
    "rowBreaks": 23,
    "colBreaks": 24,
    "customProperties": 25,
    "cellWatches": 26,
    "ignoredErrors": 27,
    "smartTags": 28,
    "drawing": 29,
    "legacyDrawing": 30,
    "legacyDrawingHF": 31,
    "picture": 32,
    "oleObjects": 33,
    "controls": 34,
    "webPublishItems": 35,
    "tableParts": 36,
    "extLst": 37,
}


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _read_part(root: Path, part: str) -> bytes:
    return (root / part).read_bytes()


def _list_parts(root: Path) -> set[str]:
    return {
        p.relative_to(root).as_posix()
        for p in root.rglob("*")
        if p.is_file()
    }


def check_xml_well_formed(root: Path, parts: set[str]) -> list[dict[str, str]]:
    errors = []
    for part in sorted(parts):
        if not (part.endswith(".xml") or part.endswith(".rels")):
            continue
        try:
            ET.fromstring(_read_part(root, part))
        except ET.ParseError as exc:
            errors.append({"part": part, "type": "xml_parse", "message": str(exc)})
    return errors


def check_worksheet_order(root: Path, parts: set[str]) -> list[dict[str, str]]:
    errors = []
    for part in sorted(parts):
        if not (part.startswith("xl/worksheets/") and part.endswith(".xml")):
            continue
        worksheet = ET.fromstring(_read_part(root, part))
        last_order = -1
        last_name = ""
        for child in list(worksheet):
            name = _local_name(child.tag)
            order = WORKSHEET_ORDER.get(name)
            if order is None:
                continue
            if order < last_order:
                errors.append(
                    {
                        "part": part,
                        "type": "worksheet_child_order",
                        "message": (
                            f"<{name}> appears after <{last_name}> but must come "
                            f"before it in worksheet XML order."
                        ),
                    }
                )
            else:
                last_order = order
                last_name = name
    return errors


def check_workbook_relationships(root: Path, parts: set[str]) -> list[dict[str, str]]:
    errors = []
    if "xl/workbook.xml" not in parts:
        return [{"part": "xl/workbook.xml", "type": "missing_part", "message": "Missing workbook.xml"}]
    if "xl/_rels/workbook.xml.rels" not in parts:
        return [{"part": "xl/_rels/workbook.xml.rels", "type": "missing_part", "message": "Missing workbook relationships"}]

    workbook = ET.fromstring(_read_part(root, "xl/workbook.xml"))
    rels = ET.fromstring(_read_part(root, "xl/_rels/workbook.xml.rels"))
    rel_map = {rel.get("Id", ""): rel.get("Target", "") for rel in rels}

    for sheet in workbook.findall(f".//{SSML}sheet"):
        name = sheet.get("name", "")
        rid = sheet.get(f"{{{OD_REL_NS}}}id", "")
        target = rel_map.get(rid)
        if not target:
            errors.append(
                {"part": "xl/workbook.xml", "type": "missing_relationship", "message": f"Sheet '{name}' references missing {rid}"}
            )
            continue
        part = target if target.startswith("xl/") else f"xl/{target}"
        if part not in parts:
            errors.append(
                {"part": "xl/_rels/workbook.xml.rels", "type": "missing_target", "message": f"{rid} target not found: {part}"}
            )
    return errors


def check_sheet_selection(root: Path, parts: set[str]) -> list[dict[str, str]]:
    """Keep the active tab and worksheet tabSelected flags in sync."""
    if "xl/workbook.xml" not in parts or "xl/_rels/workbook.xml.rels" not in parts:
        return []
    workbook = ET.fromstring(_read_part(root, "xl/workbook.xml"))
    rels = ET.fromstring(_read_part(root, "xl/_rels/workbook.xml.rels"))
    rel_map = {rel.get("Id", ""): rel.get("Target", "") for rel in rels}
    sheets = workbook.findall(f".//{SSML}sheet")
    views = workbook.findall(f".//{SSML}bookViews/{SSML}workbookView")
    if not views:
        views = [ET.Element("workbookView")]
    selected: dict[int, list[tuple[int, str]]] = {}
    for index, sheet in enumerate(sheets):
        rid = sheet.get(f"{{{OD_REL_NS}}}id", "")
        target = rel_map.get(rid, "")
        if not target:
            continue
        part = target.lstrip("/") if target.startswith("/") else f"xl/{target}"
        part = os.path.normpath(part).replace("\\", "/")
        if part not in parts:
            continue
        worksheet = ET.fromstring(_read_part(root, part))
        for view in worksheet.findall(f".//{SSML}sheetViews/{SSML}sheetView"):
            if view.get("tabSelected", "0").lower() in {"1", "true"}:
                view_id = int(view.get("workbookViewId", "0"))
                selected.setdefault(view_id, []).append((index, sheet.get("name", "")))

    errors = []
    for view_id, view in enumerate(views):
        active_tab = int(view.get("activeTab", "0"))
        if active_tab >= len(sheets):
            errors.append({
                "part": "xl/workbook.xml",
                "type": "active_tab_out_of_range",
                "message": f"workbookView[{view_id}] activeTab={active_tab} exceeds {len(sheets)} sheets",
            })
        selected_sheets = selected.get(view_id, [])
        if len(selected_sheets) > 1:
            errors.append({
                "part": "xl/workbook.xml",
                "type": "multiple_selected_sheets",
                "message": f"workbookView[{view_id}] selects multiple sheets: {', '.join(name for _, name in selected_sheets)}",
            })
        elif len(selected_sheets) == 1 and selected_sheets[0][0] != active_tab:
            errors.append({
                "part": "xl/workbook.xml",
                "type": "active_tab_mismatch",
                "message": f"workbookView[{view_id}] activeTab={active_tab} but tabSelected is '{selected_sheets[0][1]}' at index {selected_sheets[0][0]}",
            })
    return errors


def check_gridlines(root: Path, parts: set[str]) -> list[dict[str, str]]:
    """Require showGridLines="0" on every worksheet view (视图 → 网格线 off).

    A worksheet without <sheetView> inherits Excel's default of visible
    gridlines, so a missing sheetViews element is also a failure.
    """
    if "xl/workbook.xml" not in parts or "xl/_rels/workbook.xml.rels" not in parts:
        return []
    workbook = ET.fromstring(_read_part(root, "xl/workbook.xml"))
    rels = ET.fromstring(_read_part(root, "xl/_rels/workbook.xml.rels"))
    rel_map = {rel.get("Id", ""): rel.get("Target", "") for rel in rels}
    errors: list[dict[str, str]] = []
    for sheet in workbook.findall(f".//{SSML}sheet"):
        name = sheet.get("name", "")
        rid = sheet.get(f"{{{OD_REL_NS}}}id", "")
        target = rel_map.get(rid, "")
        if not target:
            continue
        part = target.lstrip("/") if target.startswith("/") else f"xl/{target}"
        part = os.path.normpath(part).replace("\\", "/")
        if not part.startswith("xl/worksheets/"):
            # Chartsheets/dialogsheets/macrosheets have no gridlines.
            continue
        if part not in parts:
            continue
        worksheet = ET.fromstring(_read_part(root, part))
        views = worksheet.findall(f".//{SSML}sheetViews/{SSML}sheetView")
        if not views:
            errors.append({
                "part": part,
                "type": "gridlines_visible",
                "message": (
                    f"sheet '{name}' has no <sheetView>; gridlines would be visible. "
                    "Run xlsx_hide_gridlines.py on the unpacked directory, or pass "
                    "--allow-gridlines when visible gridlines are intended."
                ),
            })
            continue
        visible = [
            view
            for view in views
            if (view.get("showGridLines", "1") or "1").strip().lower() not in {"0", "false"}
        ]
        if visible:
            errors.append({
                "part": part,
                "type": "gridlines_visible",
                "message": (
                    f"sheet '{name}' leaves gridlines visible ({len(visible)} of "
                    f"{len(views)} <sheetView>). Set showGridLines=\"0\"; run "
                    "xlsx_hide_gridlines.py, or pass --allow-gridlines when visible "
                    "gridlines are intended."
                ),
            })
    return errors


def check_content_types(root: Path, parts: set[str]) -> list[dict[str, str]]:
    errors = []
    if "[Content_Types].xml" not in parts:
        return [{"part": "[Content_Types].xml", "type": "missing_part", "message": "Missing content types"}]
    content_types = ET.fromstring(_read_part(root, "[Content_Types].xml"))
    overrides = {
        override.get("PartName", "").lstrip("/")
        for override in content_types.findall(f"{{{CT_NS}}}Override")
    }
    required = ["xl/workbook.xml"]
    required.extend(sorted(p for p in parts if p.startswith("xl/worksheets/") and p.endswith(".xml")))
    if "xl/styles.xml" in parts:
        required.append("xl/styles.xml")
    if "xl/sharedStrings.xml" in parts:
        required.append("xl/sharedStrings.xml")
    for part in required:
        if part not in overrides:
            errors.append(
                {"part": "[Content_Types].xml", "type": "missing_override", "message": f"Missing Override for /{part}"}
            )
    return errors


def check_relationship_targets(root: Path, parts: set[str]) -> list[dict[str, str]]:
    errors = []
    for rel_part in sorted(part for part in parts if part.endswith(".rels")):
        rels = ET.fromstring(_read_part(root, rel_part))
        rel_dir = Path(rel_part).parent
        if rel_dir.name == "_rels":
            source_dir = rel_dir.parent
        else:
            source_dir = Path("")
        for rel in rels:
            target = rel.get("Target", "")
            target_mode = rel.get("TargetMode", "")
            if not target or target_mode == "External":
                continue
            if target.startswith("/"):
                target_part = target.lstrip("/")
            else:
                target_part = (source_dir / target).as_posix()
            normalized = os.path.normpath(target_part).replace("\\", "/")
            if normalized not in parts:
                errors.append(
                    {
                        "part": rel_part,
                        "type": "missing_relationship_target",
                        "message": f"{rel.get('Id', '')} target not found: {target}",
                    }
                )
    return errors


def check_mc_ignorable_namespaces(root: Path, parts: set[str]) -> list[dict[str, str]]:
    errors = []
    mc_attr = f"{{{MC_NS}}}Ignorable"
    for part in sorted(parts):
        if not (part.endswith(".xml") or part.endswith(".rels")):
            continue
        data = _read_part(root, part)
        try:
            tree_root = ET.fromstring(data)
        except ET.ParseError:
            continue
        ignorable = tree_root.get(mc_attr, "")
        if not ignorable:
            continue
        declared_prefixes: set[str] = set()
        try:
            for event, ns in ET.iterparse(io.BytesIO(data), events=("start-ns",)):
                prefix, _uri = ns
                declared_prefixes.add(prefix)
        except ET.ParseError:
            continue
        missing = [prefix for prefix in ignorable.split() if prefix not in declared_prefixes]
        if missing:
            errors.append(
                {
                    "part": part,
                    "type": "mc_ignorable_namespace_missing",
                    "message": (
                        f"mc:Ignorable references undeclared namespace prefix(es): "
                        f"{', '.join(missing)}"
                    ),
                }
            )
    return errors


def check_font_names(root: Path, parts: set[str], *, strict_fonts: bool = False) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    errors = []
    warnings = []
    if "xl/styles.xml" not in parts:
        return errors, warnings
    styles = ET.fromstring(_read_part(root, "xl/styles.xml"))
    names = styles.findall(f".//{SSML}font/{SSML}name")
    if not names:
        errors.append(
                {"part": "xl/styles.xml", "type": "missing_font_name", "message": "No <font><name> entries found in styles.xml"}
            )
        return errors, warnings
    for index, name in enumerate(names):
        value = name.get("val", "")
        if not value:
            errors.append(
                {"part": "xl/styles.xml", "type": "empty_font_name", "message": f"font[{index}] has an empty name"}
            )
        elif set(value) == {"?"}:
            errors.append(
                {"part": "xl/styles.xml", "type": "mojibake_font_name", "message": f"font[{index}] name is '{value}'"}
            )
        elif value != DEFAULT_FONT_NAME:
            target = errors if strict_fonts else warnings
            target.append(
                {
                    "part": "xl/styles.xml",
                    "type": "unexpected_font_name",
                    "message": f"font[{index}] name is '{value}', expected '{DEFAULT_FONT_NAME}'",
                }
            )
    return errors, warnings


def check_text_mojibake(root: Path, parts: set[str]) -> list[dict[str, str]]:
    errors = []
    text_parts = [
        part
        for part in sorted(parts)
        if part in {"xl/workbook.xml", "xl/sharedStrings.xml"}
        or (part.startswith("xl/worksheets/") and part.endswith(".xml"))
    ]
    for part in text_parts:
        tree = ET.fromstring(_read_part(root, part))
        for elem in tree.iter():
            text = elem.text or ""
            if "??" in text:
                errors.append(
                    {
                        "part": part,
                        "type": "possible_text_mojibake",
                        "message": f"text node contains '??': {text[:80]}",
                    }
                )
            for attr_name, value in elem.attrib.items():
                if "??" in value:
                    errors.append(
                        {
                            "part": part,
                            "type": "possible_attr_mojibake",
                            "message": f"attribute {attr_name} contains '??': {value[:80]}",
                        }
                    )
    return errors


def run_checks(
    root: Path,
    *,
    strict_fonts: bool = False,
    allow_gridlines: bool = False,
) -> dict[str, object]:
    parts = _list_parts(root)
    errors: list[dict[str, str]] = []
    warnings: list[dict[str, str]] = []
    errors.extend(check_xml_well_formed(root, parts))
    if not any(err["type"] == "xml_parse" for err in errors):
        errors.extend(check_worksheet_order(root, parts))
        errors.extend(check_workbook_relationships(root, parts))
        errors.extend(check_sheet_selection(root, parts))
        if not allow_gridlines:
            errors.extend(check_gridlines(root, parts))
        errors.extend(check_relationship_targets(root, parts))
        errors.extend(check_content_types(root, parts))
        errors.extend(check_mc_ignorable_namespaces(root, parts))
        font_errors, font_warnings = check_font_names(root, parts, strict_fonts=strict_fonts)
        errors.extend(font_errors)
        warnings.extend(font_warnings)
        errors.extend(check_text_mojibake(root, parts))
    return {
        "checked_path": str(root),
        "parts_checked": len(parts),
        "error_count": len(errors),
        "warning_count": len(warnings),
        "errors": errors,
        "warnings": warnings,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate structural OOXML rules for xlsx files.")
    parser.add_argument("path", help="Path to .xlsx file or unpacked xlsx directory")
    parser.add_argument("--json", action="store_true", help="Emit JSON output")
    parser.add_argument(
        "--strict-fonts",
        action="store_true",
        help="Treat non-default font names as errors. Default is warning-only for existing workbooks.",
    )
    parser.add_argument(
        "--allow-gridlines",
        action="store_true",
        help=(
            'Skip the gridline rule. By default every worksheet <sheetView> must '
            'set showGridLines="0" (视图 → 网格线 off); only use this flag when '
            "the user explicitly wants gridlines visible."
        ),
    )
    args = parser.parse_args()

    input_path = Path(args.path)
    if not input_path.exists():
        print(f"ERROR: path not found: {input_path}", file=sys.stderr)
        return 1

    with tempfile.TemporaryDirectory() as tmp:
        if input_path.is_dir():
            root = input_path
        else:
            root = Path(tmp) / "xlsx"
            root.mkdir()
            try:
                with zipfile.ZipFile(input_path) as z:
                    z.extractall(root)
            except zipfile.BadZipFile as exc:
                result = {
                    "checked_path": str(input_path),
                    "parts_checked": 0,
                    "error_count": 1,
                    "errors": [{"part": str(input_path), "type": "bad_zip", "message": str(exc)}],
                }
                if args.json:
                    print(json.dumps(result, ensure_ascii=False, indent=2))
                else:
                    print(f"ERROR: not a valid zip/xlsx: {input_path}", file=sys.stderr)
                return 1

        result = run_checks(
            root,
            strict_fonts=args.strict_fonts,
            allow_gridlines=args.allow_gridlines,
        )

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f"OOXML structural check: {args.path}")
        print(f"Parts checked: {result['parts_checked']}")
        print(f"Errors found : {result['error_count']}")
        print(f"Warnings     : {result['warning_count']}")
        for err in result["errors"]:
            print(f"  - {err['part']}: {err['type']}: {err['message']}")
        for warn in result["warnings"]:
            print(f"  - WARNING {warn['part']}: {warn['type']}: {warn['message']}")
        if not result["errors"]:
            print("PASS - No structural OOXML errors detected")

    return 1 if result["errors"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
