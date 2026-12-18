#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""
xlsx_hide_gridlines.py — Clear the Excel/WPS "视图 → 网格线" checkbox for sheets.

Usage:
    python3 xlsx_hide_gridlines.py <unpacked_xlsx_dir>
    python3 xlsx_hide_gridlines.py <unpacked_xlsx_dir> --sheet 明细 --sheet 汇总

For every target worksheet XML this sets showGridLines="0" on each
<sheetView> element and keeps all other view attributes (tabSelected,
zoomScale, panes, ...). A worksheet without <sheetViews> gets
<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>
inserted in the schema-correct position. The edit is text-level, so
comments, namespaces, and untouched parts of the XML stay byte-identical.

Run on the unpacked directory before xlsx_pack.py. The script is
idempotent: already-hidden sheets are reported and left unchanged.
ooxml_check.py (and therefore xlsx_pack.py) rejects a delivered workbook
that still leaves gridlines visible.
"""

from __future__ import annotations

import argparse
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

SSML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OD_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

COMMENT_RE = re.compile(r"<!--.*?-->", re.S)
ROOT_TAG_RE = re.compile(r"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?)worksheet(?:\s|>)")
SHEETVIEWS_TAG_RE = re.compile(
    r"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?)sheetViews(?![A-Za-z0-9_.:-])(?P<attrs>[^>]*)>"
)
SHEETVIEW_TAG_RE = re.compile(
    r"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?)sheetView(?![A-Za-z0-9_.:-])"
    r"(?P<attrs>[^>]*?)(?P<empty>/?)>"
)
SHOW_GRIDLINES_RE = re.compile(
    r"(?i)\bshowGridLines\s*=\s*(?:\"([^\"]*)\"|'([^']*)')"
)
HIDDEN_VALUES = {"0", "false"}


def _mask_comments(text: str) -> str:
    """Blank out comments while keeping every offset stable."""
    return COMMENT_RE.sub(lambda m: " " * len(m.group(0)), text)


def _root_prefix(masked: str) -> str:
    match = ROOT_TAG_RE.search(masked)
    return match.group("prefix") if match else ""


def _set_hidden(attrs: str) -> tuple[str, bool]:
    """Return (new_attrs, changed) with showGridLines='0' enforced."""
    match = SHOW_GRIDLINES_RE.search(attrs)
    if match:
        value = match.group(1) if match.group(1) is not None else match.group(2)
        if (value or "").strip().lower() in HIDDEN_VALUES:
            return attrs, False
        return attrs[: match.start()] + 'showGridLines="0"' + attrs[match.end():], True
    return ' showGridLines="0"' + attrs, True


def _apply(text: str, edits: list[tuple[int, int, str]]) -> str:
    for start, end, replacement in sorted(edits, key=lambda e: e[0], reverse=True):
        text = text[:start] + replacement + text[end:]
    return text


def hide_gridlines_in_text(text: str) -> tuple[str, bool]:
    """Set showGridLines='0' on every sheetView in one worksheet XML string."""
    masked = _mask_comments(text)
    prefix = _root_prefix(masked)
    views_match = SHEETVIEWS_TAG_RE.search(masked)
    edits: list[tuple[int, int, str]] = []

    if views_match is None:
        block = (
            f"<{prefix}sheetViews>"
            f'<{prefix}sheetView showGridLines="0" workbookViewId="0"/>'
            f"</{prefix}sheetViews>\n  "
        )
        insertion = None
        for pattern in (
            rf"<{re.escape(prefix)}sheetFormatPr(?![A-Za-z0-9_.:-])",
            rf"<{re.escape(prefix)}cols(?![A-Za-z0-9_.:-])",
            rf"<{re.escape(prefix)}sheetData(?![A-Za-z0-9_.:-])",
            rf"</{re.escape(prefix)}worksheet>",
        ):
            found = re.search(pattern, masked)
            if found:
                insertion = found.start()
                break
        if insertion is None:
            return text, False
        return _apply(text, [(insertion, insertion, block)]), True

    if views_match.group("attrs").rstrip().endswith("/"):
        # <sheetViews/> self-closing: replace the whole element.
        start = views_match.start()
        end = views_match.end()
        block = (
            f"<{prefix}sheetViews>"
            f'<{prefix}sheetView showGridLines="0" workbookViewId="0"/>'
            f"</{prefix}sheetViews>"
        )
        return _apply(text, [(start, end, block)]), True

    region_start = views_match.end()
    close_match = re.search(
        rf"</{re.escape(prefix)}sheetViews\s*>", masked[region_start:]
    )
    region_end = region_start + close_match.start() if close_match else len(masked)

    view_tags = [
        m
        for m in SHEETVIEW_TAG_RE.finditer(masked, region_start, region_end)
    ]
    if not view_tags:
        if close_match is None:
            return text, False
        child = f'<{prefix}sheetView showGridLines="0" workbookViewId="0"/>'
        position = region_end
        edits.append((position, position, child))
        return _apply(text, edits), True

    changed = False
    for tag in view_tags:
        new_attrs, tag_changed = _set_hidden(tag.group("attrs"))
        if not tag_changed:
            continue
        changed = True
        start = tag.start("attrs")
        end = tag.end("attrs")
        edits.append((start, end, new_attrs))
    if not changed:
        return text, False
    return _apply(text, edits), True


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def sheet_parts(root: Path) -> list[tuple[str, Path]]:
    """Map worksheet names to their XML paths using workbook.xml + rels."""
    workbook_path = root / "xl" / "workbook.xml"
    rels_path = root / "xl" / "_rels" / "workbook.xml.rels"
    if not workbook_path.is_file() or not rels_path.is_file():
        return [
            (p.stem, p)
            for p in sorted((root / "xl" / "worksheets").glob("*.xml"))
        ]

    workbook = ET.fromstring(workbook_path.read_bytes())
    rels = ET.fromstring(rels_path.read_bytes())
    rel_map = {
        rel.get("Id", ""): rel.get("Target", "")
        for rel in rels
        if rel.get("TargetMode", "") != "External"
    }
    result: list[tuple[str, Path]] = []
    for sheet in workbook.iter():
        if _local(sheet.tag) != "sheet":
            continue
        name = sheet.get("name", "")
        rid = sheet.get(f"{{{OD_REL_NS}}}id", "")
        target = rel_map.get(rid, "")
        if not target:
            continue
        part = target.lstrip("/") if target.startswith("/") else f"xl/{target}"
        part = part.replace("\\", "/")
        if not part.startswith("xl/worksheets/"):
            # Chartsheets/dialogsheets/macrosheets have no gridline setting.
            continue
        path = (root / part).resolve()
        try:
            path.relative_to(root.resolve())
        except ValueError:
            continue
        if path.is_file():
            result.append((name, path))
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description='Set showGridLines="0" on every worksheet view (hide Excel/WPS gridlines).'
    )
    parser.add_argument("workdir", help="Unpacked xlsx directory")
    parser.add_argument(
        "--sheet",
        action="append",
        default=[],
        help="Limit to this sheet name; repeat for multiple sheets.",
    )
    args = parser.parse_args(argv)

    root = Path(args.workdir).resolve()
    if not root.is_dir():
        print(f"ERROR: directory not found: {root}", file=sys.stderr)
        return 1

    sheets = sheet_parts(root)
    if not sheets:
        print(f"ERROR: no worksheet XML found under {root / 'xl' / 'worksheets'}", file=sys.stderr)
        return 1

    wanted = set(args.sheet)
    known = {name for name, _ in sheets}
    missing = wanted - known
    if missing:
        print(
            "ERROR: unknown sheet name(s): " + ", ".join(sorted(missing)),
            file=sys.stderr,
        )
        return 1

    changed_count = 0
    for name, path in sheets:
        if wanted and name not in wanted:
            continue
        text = path.read_text(encoding="utf-8")
        new_text, changed = hide_gridlines_in_text(text)
        if changed:
            path.write_text(new_text, encoding="utf-8")
            changed_count += 1
            print(f'  sheet "{name}": showGridLines="0" set ({path.relative_to(root).as_posix()})')
        else:
            print(f'  sheet "{name}": already hidden ({path.relative_to(root).as_posix()})')

    print(
        f"Gridlines hidden: {changed_count} worksheet(s) updated, "
        f"{len([s for s in sheets if not wanted or s[0] in wanted]) - changed_count} already hidden."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
