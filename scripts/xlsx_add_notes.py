#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""Add traditional Excel cell notes to an unpacked workbook from an output spec.

Usage: xlsx_add_notes.py UNPACKED --spec output-spec.json [--replace]
Optional step: call only for necessary, explicitly listed notes. Omitted/empty
notes produce no new parts and preserve existing notes; no explanations are inferred.
All target sheets/notes are validated before any writes. Existing different notes
require --replace; identical notes are a no-op. Unrelated parts are never rewritten.
"""
from __future__ import annotations

import argparse
import json
import posixpath
import re
from pathlib import Path
import sys
from xml.dom import minidom

from ooxml_check import WORKSHEET_ORDER

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
C = "http://schemas.openxmlformats.org/package/2006/content-types"
V = "urn:schemas-microsoft-com:vml"
X = "urn:schemas-microsoft-com:office:excel"
O = "urn:schemas-microsoft-com:office:office"


def elements(parent, namespace, name):
    return list(parent.getElementsByTagNameNS(namespace, name))


def node(doc, parent, namespace, name, attrs=None, text=None):
    result = doc.createElementNS(namespace, name)
    # minidom does not serialize namespace bindings automatically. An explicit
    # local default also works when existing OOXML uses prefixed roots.
    if namespace and ":" not in name:
        result.setAttribute("xmlns", namespace)
    for key, value in (attrs or {}).items():
        result.setAttribute(key, str(value))
    if text is not None:
        result.appendChild(doc.createTextNode(text))
    parent.appendChild(result)
    return result


def part_target(source, target):
    target = target.replace("\\", "/")
    result = posixpath.normpath(target.lstrip("/") if target.startswith("/")
                               else posixpath.join(posixpath.dirname(source), target))
    if result.startswith("../") or result in ("..", ".") or ":" in result:
        raise ValueError(f"Unsafe package relationship: {target}")
    return result


def cell_position(address):
    match = re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]{0,6})", address)
    if not match:
        raise ValueError(f"Invalid cell address: {address}")
    col = 0
    for char in match[1]:
        col = col * 26 + ord(char) - 64
    row = int(match[2])
    if col > 16384 or row > 1048576:
        raise ValueError(f"Invalid cell address: {address}")
    return row - 1, col - 1


def text_content(element):
    return "".join(child.data if child.nodeType in (child.TEXT_NODE, child.CDATA_SECTION_NODE)
                   else text_content(child) for child in element.childNodes)


def add_notes(directory: Path, spec: dict, replace: bool = False, author: str = "Codex") -> dict:
    root = directory.resolve()
    if not root.is_dir() or not (root / "[Content_Types].xml").is_file():
        raise ValueError("Expected an unpacked OOXML workbook directory")
    staged = {}

    def read(part):
        path = (root / part).resolve()
        if not path.is_relative_to(root):
            raise ValueError(f"Part escapes workbook directory: {part}")
        return staged[part] if part in staged else path.read_bytes()

    def parse(part):
        return minidom.parseString(read(part))

    def store(part, doc):
        staged[part] = doc.toxml(encoding="utf-8")

    def unique_part(pattern):
        number = 1
        while (root / pattern.format(number)).exists() or pattern.format(number) in staged:
            number += 1
        return pattern.format(number)

    workbook = parse("xl/workbook.xml")
    wb_rels = parse("xl/_rels/workbook.xml.rels")
    relation_map = {r.getAttribute("Id"): r for r in elements(wb_rels, P, "Relationship")}
    sheet_paths = {}
    for sheet in elements(workbook, S, "sheet"):
        relation = relation_map.get(sheet.getAttributeNS(R, "id"))
        if relation is None or relation.getAttribute("TargetMode") == "External":
            raise ValueError("Unresolved worksheet relationship")
        sheet_paths[sheet.getAttribute("name")] = part_target("xl/workbook.xml", relation.getAttribute("Target"))
    entries = spec.get("sheets")
    if not isinstance(entries, list) or not entries:
        raise ValueError("Spec requires a nonempty sheets list")
    seen = set()
    for entry in entries:
        name = entry.get("name")
        if name not in sheet_paths:
            raise ValueError(f"Unknown sheet: {name}")
        if name in seen:
            raise ValueError(f"Duplicate sheet in spec: {name}")
        seen.add(name)
        if not isinstance(entry.get("notes", {}), dict):
            raise ValueError("notes must map cell addresses to text")
        for address, content in entry.get("notes", {}).items():
            cell_position(address)
            if not isinstance(content, str) or not content or len(content) > 32767:
                raise ValueError(f"Invalid note text at {name}!{address}")
            if re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", content):
                raise ValueError(f"Invalid XML character in note at {name}!{address}")

    content_types = parse("[Content_Types].xml")
    types_changed = False
    notes_written = 0
    for entry in entries:
        notes = entry.get("notes", {})
        if not notes:
            continue
        sheet_part = sheet_paths[entry["name"]]
        sheet = parse(sheet_part)
        if sheet.documentElement.namespaceURI != S:
            raise ValueError("Only SpreadsheetML transitional worksheets are supported")
        rel_part = posixpath.join(posixpath.dirname(sheet_part), "_rels", posixpath.basename(sheet_part) + ".rels")
        rels = parse(rel_part) if (root / rel_part).exists() else minidom.parseString(f'<Relationships xmlns="{P}"/>')
        relations = elements(rels, P, "Relationship")
        if any("threadedComment" in r.getAttribute("Type") for r in relations):
            raise ValueError("Target sheet has threaded comments; preserve them with a supported editor")

        def relation_of(kind):
            matches = [r for r in relations if r.getAttribute("Type") == R + "/" + kind]
            if len(matches) > 1:
                raise ValueError(f"Multiple {kind} relationships on target sheet")
            if matches and matches[0].getAttribute("TargetMode") == "External":
                raise ValueError(f"External {kind} relationship is unsupported")
            return matches[0] if matches else None

        def add_relation(kind, target):
            used = {r.getAttribute("Id") for r in elements(rels, P, "Relationship")}
            n = 1
            while f"rId{n}" in used:
                n += 1
            return node(rels, rels.documentElement, P, "Relationship", {
                "Id": f"rId{n}", "Type": R + "/" + kind,
                "Target": posixpath.relpath(target, posixpath.dirname(sheet_part))})

        comment_rel = relation_of("comments")
        comment_part = part_target(sheet_part, comment_rel.getAttribute("Target")) if comment_rel else unique_part("xl/comments{}.xml")
        comments = parse(comment_part) if comment_rel else minidom.parseString(f'<comments xmlns="{S}"><authors/><commentList/></comments>')
        authors = elements(comments, S, "authors")[0]
        comment_list = elements(comments, S, "commentList")[0]
        existing = {c.getAttribute("ref"): c for c in elements(comment_list, S, "comment")}
        changes = {}
        for address, content in notes.items():
            old = existing.get(address)
            if old is not None:
                old_text = "".join(text_content(t) for t in elements(old, S, "t"))
                if old_text == content:
                    continue
                if not replace:
                    raise ValueError(f"Existing note differs at {entry['name']}!{address}; use --replace explicitly")
            changes[address] = content
        if not changes:
            continue
        if not comment_rel:
            add_relation("comments", comment_part)
        overrides = elements(content_types, C, "Override")
        if not any(p.getAttribute("PartName") == "/" + comment_part for p in overrides):
            node(content_types, content_types.documentElement, C, "Override", {
                "PartName": "/" + comment_part,
                "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"})
            types_changed = True
        author_names = [text_content(a) for a in elements(authors, S, "author")]
        if author not in author_names:
            node(comments, authors, S, "author", text=author)
            author_names.append(author)

        drawings = elements(sheet, S, "legacyDrawing")
        if len(drawings) > 1:
            raise ValueError("Multiple legacy drawings on target sheet")
        if drawings:
            drawing_id = drawings[0].getAttributeNS(R, "id")
            drawing_rel = next((r for r in relations if r.getAttribute("Id") == drawing_id), None)
            if drawing_rel is None or drawing_rel.getAttribute("Type") != R + "/vmlDrawing" or drawing_rel.getAttribute("TargetMode") == "External":
                raise ValueError("Invalid legacy drawing relationship")
            drawing_part = part_target(sheet_part, drawing_rel.getAttribute("Target"))
            drawing = parse(drawing_part)
        else:
            drawing_part = unique_part("xl/drawings/commentsDrawing{}.vml")
            drawing = minidom.parseString(f'<xml xmlns:v="{V}" xmlns:o="{O}" xmlns:x="{X}"/>')
            drawing_rel = add_relation("vmlDrawing", drawing_part)
            # Use an explicit prefix locally; do not alter existing namespace declarations.
            legacy = sheet.createElementNS(S, "legacyDrawing")
            legacy.setAttribute("xmlns", S)
            legacy.setAttribute("xmlns:r", R)
            legacy.setAttributeNS(R, "r:id", drawing_rel.getAttribute("Id"))
            after = next((e for e in sheet.documentElement.childNodes
                          if e.nodeType == e.ELEMENT_NODE and WORKSHEET_ORDER.get(e.localName, -1) > 30), None)
            if after is not None:
                sheet.documentElement.insertBefore(legacy, after)
            else:
                sheet.documentElement.appendChild(legacy)
        if not any(t.getAttribute("Extension") == "vml" for t in elements(content_types, C, "Default")):
            node(content_types, content_types.documentElement, C, "Default", {
                "Extension": "vml", "ContentType": "application/vnd.openxmlformats-officedocument.vmlDrawing"})
            types_changed = True
        drawing.documentElement.setAttribute("xmlns:v", V)
        drawing.documentElement.setAttribute("xmlns:o", O)
        drawing.documentElement.setAttribute("xmlns:x", X)
        if not any(t.getAttribute("id") == "_x0000_t202" for t in elements(drawing, V, "shapetype")):
            st = node(drawing, drawing.documentElement, V, "v:shapetype", {
                "id": "_x0000_t202", "coordsize": "21600,21600", "o:spt": "202", "path": "m,l,21600r21600,l21600,xe"})
            node(drawing, st, V, "v:stroke", {"joinstyle": "miter"})
            node(drawing, st, V, "v:path", {"gradientshapeok": "t", "o:connecttype": "rect"})
        shapes = elements(drawing, V, "shape")
        shape_number = max([1024] + [int(m[1]) for s in shapes if (m := re.fullmatch(r"_x0000_s(\d+)", s.getAttribute("id")))])
        positions = set()
        for data in elements(drawing, X, "ClientData"):
            rows, cols = elements(data, X, "Row"), elements(data, X, "Column")
            if data.getAttribute("ObjectType") == "Note" and rows and cols:
                positions.add((int(text_content(rows[0])), int(text_content(cols[0]))))
        for address, content in changes.items():
            old = existing.get(address)
            if old is not None:
                comment_list.removeChild(old)
            comment = node(comments, comment_list, S, "comment", {"ref": address, "authorId": author_names.index(author)})
            tx = node(comments, comment, S, "text")
            run = node(comments, tx, S, "r")
            props = node(comments, run, S, "rPr")
            node(comments, props, S, "rFont", {"val": "楷体"})
            node(comments, props, S, "sz", {"val": "11"})
            node(comments, run, S, "t", {"xml:space": "preserve"}, content)
            row, col = cell_position(address)
            if (row, col) not in positions:
                lines = sum(max(1, (len(s) + 16) // 17) for s in content.split("\n"))
                height = max(105, 18 * (lines + 2))
                span = max(7, (height + 11) // 12)
                shape_number += 1
                shape = node(drawing, drawing.documentElement, V, "v:shape", {
                    "id": f"_x0000_s{shape_number}", "type": "#_x0000_t202",
                    "style": f"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:240pt;height:{height}pt;z-index:1;visibility:hidden",
                    "fillcolor": "#ffffe1", "o:insetmode": "auto"})
                node(drawing, shape, V, "v:fill", {"color2": "#ffffe1"})
                node(drawing, shape, V, "v:shadow", {"on": "t", "color": "black", "obscured": "t"})
                node(drawing, shape, V, "v:path", {"o:connecttype": "none"})
                textbox = node(drawing, shape, V, "v:textbox", {"style": "mso-direction-alt:auto"})
                node(drawing, textbox, None, "div", {"style": "text-align:left"})
                client = node(drawing, shape, X, "x:ClientData", {"ObjectType": "Note"})
                node(drawing, client, X, "x:MoveWithCells")
                node(drawing, client, X, "x:SizeWithCells")
                left, top = min(col + 1, 16379), min(row, 1048575 - span)
                node(drawing, client, X, "x:Anchor", text=f"{left}, 15, {top}, 2, {left+4}, 15, {top+span}, 2")
                node(drawing, client, X, "x:AutoFill", text="False")
                node(drawing, client, X, "x:Row", text=str(row))
                node(drawing, client, X, "x:Column", text=str(col))
            notes_written += 1
        store(comment_part, comments)
        store(drawing_part, drawing)
        store(rel_part, rels)
        store(sheet_part, sheet)
    if types_changed:
        store("[Content_Types].xml", content_types)
    # Fail before writing if any staged part would escape via a symlink.
    for part in staged:
        if not (root / part).resolve().is_relative_to(root):
            raise ValueError(f"Part escapes workbook directory: {part}")
    for part, payload in staged.items():
        path = root / part
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(payload)
    return {"notes_written": notes_written, "files_changed": len(staged)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    parser.add_argument("--spec", required=True, type=Path)
    parser.add_argument("--replace", action="store_true", help="Explicitly replace different existing notes at specified cells")
    args = parser.parse_args()
    try:
        spec = json.loads(args.spec.read_text(encoding="utf-8-sig"))
        result = add_notes(args.directory, spec, args.replace)
        print(json.dumps(result))
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
