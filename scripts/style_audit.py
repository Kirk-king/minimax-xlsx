#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""Read-only OOXML style audit for XLSX/XLSM or an unpacked package.

--spec JSON checks typed formats, black centered headers, vertical centering,
typed detail rows, layer palettes and layout, traditional notes, and role-based titles. Every
worksheet must be listed. No field types are inferred from values/style slots.
Use --strict-delivery with --spec for a new or restyled workbook. This includes
static column width checks. Verify recalculated displays with xlsx_fit_widths.py.
Without --spec, structural/font-role checks remain available. Exit codes:
0 passed; 1 violation/load/spec error; 2 --spec requires review. Conditional
formatting and unresolved table styling require rendered appearance review.
Notes are optional. Repeated explanations or notes on every populated record
in a detail column request review; the audit never adds or removes notes.
"""
import argparse
import colorsys
import json
import math
from pathlib import Path
import posixpath
import re
import sys
from urllib.parse import unquote, urlsplit
import xml.etree.ElementTree as ET
import zipfile

if __package__:
    from . import column_widths
elif __name__ == "__main__" or str(Path(__file__).resolve().parent) in sys.path:
    import column_widths
else:
    # Existing generators also import this script by path, outside a package.
    import importlib.util
    _source = importlib.util.spec_from_file_location("column_widths", Path(__file__).with_name("column_widths.py"))
    column_widths = importlib.util.module_from_spec(_source)
    _source.loader.exec_module(column_widths)

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NSP = "{" + NS + "}"
OREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
R = "{" + OREL + "}"
DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
BUILTIN_FORMATS = {0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
                   9: "0%", 10: "0.00%", 14: "mm-dd-yy", 22: "m/d/yy h:mm", 49: "@"}
TYPE_FORMATS = {"number": "#,##0.00", "percent": "0.00%", "integer": "#,##0",
                "year": "0", "index": "0", "date": "yyyy-mm-dd",
                "datetime": "yyyy-mm-dd hh:mm:ss", "text": "@"}


def _truth(value):
    return str(value).lower() in ("1", "true")


def _cell_position(ref):
    match = re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]*)", ref or "")
    if not match:
        raise ValueError(f"Invalid cell reference: {ref!r}")
    col = 0
    for letter in match[1]:
        col = col * 26 + ord(letter) - 64
    row = int(match[2])
    if col > 16384 or row > 1048576:
        raise ValueError(f"Cell reference exceeds Excel limits: {ref}")
    return col, row


def _col_name(number):
    name = ""
    while number:
        number, digit = divmod(number - 1, 26)
        name = chr(65 + digit) + name
    return name


def _range(value):
    if not isinstance(value, str):
        raise ValueError("Ranges must be A1-style strings")
    ends = value.split(":")
    if len(ends) not in (1, 2):
        raise ValueError(f"Invalid range: {value}")
    first, last = _cell_position(ends[0]), _cell_position(ends[-1])
    if first[0] > last[0] or first[1] > last[1]:
        raise ValueError(f"Reversed range: {value}")
    return first[0], first[1], last[0], last[1]


def _within(ref, bounds):
    col, row = _cell_position(ref)
    return bounds[0] <= col <= bounds[2] and bounds[1] <= row <= bounds[3]


def _refs(bounds):
    for row in range(bounds[1], bounds[3] + 1):
        for col in range(bounds[0], bounds[2] + 1):
            yield f"{_col_name(col)}{row}"


class Package:
    """Read named parts only; never extract or instantiate a workbook importer."""
    def __init__(self, target):
        self.path = Path(target)
        self.archive = None if self.path.is_dir() else zipfile.ZipFile(self.path)
        if self.archive:
            names = self.archive.namelist()
            if len(names) != len(set(names)):
                self.archive.close()
                raise ValueError("Duplicate ZIP part names")
        self.root = self.path.resolve() if not self.archive else None

    def close(self):
        if self.archive:
            self.archive.close()

    def read(self, part):
        if self.archive:
            return self.archive.read(part)
        path = (self.root / part).resolve()
        if not path.is_relative_to(self.root):
            raise ValueError(f"Part escapes package directory: {part}")
        return path.read_bytes()

    def exists(self, part):
        return part in self.archive.namelist() if self.archive else (self.root / part).is_file()

    def xml(self, part):
        return ET.fromstring(self.read(part))

    def relationships(self, part):
        relpart = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels") if part else "_rels/.rels"
        if not self.exists(relpart):
            return {}
        result = {}
        for rel in self.xml(relpart):
            rid = rel.get("Id")
            if not rid or rid in result:
                raise ValueError(f"Missing/duplicate relationship ID in {relpart}")
            result[rid] = dict(rel.attrib)
        return result

    def resolve(self, source, relationship):
        if relationship.get("TargetMode", "").lower() == "external":
            raise ValueError(f"Required part is external: {source}")
        target = unquote(relationship.get("Target", ""))
        parsed = urlsplit(target)
        if not target or "\\" in target or parsed.scheme or parsed.netloc or parsed.query or parsed.fragment:
            raise ValueError(f"Invalid relationship target: {target!r}")
        dest = posixpath.normpath(target.lstrip("/") if target.startswith("/") else posixpath.join(posixpath.dirname(source), target))
        if dest in (".", "..") or dest.startswith("../") or not self.exists(dest):
            raise ValueError(f"Missing or escaping relationship target: {source} -> {target}")
        return dest

    def workbook(self):
        office = [r for r in self.relationships("").values() if r.get("Type", "").endswith("/officeDocument")]
        if len(office) > 1:
            raise ValueError("Multiple officeDocument relationships")
        part = self.resolve("", office[0]) if office else "xl/workbook.xml"
        rels, sheets = self.relationships(part), []
        for sheet in self.xml(part).findall(f"{NSP}sheets/{NSP}sheet"):
            rel = rels.get(sheet.get(R + "id"))
            if not rel or not rel.get("Type", "").endswith("/worksheet"):
                raise ValueError(f"Missing/unsupported worksheet relationship for {sheet.get('name')!r}")
            sheets.append((sheet.get("name"), self.resolve(part, rel)))
        if not sheets or len({s[0] for s in sheets}) != len(sheets):
            raise ValueError("Workbook must contain uniquely named worksheets")
        return part, rels, sheets


def _part_by_type(package, workbook, rels, suffix, fallback=None):
    matches = [r for r in rels.values() if r.get("Type", "").endswith("/" + suffix)]
    if len(matches) > 1:
        raise ValueError(f"Multiple {suffix} relationships")
    if matches:
        return package.resolve(workbook, matches[0])
    return fallback if fallback and package.exists(fallback) else None


class Styles:
    def __init__(self, root, theme=None):
        self.root = root
        self.fonts = list(root.find(NSP + "fonts")) if root.find(NSP + "fonts") is not None else []
        self.fills = list(root.find(NSP + "fills")) if root.find(NSP + "fills") is not None else []
        self.borders = root.findall(f"{NSP}borders/{NSP}border")
        self.xfs = list(root.find(NSP + "cellXfs")) if root.find(NSP + "cellXfs") is not None else []
        self.bases = list(root.find(NSP + "cellStyleXfs")) if root.find(NSP + "cellStyleXfs") is not None else []
        self.formats = dict(BUILTIN_FORMATS)
        for fmt in root.findall(f"{NSP}numFmts/{NSP}numFmt"):
            self.formats[int(fmt.get("numFmtId"))] = fmt.get("formatCode", "")
        self.theme = {0: "FFFFFF", 1: "000000"}
        if theme is not None:
            scheme = theme.find(f"{DRAWING}themeElements/{DRAWING}clrScheme")
            names = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"]
            if scheme is not None:
                self.theme = {}
                for idx, name in enumerate(names):
                    item = scheme.find(DRAWING + name)
                    if item is not None and len(item):
                        self.theme[idx] = item[0].get("lastClr") or item[0].get("val")
        self.indexed = {0: "000000", 1: "FFFFFF", 8: "000000", 9: "FFFFFF", 64: "000000", 65: "FFFFFF"}
        indexed = root.find(f"{NSP}colors/{NSP}indexedColors")
        if indexed is not None:
            self.indexed = {i: c.get("rgb", "")[-6:] for i, c in enumerate(indexed)}

    def color(self, elem, default=None):
        if elem is None:
            return default
        rgb = elem.get("rgb")
        if not rgb and elem.get("theme") is not None:
            rgb = self.theme.get(int(elem.get("theme")))
        if not rgb and elem.get("indexed") is not None:
            rgb = self.indexed.get(int(elem.get("indexed")))
        if not rgb and _truth(elem.get("auto")):
            rgb = default
        if not rgb or not re.fullmatch(r"(?:[0-9A-Fa-f]{2})?[0-9A-Fa-f]{6}", rgb):
            return None
        rgb = rgb[-6:].upper()
        tint = float(elem.get("tint", "0"))
        if tint:
            red, green, blue = (int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
            hue, lightness, saturation = colorsys.rgb_to_hls(red, green, blue)
            lightness = lightness * (1 + tint) if tint < 0 else lightness * (1 - tint) + tint
            rgb = "".join(f"{round(max(0, min(1, c)) * 255):02X}" for c in colorsys.hls_to_rgb(hue, lightness, saturation))
        return rgb

    def effective(self, index):
        if index < 0 or index >= len(self.xfs):
            raise ValueError(f"Style index out of range: {index}")
        xf = self.xfs[index]
        base_id = int(xf.get("xfId", "0"))
        base = self.bases[base_id] if 0 <= base_id < len(self.bases) else ET.Element("xf")
        result = {}
        for attr, apply in (("fontId", "applyFont"), ("fillId", "applyFill"), ("numFmtId", "applyNumberFormat"), ("borderId", "applyBorder")):
            result[attr] = int(base.get(attr, "0") if xf.get(apply) in ("0", "false") else xf.get(attr, base.get(attr, "0")))
        alignment = base.find(NSP + "alignment")
        if xf.find(NSP + "alignment") is not None and xf.get("applyAlignment") not in ("0", "false"):
            alignment = xf.find(NSP + "alignment")
        result["alignment"] = dict(alignment.attrib) if alignment is not None else {}
        protection = base.find(NSP + "protection")
        if xf.find(NSP + "protection") is not None and xf.get("applyProtection") not in ("0", "false"):
            protection = xf.find(NSP + "protection")
        result["locked"] = protection is None or _truth(protection.get("locked", "1"))
        if not 0 <= result["fontId"] < len(self.fonts) or not 0 <= result["fillId"] < len(self.fills):
            raise ValueError(f"Style {index} references an invalid font or fill")
        font = self.fonts[result["fontId"]]
        name, size, bold = (font.find(NSP + key) for key in ("name", "sz", "b"))
        result["font_name"] = name.get("val") if name is not None else None
        result["font_size"] = float(size.get("val")) if size is not None else None
        result["font_bold"] = bold is not None and _truth(bold.get("val", "1"))
        result["font_color"] = self.color(font.find(NSP + "color"), "000000")
        result["format"] = self.formats.get(result["numFmtId"], f"unknown:{result['numFmtId']}")
        pattern = self.fills[result["fillId"]].find(NSP + "patternFill")
        result["fill"] = "none" if pattern is not None and pattern.get("patternType", "none") == "none" else None
        if pattern is not None and pattern.get("patternType") == "solid":
            result["fill"] = self.color(pattern.find(NSP + "fgColor"))
        border = self.borders[result["borderId"]] if 0 <= result["borderId"] < len(self.borders) else None
        edges = [border.find(NSP + side) for side in ("left", "right", "top", "bottom")] if border is not None else []
        result["fine_box"] = bool(edges) and all(
            edge is not None and edge.get("style") == "thin" and self.color(edge.find(NSP + "color")) == "E6E8E9"
            for edge in edges)
        result["has_edge"] = any(edge is not None and edge.get("style") not in (None, "none") for edge in edges)
        for side in ("top", "bottom"):
            edge = border.find(NSP + side) if border is not None else None
            result[side] = (edge.get("style"), self.color(edge.find(NSP + "color"))) if edge is not None else None
        return result


# Frame coordinates are relative to the real body, including header-only sheets.
BODY_START = (4, 5)
LEFT_WHITE, TOP_WHITE, RIGHT_WHITE, BOTTOM_WHITE = 1, 1, 2, 10


def _frame_bounds(body):
    left, top, right, bottom = body
    return left - LEFT_WHITE, top - TOP_WHITE, right + RIGHT_WHITE, bottom + BOTTOM_WHITE


# Tab, field/total fill and rule. Structure and role never select the palette.
PALETTES = {
    layer: (tab, fill, rule)
    for layers, tab, fill, rule in (
        (("目录",), None, "FFFFFF", "A6A6A6"),
        (("主表", "分表"), "526E63", "EEF2EF", "526E63"),
        (("填报", "参数"), "456EA4", "EDF2F7", "456EA4"),
        (("测算", "校验"), "938155", "F5F2E9", "938155"),
        (("附表", "口径"), "999999", "F0EFEC", "B8B4AD"),
    ) for layer in layers
}
TAB_COLORS = {layer: colors[0] for layer, colors in PALETTES.items()}
PAGE_CENTER_LAYERS = {"目录", "主表", "分表"}
PAGE_WIDTH_LIMIT = 1200
# Font size and row height in points. Side headings share their body's row.
TITLE_METRICS = {"page": (15, 24), "table": (12, 19), "group": (11, 16),
                 "field_group": (11, 18), "side": (11, None)}


def _body_pixels(root, body):
    """Estimate visible width at 96 dpi using 7 px per digit for the default template."""
    fmt = root.find(NSP + "sheetFormatPr")
    default = float(fmt.get("defaultColWidth", "9.14")) if fmt is not None else 9.14
    width = 0
    for col in root.findall(f"{NSP}cols/{NSP}col"):
        start = max(body[0], int(col.get("min")))
        end = min(body[2], int(col.get("max")))
        if start <= end and not _truth(col.get("hidden")):
            width += (end - start + 1) * int(float(col.get("width", default)) * 7 + 0.5)
    return width


def _title_alignment(root, sheet, role):
    if role == "field_group":
        return "center"
    if (role == "page" and sheet["layer"] in PAGE_CENTER_LAYERS
            and _body_pixels(root, sheet["body"]) <= PAGE_WIDTH_LIMIT):
        return "center"
    return "left"


def _intersects(a, b):
    return a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]


def _segmented_title(text):
    """Flag joined captions without splitting dates, units or ordinary English words."""
    text = text.strip()
    # A numeric interval belongs to the subject. Unit ratios such as 元/件 and
    # compact Latin terms such as P/L also have a meaningful internal slash.
    text = re.sub(r"(\d[年月日季度]?) *[-–—/／:] *(?=\d)", r"\1", text)
    unit = r"(?:元|[A-Z]{3}|件|单|票|箱|吨|天|月|年|人|小时|平米|平方米|千克|公斤|kg|m²|m³)"
    text = re.sub(unit + r"[/／]" + unit, "单位", text)
    return bool(re.search(
        r"\S\s*(?:[·•‧|｜丨—–\\:：;；]|\s[-/／]|[-/／]\s|[-_]{2,})\s*\S"
        r"|\S(?:\s{2,}|[\r\n\t\u3000])\S"
        r"|[\u3400-\u9fff][ /／_-][\u3400-\u9fff]"
        r"|[（(【\[]\s*(?:模拟数据|示例数据|测试数据|仅供参考)\s*[）)】\]]", text))


def _title_spec(sheet):
    """Validate declared spans independently of the styles being audited."""
    name, body = sheet["name"], sheet["body"]
    titles = sheet.get("titles", [])
    if not isinstance(titles, list) or (titles and ("layer" not in sheet or sheet["title_ranges"])):
        raise ValueError(f"{name}: titles requires an array, layer and no legacy title_ranges")
    blocks = sheet["header_ranges"] + sheet["data_ranges"]
    if "bounds" in sheet:
        blocks.append(sheet["bounds"])
    occupied = blocks + sheet["key_total_ranges"]
    # Adjacent header declarations can describe parts of the same table.
    runs_by_row = {}
    for x, y, z, _ in sorted(blocks):
        runs = runs_by_row.setdefault(y, [])
        if runs and x <= runs[-1][1] + 1:
            runs[-1][1] = max(z, runs[-1][1])
        else:
            runs.append([x, z])
    seen = []
    page = False
    for item in titles:
        if not isinstance(item, dict) or set(item) != {"range", "role", "align"}:
            raise ValueError(f"{name}: each title needs range, role and align")
        role, align = item["role"], item["align"]
        span = _range(item["range"])
        a, b, c, d = span
        if role not in TITLE_METRICS or align not in ("left", "center") or b != d:
            raise ValueError(f"{name}: invalid title role, alignment or single-row range")
        if any(_intersects(span, other) for other in occupied):
            raise ValueError(f"{name}: title overlaps another title, field, data or total at {item['range']}")
        if role == "side":
            if not any(x <= a <= c <= z and y <= b <= w for x, y, z, w in sheet["side_ranges"]):
                raise ValueError(f"{name}: side heading must be inside a side range")
        elif sheet["kind"] == "detail" or not (body[0] <= a <= c <= body[2] and body[1] <= b <= body[3]):
            raise ValueError(f"{name}: only report bodies allow internal titles")
        if role == "page":
            if page or (a, b) != body[:2] or sheet["layer"] == "附表":
                raise ValueError(f"{name}: allow one page title at D5, omit on source sheets")
            if align == "center" and c != body[2]:
                raise ValueError(f"{name}: center a page title over the whole body only")
            page = True
        elif role in ("table", "group", "field_group"):
            below = [box for box in blocks if box[1] > b and box[0] <= c and box[2] >= a]
            if below:
                row = min(box[1] for box in below)
                if not any(x <= a <= c <= z and (role == "field_group" or a == x) for x, z in runs_by_row[row]):
                    raise ValueError(f"{name}: title outside its block at {item['range']}")
            elif blocks:
                raise ValueError(f"{name}: title has no corresponding fields or data at {item['range']}")
            if role == "table" and any(r == "table" and bounds[1] == b and
                                       (bounds[2] + 1 == a or c + 1 == bounds[0])
                                       for bounds, r, _ in seen):
                raise ValueError(f"{name}: independent table names need a spacer")
        occupied.append(span)
        seen.append((span, role, align))
    sheet["titles"] = seen


def _layout_spec(sheet):
    """Keep old column/type specs valid. New specs opt into full checks with layer."""
    name = sheet["name"]
    if "layer" in sheet and sheet["layer"] not in TAB_COLORS:
        raise ValueError(f"{name}: unknown layer")
    detail = sheet["kind"] == "detail"
    if detail and ("body_range" in sheet or "data_ranges" in sheet):
        raise ValueError(f"{name}: detail body and data follow table_range")
    body = sheet.get("bounds") if detail else _range(sheet["body_range"]) if "body_range" in sheet else None
    sheet["body"] = body
    standard = "layer" in sheet
    if standard:
        if not body or body[:2] != BODY_START:
            raise ValueError(f"{name}: standard body must start at D5")
        _, _, last_col, last_row = _frame_bounds(body)
        if last_col > 16384 or last_row > 1048576:
            raise ValueError(f"{name}: reserve two columns right and ten rows below the body")
    for key in ("navigation_ranges", "side_ranges", "data_ranges", "input_ranges"):
        vals = sheet.get(key, [])
        if not isinstance(vals, list) or (vals and not body):
            raise ValueError(f"{name}: {key} needs an array and defined body")
        sheet[key] = [_range(r) for r in vals]
    first_nav = BODY_START[0] if standard else 3
    for a, b, c, d in sheet["navigation_ranges"]:
        if b != 3 or d != 3 or a < first_nav or body[1] < 5:
            raise ValueError(f"{name}: navigation belongs in row 3 from {_col_name(first_nav)}3")
    for a, b, c, d in sheet["side_ranges"]:
        if a <= body[2] + (RIGHT_WHITE if standard else 1) or b < 5:
            raise ValueError(f"{name}: side content needs a clear right margin")
    if "layer" not in sheet:
        if sheet["input_ranges"]:
            raise ValueError(f"{name}: input_ranges requires layer")
        return
    boxes = sheet["data_ranges"]
    table = sheet.get("bounds")
    if table and table[1] < table[3]:
        box = (table[0], table[1] + 1, table[2], table[3])
        if box not in boxes:
            boxes.append(box)
    for a, b, c, d in boxes + sheet["header_ranges"] + sheet["title_ranges"] + sheet["key_total_ranges"] + ([table] if table else []):
        if a < body[0] or b < body[1] or c > body[2] or d > body[3]:
            raise ValueError(f"{name}: declared block outside body")
    for a, b, c, d in sheet["input_ranges"]:
        if not any(x <= a <= c <= z and y <= b <= d <= w for x, y, z, w in boxes):
            raise ValueError(f"{name}: input_ranges must be inside ordinary data blocks")
    for key in ("input_ranges", "header_ranges"):
        for i, span in enumerate(sheet[key]):
            if any(_intersects(span, other) for other in sheet[key][:i]):
                raise ValueError(f"{name}: overlapping {key}")
    occupied = boxes + sheet["header_ranges"] + ([table] if table else [])
    for total in sheet["key_total_ranges"]:
        if any(_intersects(total, other) for other in occupied):
            raise ValueError(f"{name}: totals must be separate from data, fields and other totals")
        occupied.append(total)
    for i, (a, b, c, d) in enumerate(boxes):
        for x, y, z, w in boxes[:i]:
            if a <= z + 1 and x <= c + 1 and b <= w and y <= d:
                raise ValueError(f"{name}: adjacent horizontal tables need an empty column")


def _validate_spec(spec):
    if not isinstance(spec, dict) or set(spec) != {"sheets"} or not isinstance(spec["sheets"], list) or not spec["sheets"]:
        raise ValueError("Spec must contain a nonempty sheets array")
    by_name = {}
    for item in spec["sheets"]:
        if not isinstance(item, dict) or set(item) - {"name", "kind", "table_range", "columns", "header_ranges", "title_ranges", "notes", "cell_types", "role", "key_total_ranges", "layer", "body_range",
                "navigation_ranges", "side_ranges", "data_ranges", "titles", "input_ranges",
                "width_roles", "width_groups", "width_padding", "header_prompts", "required_prompts",
                "side_definitions", "required_definitions"}:
            raise ValueError("Unknown or malformed sheet spec fields")
        name = item.get("name")
        if not isinstance(name, str) or not name or name in by_name:
            raise ValueError("Spec sheet names must be nonempty and unique")
        if item.get("kind") not in ("detail", "report"):
            raise ValueError(f"{name}: kind must be detail or report")
        normalized = dict(item)
        role = item.get("role", "detail" if item["kind"] == "detail" else "model")
        valid_roles = ("detail",) if item["kind"] == "detail" else ("model", "summary", "check")
        if role not in valid_roles:
            raise ValueError(f"{name}: invalid worksheet role: {role!r}")
        normalized["role"] = role
        totals = item.get("key_total_ranges", [])
        if not isinstance(totals, list) or (totals and (item["kind"] != "report" or
                                                       ("layer" not in item and role != "summary"))):
            raise ValueError(f"{name}: key_total_ranges requires a layered report or legacy summary")
        normalized["key_total_ranges"] = [_range(value) for value in totals]
        if "layer" in item and any(b != d for _, b, _, d in normalized["key_total_ranges"]):
            raise ValueError(f"{name}: declare each total as one row")
        if any((b[2]-b[0]+1)*(b[3]-b[1]+1) > 100000 for b in normalized["key_total_ranges"]):
            raise ValueError(f"{name}: key total range exceeds 100000 cells")
        if item["kind"] == "detail" and ("table_range" not in item or "columns" not in item):
            raise ValueError(f"{name}: detail requires table_range and columns")
        if ("table_range" in item) != ("columns" in item):
            raise ValueError(f"{name}: table_range and columns must be supplied together")
        if "table_range" in item:
            bounds = _range(item["table_range"])
            columns = item["columns"]
            expected = {_col_name(i) for i in range(bounds[0], bounds[2] + 1)}
            if not isinstance(columns, dict) or set(columns) != expected:
                raise ValueError(f"{name}: columns must cover every table column exactly")
            for col, desc in columns.items():
                if not isinstance(desc, dict) or set(desc) - {"type", "header"} or desc.get("type") not in TYPE_FORMATS:
                    raise ValueError(f"{name}!{col}: unknown field type or descriptor")
                if not isinstance(desc.get("header"), str) or not desc["header"]:
                    raise ValueError(f"{name}!{col}: a nonempty header is required")
            normalized["bounds"] = bounds
        for field in ("header_ranges", "title_ranges"):
            ranges = item.get(field, [])
            if not isinstance(ranges, list):
                raise ValueError(f"{name}: {field} must be an array")
            normalized[field] = [_range(value) for value in ranges]
            for bounds in normalized[field]:
                if field == "title_ranges" and bounds[1] != bounds[3]:
                    raise ValueError(f"{name}: cross-column titles must occupy one row")
                if (bounds[2] - bounds[0] + 1) * (bounds[3] - bounds[1] + 1) > 100000:
                    raise ValueError(f"{name}: header/title range exceeds 100000 cells")
        if item["kind"] == "detail" and (item.get("title_ranges") or item.get("header_ranges")):
            raise ValueError(f"{name}: detail headers are defined only by table_range/columns")
        normalized["inputs_declared"] = "input_ranges" in item
        _layout_spec(normalized)
        column_widths.validate_options(normalized, _col_name)
        _title_spec(normalized)
        cell_types = item.get("cell_types", {})
        if not isinstance(cell_types, dict):
            raise ValueError(f"{name}: cell_types must map cells to types")
        for ref, field_type in cell_types.items():
            col, row = _cell_position(ref)
            if item["kind"] == "detail" and not any(_within(ref, b) for b in normalized["side_ranges"]):
                raise ValueError(f"{name}!{ref}: detail cell_types must be in the right-side area")
            if not isinstance(field_type, str) or field_type not in TYPE_FORMATS:
                raise ValueError(f"{name}!{ref}: unknown cell type")
            if "bounds" in normalized and _within(ref, normalized["bounds"]) and row > normalized["bounds"][1]:
                if field_type != item["columns"][_col_name(col)]["type"]:
                    raise ValueError(f"{name}!{ref}: cell_types conflicts with column type")
        normalized["cell_types"] = cell_types
        notes = item.get("notes", {})
        if not isinstance(notes, dict):
            raise ValueError(f"{name}: notes must map cell references to complete text")
        for ref, value in notes.items():
            _cell_position(ref)
            if not isinstance(value, str) or not value:
                raise ValueError(f"{name}!{ref}: note text must be a nonempty string")
            if item["kind"] == "detail" and not _within(ref, normalized["bounds"]):
                raise ValueError(f"{name}!{ref}: detail notes must be inside table_range")
        normalized["notes"] = notes
        _validate_prompts(normalized)
        by_name[name] = normalized
    if any("layer" in item for item in by_name.values()) and not all("layer" in item for item in by_name.values()):
        raise ValueError("Declare layer for every sheet in a standard layout")
    model = any(item.get("layer") in ("测算", "填报", "参数") for item in by_name.values())
    for item in by_name.values():
        item.setdefault("width_padding", 3 if model else 2)
    return by_name


def _cell_text(cell, shared):
    if cell is None:
        return ""
    kind = cell.get("t", "n")
    if kind == "inlineStr":
        return "".join(t.text or "" for t in cell.findall(f"{NSP}is//{NSP}t"))
    value = cell.findtext(NSP + "v", "")
    if kind == "s":
        index = int(value)
        if index < 0 or index >= len(shared):
            raise ValueError(f"Invalid shared string index: {index}")
        return shared[index]
    return value


def _prompt_text(value, limit, location):
    if (not isinstance(value, str) or not value.strip() or value != value.strip()
            or re.search(r"[\x00-\x09\x0b-\x1f\ufffe\uffff]", value)
            or len(value.encode("utf-16-le")) // 2 > limit):
        raise ValueError(f"{location}: expected nonempty text up to {limit} UTF-16 units")
    return value


def _field_headers(sheet):
    spans = list(sheet["header_ranges"])
    if "bounds" in sheet:
        a, b, c, _ = sheet["bounds"]
        spans.append((a, b, c, b))
    return spans


def _validate_prompts(sheet):
    name = sheet["name"]
    mapping = sheet.get("header_prompts", {})
    sides = sheet.get("side_definitions", {})
    if not isinstance(mapping, dict) or not isinstance(sides, dict):
        raise ValueError(f"{name}: header_prompts and side_definitions must be objects")
    if mapping.keys() & sides.keys():
        raise ValueError(f"{name}: use only one explanation per header at {sorted(mapping.keys() & sides.keys())}")
    for key, allowed in (("required_prompts", mapping.keys()),
                         ("required_definitions", mapping.keys() | sides.keys())):
        required = sheet.get(key, [])
        if (not isinstance(required, list) or any(not isinstance(r, str) for r in required)
                or len(set(required)) != len(required)):
            raise ValueError(f"{name}: {key} must list distinct header addresses")
        missing = set(required) - allowed
        if missing:
            raise ValueError(f"{name}: missing {key} at {sorted(missing)}")
    spans = _field_headers(sheet)
    for ref in mapping.keys() | sides.keys():
        if not isinstance(ref, str) or not any(_within(ref, span) for span in spans):
            raise ValueError(f"{name}!{ref}: definitions must identify individual field headers")
    for ref, body in mapping.items():
        _prompt_text(body, 255, f"{name}!{ref}")
    titles = {span[:2] for span, role, _ in sheet["titles"] if role == "side"}
    occupied = []
    for ref, entry in sides.items():
        if not isinstance(entry, dict) or set(entry) != {"range", "lines"}:
            raise ValueError(f"{name}!{ref}: side definition needs range and lines")
        block = _range(entry["range"])
        a, b, c, d = block
        lines = entry["lines"]
        if (a != c or d <= b or not isinstance(lines, list) or len(lines) != d-b+1
                or (a, b) not in titles
                or not any(x <= a <= z and y <= b <= d <= w for x, y, z, w in sheet["side_ranges"])
                or any(_intersects(block, other) for other in occupied)
                or any(x == a and b < y <= d for x, y in titles)):
            raise ValueError(f"{name}!{ref}: reserve a distinct single-column side range with a side title "
                             "and one cell per line including the title")
        for line in lines:
            _prompt_text(line, 32767, f"{name}!{ref} side text")
            if "\n" in line:
                raise ValueError(f"{name}!{ref}: put each complete side line in a separate cell")
        occupied.append(block)


def long_prompt(text):
    return column_widths.display_units(text.replace("\n", "")) > 60 or text.count("\n") > 1


def prompt_header(sheet, ref, cells, shared):
    """Read the label for validation only. The input message has no title."""
    name = sheet["name"]
    cell = cells.get(ref)
    if cell is None or cell.find(NSP + "f") is not None or cell.get("t") not in ("s", "inlineStr", "str"):
        raise ValueError(f"{name}!{ref}: expected a literal header, not an empty or calculated cell")
    label = _prompt_text(_cell_text(cell, shared), 32767, f"{name}!{ref} header")
    if "bounds" in sheet and _within(ref, sheet["bounds"]):
        field = sheet["columns"][_col_name(_cell_position(ref)[0])]
        if label != field["header"]:
            raise ValueError(f"{name}!{ref}: prompt header differs from the declared field name")
    return label


def prompt_body_error(label, text):
    """Reject blank lines and labels pasted into the body, without rewriting the definition."""
    if not text or any(not line.strip() for line in text.split("\n")) or text != text.strip():
        return "Remove leading or trailing whitespace and blank lines from the input message"
    # Allow a field name within a calculation. Reject it as a standalone prefix.
    bare = re.sub(r"\s*[（(][^()（）]+[）)]$", "", label)
    for name in {label, bare}:
        if name and re.match(re.escape(name) + r"\s*(?:$|\n|[:：|｜·—]|-\s)", text, re.IGNORECASE):
            return "Start with the definition itself. Do not repeat the field name as a heading"
    return None


X14 = "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}"
XM = "{http://schemas.microsoft.com/office/excel/2006/main}"


def _validation_rules(root, name, require_enabled):
    """Read ordinary and x14 rules without expanding sqref into individual cells."""
    groups = root.findall(NSP + "dataValidations")
    if len(groups) > 1:
        raise ValueError(f"{name}: duplicate dataValidations sections")
    for group in groups + root.findall(".//" + X14 + "dataValidations"):
        extension = group.tag == X14 + "dataValidations"
        rules = group.findall((X14 if extension else NSP) + "dataValidation")
        if "count" in group.attrib and int(group.get("count")) != len(rules):
            raise ValueError(f"{name}: invalid dataValidations count")
        disabled = _truth(group.get("disablePrompts"))
        if disabled and require_enabled:
            raise ValueError(f"{name}: worksheet input messages disabled")
        for rule in rules:
            raw = rule.findtext(XM + "sqref", "") if extension else rule.get("sqref", "")
            ranges = [_range(part.replace("$", "")) for part in raw.split()]
            if not ranges:
                raise ValueError(f"{name}: missing validation range")
            yield rule, raw, ranges, extension, disabled


def misplaced_prompts(root, sheet, *, check_headers=False):
    """Find actual selection messages even if the spec omitted header_prompts."""
    headers = _field_headers(sheet)
    content = sheet["data_ranges"] + sheet["key_total_ranges"] + sheet["input_ranges"]
    for rule, raw, ranges, _, disabled in _validation_rules(root, sheet["name"], False):
        if disabled or not _truth(rule.get("showInputMessage")):
            continue
        if not (rule.get("promptTitle") or rule.get("prompt")):
            continue  # A list or error alert alone does not open an input message.
        for span in ranges:
            a, b, c, d = span
            overlap = next((box for box in content if _intersects(span, box)), None)
            if overlap:
                a, b = max(a, overlap[0]), max(b, overlap[1])
            elif any(x <= a <= c <= z and y <= b <= d <= w for x, y, z, w in headers):
                ref = f"{_col_name(a)}{b}"
                if check_headers and (a != c or b != d or ref not in sheet.get("header_prompts", {})):
                    yield "unexpected_header_prompt", ref, raw
                continue
            yield "non_header_prompt", f"{_col_name(a)}{b}", raw


def prompt_rules(root, sheet):
    """Index only targeted headers. Never expand a validation covering whole columns."""
    name = sheet["name"]
    hits = {ref: [] for ref in sheet["header_prompts"]}
    for link in root.findall(f"{NSP}hyperlinks/{NSP}hyperlink"):
        block = _range(link.get("ref", "").replace("$", ""))
        for ref in hits:
            if _within(ref, block):
                raise ValueError(f"{name}!{ref}: existing hyperlink conflicts with in-place selection")
    for rule, raw, ranges, extension, _ in _validation_rules(root, name, bool(hits)):
        for ref, matches in hits.items():
            if any(_within(ref, bounds) for bounds in ranges):
                if extension or ranges != [_range(ref)]:
                    raise ValueError(f"{name}!{ref}: conflicts with shared or extended validation {raw}")
                matches.append(rule)
                if len(matches) > 1:
                    raise ValueError(f"{name}!{ref}: multiple rules target a single header")
    return {ref: matches[0] if matches else None for ref, matches in hits.items()}


def _audit_prompts(root, sheet, cells, shared, issue, summary, strict):
    if "header_prompts" not in sheet:
        return  # old specifications remain readable
    prompts = sheet["header_prompts"]
    summary["prompt_sheets"] += 1
    summary["prompts_expected"] += len(prompts)
    name = sheet["name"]
    if not prompts:
        return
    try:
        rules = prompt_rules(root, sheet)
    except ValueError as exc:
        issue("prompt_conflict", str(exc), name)
        return
    for ref, body in prompts.items():
        try:
            label = prompt_header(sheet, ref, cells, shared)
        except ValueError as exc:
            issue("prompt_header", str(exc), name, ref)
            continue
        rule = rules[ref]
        if rule is None:
            issue("prompt_missing", "Missing input message on declared header", name, ref)
        elif not _truth(rule.get("showInputMessage")):
            issue("prompt_hidden", "Enable the input message when selecting this header", name, ref)
        else:
            title = rule.get("promptTitle", "")
            actual = rule.get("prompt", "")
            problem = prompt_body_error(label, actual)
            if title:
                issue("prompt_title", "Omit promptTitle. Show only the definition on selection",
                      name, ref, warning=not strict and title == label)
            if problem:
                issue("prompt_body", problem, name, ref)
            if actual != body:
                issue("prompt_mismatch", "Definition differs from the spec", name, ref)
            elif long_prompt(actual):
                issue("prompt_length", "Move the full definition to editable side cells without truncation",
                      name, ref, warning=not strict)
            elif not problem and not title:
                summary["prompts_verified"] += 1


def _audit_side_definitions(root, sheet, cells, effective, shared, issue, summary):
    sides = sheet.get("side_definitions", {})
    if not sides:
        return
    name = sheet["name"]
    summary["side_definitions_expected"] += len(sides)
    links = [_range(link.get("ref", "").replace("$", ""))
             for link in root.findall(f"{NSP}hyperlinks/{NSP}hyperlink")]
    hidden = {int(row.get("r")) for row in root.findall(f"{NSP}sheetData/{NSP}row")
              if _truth(row.get("hidden"))}
    protection = root.find(NSP + "sheetProtection")
    protected = protection is not None and _truth(protection.get("sheet"))
    columns = root.findall(f"{NSP}cols/{NSP}col")
    for ref, entry in sides.items():
        block = _range(entry["range"])
        header = cells.get(ref)
        if (header is None or header.find(NSP + "f") is not None or not _cell_text(header, shared).strip()
                or header.get("t") not in ("inlineStr", "s", "str")):
            issue("side_header", "Identify a nonempty field header for the side definition", name, ref)
            continue
        label = _cell_text(header, shared).strip()
        if entry["lines"][0] not in (label, re.sub(r"\s*[（(][^()（）]+[）)]$", "", label)):
            issue("side_header", "Use the field name, optionally omitting its unit, as the side heading", name, ref)
            continue
        if any(_within(ref, link) or _intersects(block, link) for link in links):
            issue("side_link", "The header and its definition must remain in place", name, ref)
            continue
        col = next((el for el in columns if int(el.get("min")) <= block[0] <= int(el.get("max"))), None)
        width = float(col.get("width", "0")) if col is not None and not _truth(col.get("hidden")) else 0
        valid = True
        for addr, line in zip(_refs(block), entry["lines"]):
            cell, style = cells.get(addr), effective.get(addr, {})
            if (cell is None or cell.get("t") not in ("s", "inlineStr", "str")
                    or cell.find(NSP + "f") is not None or _cell_text(cell, shared) != line):
                issue("side_text", f"Expected the complete literal definition for {ref}", name, addr)
            elif protected and style.get("locked", True):
                issue("side_locked", "Keep side text editable", name, addr)
            elif style.get("font_size") != 11 or style.get("font_name") != "楷体":
                issue("side_font", "Use 11 pt KaiTi for field explanations", name, addr)
            elif (_cell_position(addr)[1] in hidden or not math.isfinite(width)
                  or width < column_widths.display_units(line, 11, style.get("font_bold")) + 2):
                issue("side_visibility", "Unhide and widen this column or split the definition across cells", name, addr)
            else:
                continue
            valid = False
        if valid:
            summary["side_definitions_verified"] += 1


def _has_content(cell, shared):
    return cell is not None and (cell.find(NSP + "f") is not None or _cell_text(cell, shared) != "")


def _header_fill_allowed(fill):
    if fill in ("none", "FFFFFF"):
        return True
    if fill is None:
        return False
    red, green, blue = (int(fill[i:i + 2], 16) / 255 for i in (0, 2, 4))
    _, saturation, brightness = colorsys.rgb_to_hsv(red, green, blue)
    return saturation <= 0.25 and brightness >= 0.8


def _audit_layers(workbook, specs, issue):
    names = [s.get("name") for s in workbook.findall(f"{NSP}sheets/{NSP}sheet") if s.get("state", "visible") == "visible"]
    layers = [specs[n]["layer"] for n in names]
    if len(names) - layers.count("目录") >= 6 and "目录" not in layers:
        issue("directory_missing", "Six or more visible business sheets normally need a directory", warning=True)
    for i, (name, layer) in enumerate(zip(names, layers)):
        if layer == "目录":
            if i or name != "目录":
                issue("directory_position", "Directory must be named 目录 and appear first", name)
        elif len(names) > 1:
            number = str(layers[:i].count(layer) + 1) if layers.count(layer) > 1 else ""
            prefix = f"{layer}{number} - "
            if not name.startswith(prefix) or not name[len(prefix):] or name[len(prefix):].strip() != name[len(prefix):]:
                issue("layer_name", f"Expected {prefix!r} followed by a business topic", name)


def _audit_layout(root, name, spec, cells, effective, shared, styles, issue):
    """Inspect actual cells, including blanks. Avoid expansion of whole-sheet defaults."""
    left, top, right, bottom = spec["body"]
    x1, y1, x2, y2 = _frame_bounds(spec["body"])
    color = root.find(f"{NSP}sheetPr/{NSP}tabColor")
    expected = TAB_COLORS[spec["layer"]]
    if styles.color(color) != expected or (expected is None and color is not None):
        issue("tab_color", f"Expected tab color {expected or 'none'}", name)
    fmt = root.find(NSP + "sheetFormatPr")
    if fmt is None or abs(float(fmt.get("defaultRowHeight", "0")) - 14.2) > 0.01:
        issue("default_height", "Use the KaiTi 11 pt default height 14.2", name)
    cols = root.findall(f"{NSP}cols/{NSP}col")
    cursor = 1
    for col in cols:
        if int(col.get("min")) != cursor or styles.effective(int(col.get("style", "0")))["fill"] != "E3E3E3":
            issue("gray_background", "Use uniform gray column defaults through XFD", name)
            break
        first, last = cursor, int(col.get("max"))
        if (first < left or (first <= x2 and last > right)) and (
                _truth(col.get("hidden")) or float(col.get("width", "1")) <= 0):
            issue("hidden_margin", "Keep gray A:B and all white margin columns visible", name)
        cursor = last + 1
    else:
        if cursor != 16385:
            issue("gray_background", "Exterior is missing gray column defaults", name)
    pane = root.find(f"{NSP}sheetViews/{NSP}sheetView/{NSP}pane")
    xs = int(float(pane.get("xSplit", "0"))) if pane is not None else 0
    ys = int(float(pane.get("ySplit", "0"))) if pane is not None else 0
    if pane is None or pane.get("state") != "frozen" or xs < left or ys < (5 if spec["kind"] == "detail" else 3):
        issue("frozen_pane", "Freeze navigation, key columns, and single-table detail header", name)
    rows = {int(r.get("r")): r for r in root.findall(f"{NSP}sheetData/{NSP}row")}
    links = {link.get("ref") for link in root.findall(f"{NSP}hyperlinks/{NSP}hyperlink")
             if link.get("location") or link.get(R + "id")}
    first = set()

    def problem(code, text, ref):
        if code not in first:
            first.add(code)
            issue(code, text, name, ref)

    def height(row, value):
        if row not in rows or abs(float(rows[row].get("ht", "0")) - value) > 0.01:
            problem("role_height", f"Expected {value} pt", f"{_col_name(left)}{row}")

    height(3, 18)
    for block in spec["title_ranges"]:
        height(block[1], 24 if block[1] == top else 19)
    title_rows = {}
    for span, role, align in spec["titles"]:
        expected = _title_alignment(root, spec, role)
        if align != expected:
            problem("title_role_alignment", f"Expected {expected} for {role} on {spec['layer']}",
                    f"{_col_name(span[0])}{span[1]}")
        ht = TITLE_METRICS[role][1]
        if ht is not None:
            title_rows[span[1]] = max(ht, title_rows.get(span[1], 0))
    for row, ht in title_rows.items():
        height(row, ht)
    if spec["kind"] == "detail":
        filtered = root.find(NSP + "autoFilter") is not None or root.find(NSP + "tableParts") is not None
        height(5, 19 if filtered else 18)
    for y in range(bottom + 1, y2 + 1):
        margin_row = rows.get(y)
        if margin_row is not None and (_truth(margin_row.get("hidden")) or float(margin_row.get("ht", "14.2")) <= 0):
            problem("hidden_margin", "All ten bottom margin rows must be visible", f"{_col_name(x1)}{y}")
    frame_count = 0
    for ref, cell in cells.items():
        x, y = _cell_position(ref)
        style = effective.get(ref, {})
        present = _has_content(cell, shared)
        in_body = left <= x <= right and top <= y <= bottom
        frame = x1 <= x <= x2 and y1 <= y <= y2 and not in_body
        if frame:
            frame_count += 1
            if present or style.get("fill") not in ("none", "FFFFFF") or style.get("has_edge"):
                problem("white_frame", "A blank white borderless cell is required", ref)
        elif not in_body:
            if style.get("fill") != "E3E3E3":
                problem("exterior_fill", "Keep the exterior uniformly gray", ref)
            if present and not any(_within(ref, b) for b in spec["navigation_ranges"] + spec["side_ranges"]):
                problem("undeclared_exterior", "Content outside declared body, navigation and side areas", ref)
        if present:
            if (style.get("font_size") or 0) < 11 or _truth(style.get("alignment", {}).get("shrinkToFit")):
                problem("small_text", "Use readable 11 pt or larger without shrinking", ref)
            if y >= top and y in rows and float(rows[y].get("ht", "14.2")) < 14.19:
                problem("short_data_row", "Content row below default height", ref)
    if spec["navigation_ranges"] and not any(block[0] <= xs for block in spec["navigation_ranges"]):
        issue("navigation_unfrozen", "Keep a primary link in the frozen top-left pane", name)
    for block in spec["navigation_ranges"]:
        for ref in _refs(block):
            if not _has_content(cells.get(ref), shared) or (ref not in links and not re.match(
                    r"(?i)(?:_xlfn\.)?HYPERLINK\(", cells[ref].findtext(NSP + "f", ""))):
                problem("missing_navigation_link", "Navigation requires a labeled hyperlink", ref)
    # Count explicit cells in the outer rectangle minus the body, without expanding it.
    expected_frame = (x2 - x1 + 1) * (y2 - y1 + 1) - (right - left + 1) * (bottom - top + 1)
    if frame_count != expected_frame:
        issue("missing_frame", f"Expected {expected_frame} white margin cells, found {frame_count}", name)
    if spec["kind"] == "report" and not spec["data_ranges"] and not spec.get("bounds"):
        issue("data_range_review", "Confirm there are no ordinary data blocks needing border checks", name, warning=True)
    for block in spec["data_ranges"]:
        a, b, c, d = block
        if (c-a+1)*(d-b+1) > len(cells):
            issue("missing_data_cell", "Data rectangle has more positions than actual cells", name)
            continue
        for ref in _refs(block):
            style = effective.get(ref)
            if not style:
                problem("missing_data_cell", "Style every cell, including blank data", ref)
            elif style.get("fill") not in ("none", "FFFFFF"):
                problem("data_background", "Use white or no fill for ordinary data", ref)
            elif not style["fine_box"]:
                problem("data_border", "Expected four thin #E6E8E9 borders", ref)
    if spec["kind"] == "detail":
        for y, row in rows.items():
            if top < y <= bottom and ("ht" in row.attrib or _truth(row.get("customHeight"))):
                problem("detail_height", "Let detail rows inherit the default height", f"{_col_name(left)}{y}")


def width_plan(package, part, root, spec, date1904):
    """Collect column defaults, real filter arrows and individual field cells."""
    left, _, right, _ = spec["body"]
    fmt = root.find(NSP + "sheetFormatPr")
    default = float(fmt.get("defaultColWidth", "9.14")) if fmt is not None else 9.14
    widths = {_col_name(x): default for x in range(left, right + 1)}
    for col in root.findall(f"{NSP}cols/{NSP}col"):
        first, last = max(left, int(col.get("min"))), min(right, int(col.get("max")))
        width = float(col.get("width", default))
        if not math.isfinite(width) or width < 0:
            raise ValueError("Invalid worksheet column width")
        for x in range(first, last + 1):
            if _truth(col.get("hidden")) or not width:
                widths.pop(_col_name(x), None)
            else:
                widths[_col_name(x)] = width
    headers = {r for block in spec["header_ranges"] for r in _refs(block)}
    if "bounds" in spec:
        a, b, c, _ = spec["bounds"]
        headers.update(_refs((a, b, c, b)))
    filters = root.findall(NSP + "autoFilter")
    parts = root.findall(f"{NSP}tableParts/{NSP}tablePart")
    if parts:
        rels = package.relationships(part)
        for item in parts:
            rel = rels[item.get(R + "id")]
            if not rel.get("Type", "").endswith("/table"):
                raise ValueError("Invalid worksheet table reference")
            table = package.xml(package.resolve(part, rel))
            filters.extend(table.findall(NSP + "autoFilter"))
    filtered = set()
    for element in filters:
        if not element.get("ref"):
            continue
        a, b, c, _ = _range(element.get("ref").replace("$", ""))
        hidden = {a + int(node.get("colId")) for node in element.findall(NSP + "filterColumn")
                  if _truth(node.get("hiddenButton")) or not _truth(node.get("showButton", "1"))}
        filtered.update(f"{_col_name(x)}{b}" for x in range(a, c + 1) if x not in hidden)
    return column_widths.WidthPlan(spec, widths, headers, filtered, date1904)


def _audit_widths(package, part, root, sheet, cells, effective, shared, book, issue, summary):
    prop = book.find(NSP + "workbookPr")
    plan = width_plan(package, part, root, sheet, prop is not None and _truth(prop.get("date1904")))
    for ref, cell in cells.items():
        if ref in effective:
            x, y = _cell_position(ref)
            plan.add(ref, _col_name(x), x, y, _cell_text(cell, shared), cell.get("t", "n"),
                     cell.find(NSP + "f") is not None, effective[ref])
    result = plan.finish()
    summary["width_sheets"] += 1
    summary["width_columns"] += result["columns"]
    summary["width_numeric_cells"] += result["numeric_cells"]
    summary["width_uncached"] += result["uncached"]
    for col, item in result["changes"].items():
        issue("column_too_narrow", f"{col}: width {item['current']:g}, need {item['required']:g}",
              sheet["name"], item["cell"])
    for ref, reason in result["errors"].items():
        issue("numeric_display", reason, sheet["name"], ref)
    if result["uncached"]:
        issue("width_uncached", f"{result['uncached']} numeric formulas lack cached values. Verify after recalculation.",
              sheet["name"], warning=True)


def audit(target, spec=None, *, allow_style_overrides=False, strict_delivery=False):
    results = {"violations": [], "warnings": [], "summary": {"total_cells_inspected": 0, "formula_cells": 0, "input_cells": 0,
               "sheets_expected": 0, "sheets_inspected": 0, "number_formats_scope": "spec columns and cell_types; uncovered report numbers require review" if spec is not None else "not checked without spec"}}
    def issue(kind, detail, sheet=None, cell=None, warning=False):
        item = {"type": kind, "detail": detail}
        if sheet is not None:
            item["sheet"] = sheet
        if cell is not None:
            item["cell"] = cell
        results["warnings" if warning else "violations"].append(item)
    package = None
    try:
        if strict_delivery and (spec is None or allow_style_overrides):
            issue("invalid_spec", "Standard delivery requires --spec and excludes style overrides")
            return _finish(results)
        package = Package(target)
        workbook, rels, sheets = package.workbook()
        results["summary"]["sheets_expected"] = len(sheets)
        specifications = {}
        if spec is not None:
            try:
                specifications = _validate_spec(spec)
            except (TypeError, ValueError) as exc:
                issue("invalid_spec", str(exc))
                return _finish(results)
            missing = sorted({name for name, _ in sheets} - set(specifications))
            extra = sorted(set(specifications) - {name for name, _ in sheets})
            if missing or extra:
                issue("spec_sheet_coverage", f"Unspecified sheets: {missing}; nonexistent sheets in spec: {extra}")
                return _finish(results)
        layout = bool(specifications) and all("layer" in item for item in specifications.values()) and not allow_style_overrides
        if strict_delivery and not layout:
            issue("invalid_spec", "Standard delivery requires layer on every sheet")
            return _finish(results)
        results["summary"]["mode"] = ("delivery" if strict_delivery else "override" if allow_style_overrides
                                      else "layered" if layout else "legacy" if spec else "scan")
        results["summary"]["layout_sheets"] = 0
        results["summary"]["palette_sheets"] = 0
        results["summary"]["palette_headers"] = 0
        results["summary"]["palette_totals"] = 0
        results["summary"]["palette_inputs"] = 0
        results["summary"].update(prompt_sheets=0, prompts_expected=0, prompts_verified=0,
                                  side_definitions_expected=0, side_definitions_verified=0)
        results["summary"].update(width_mode="static" if strict_delivery else "not_checked",
                                  width_sheets=0, width_columns=0, width_numeric_cells=0, width_uncached=0)
        results["summary"]["titles_inspected"] = 0
        results["summary"]["legacy_titles_inspected"] = 0
        if layout:
            book = package.xml(workbook)
            _audit_layers(book, specifications, issue)
            defined = {node.get("name", "").casefold() for node in book.findall(f"{NSP}definedNames/{NSP}definedName")}
        styles_part = _part_by_type(package, workbook, rels, "styles", "xl/styles.xml")
        if not styles_part:
            raise ValueError("No styles part")
        theme_part = _part_by_type(package, workbook, rels, "theme")
        styles = Styles(package.xml(styles_part), package.xml(theme_part) if theme_part else None)
        for tag in ("numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs"):
            elem = styles.root.find(NSP + tag)
            if elem is not None and elem.get("count") is not None and int(elem.get("count")) != len(elem):
                issue("count_mismatch", f"{tag}: declared {elem.get('count')}, actual {len(elem)}")
        patterns = [fill.find(NSP + "patternFill") for fill in styles.fills[:2]]
        if len(patterns) != 2 or [p.get("patternType") if p is not None else None for p in patterns] != ["none", "gray125"]:
            issue("missing_required_fills", "fills[0]/fills[1] must be none/gray125")
        strings_part = _part_by_type(package, workbook, rels, "sharedStrings", "xl/sharedStrings.xml")
        shared, shared_items = [], []
        if strings_part:
            shared_items = package.xml(strings_part).findall(NSP + "si")
            shared = ["".join(t.text or "" for t in item.iter(NSP + "t")) for item in shared_items]
        cache = {}
        for name, part in sheets:
            root, sheet_spec = package.xml(part), specifications.get(name)
            cells, effective = {}, {}
            col_styles = list(root.findall(f"{NSP}cols/{NSP}col"))
            for row in root.findall(f"{NSP}sheetData/{NSP}row"):
                for cell in row.findall(NSP + "c"):
                    ref = cell.get("r", "")
                    col, _ = _cell_position(ref)
                    if ref in cells:
                        raise ValueError(f"Duplicate cell {name}!{ref}")
                    cells[ref] = cell
                    results["summary"]["total_cells_inspected"] += 1
                    formula = cell.find(NSP + "f") is not None
                    if formula:
                        results["summary"]["formula_cells"] += 1
                    elif _has_content(cell, shared):
                        results["summary"]["input_cells"] += 1
                    index = cell.get("s")
                    if index is None and _truth(row.get("customFormat")):
                        index = row.get("s")
                    if index is None:
                        for column in col_styles:
                            if int(column.get("min", "0")) <= col <= int(column.get("max", "0")):
                                index = column.get("style")
                    try:
                        idx = int(index or "0")
                        if idx not in cache:
                            cache[idx] = styles.effective(idx)
                        style = cache[idx].copy()
                    except ValueError as exc:
                        issue("style_index_out_of_range", str(exc), name, ref)
                        continue
                    effective[ref] = style
                    rich_root = cell.find(NSP + "is")
                    if cell.get("t") == "s":
                        rich_root = shared_items[int(cell.findtext(NSP + "v"))]
                    style["rich_colors"] = [styles.color(color, style["font_color"]) for color in rich_root.findall(f"{NSP}r/{NSP}rPr/{NSP}color")] if rich_root is not None else []
                    if formula and style["font_color"] == "0000FF":
                        issue("formula_cell_blue_font", "Formula cells require black or cross-sheet green font", name, ref)
                    if sheet_spec:
                        if not allow_style_overrides and style["font_name"] != "\u6977\u4f53":
                            issue("unexpected_cell_font", "Default font must be KaiTi", name, ref)
                        if style["alignment"].get("vertical") != "center":
                            issue("vertical_not_centered", "Effective cell alignment must be vertically centered", name, ref)
                        if _truth(style["alignment"].get("wrapText")):
                            issue("automatic_wrap", "Automatic wrapping must be disabled", name, ref)
            results["summary"]["sheets_inspected"] += 1
            if sheet_spec:
                if strict_delivery:
                    for code, ref, raw in misplaced_prompts(root, sheet_spec, check_headers=True):
                        issue(code, f"Selection message outside the planned short definitions ({raw}). "
                              "Keep validation constraints, lists and error alerts.", name, ref)
                _audit_prompts(root, sheet_spec, cells, shared, issue, results["summary"], strict_delivery)
                _audit_side_definitions(root, sheet_spec, cells, effective, shared, issue, results["summary"])
                if layout:
                    _audit_layout(root, name, sheet_spec, cells, effective, shared, styles, issue)
                    results["summary"]["layout_sheets"] += 1
                    _audit_palette(name, sheet_spec, cells, effective, shared, defined, issue,
                                   results["summary"], strict_delivery)
                    results["summary"]["palette_sheets"] += 1
                    if strict_delivery:
                        _audit_widths(package, part, root, sheet_spec, cells, effective, shared, book,
                                      issue, results["summary"])
                _audit_sheet(package, part, root, name, sheet_spec, cells, effective, shared, issue,
                             allow_style_overrides, strict_delivery)
                results["summary"]["titles_inspected"] += len(sheet_spec["titles"])
                results["summary"]["legacy_titles_inspected"] += len(sheet_spec["title_ranges"])
    except (OSError, KeyError, ValueError, TypeError, ET.ParseError, zipfile.BadZipFile) as exc:
        issue("package_error", str(exc))
    finally:
        if package:
            package.close()
    return _finish(results)


def _direct_reference(formula, defined):
    """Recognize a single named, structured or cross-sheet reference, excluding computations."""
    value = formula.strip().lstrip("=").strip()
    if value.startswith("@"):
        value = value[1:].strip()
    if not value:
        return False
    if value.casefold() in defined:
        return True
    return bool(re.fullmatch(r"(?:'(?:[^']|'')+'|[\w.]+)!\$?[A-Za-z]{1,3}\$?[1-9]\d*", value)
                or re.fullmatch(r"[\w.]*\[(?:[^\[\]]|\[[^\[\]]*\])+\]", value))


def _audit_palette(name, spec, cells, effective, shared, defined, issue, summary, strict):
    layer = spec["layer"]
    _, fill, rule = PALETTES[layer]
    headers = list(spec["header_ranges"])
    if "bounds" in spec:
        a, b, c, _ = spec["bounds"]
        if (a, b, c, b) not in headers:
            headers.append((a, b, c, b))
    totals = spec["key_total_ranges"]
    titles = spec["titles"] + [(span, "page", "center") for span in spec["title_ranges"]]
    if strict:
        if not headers:
            issue("missing_headers", "Declare the field headers using header_ranges or table_range", name)
        if spec["title_ranges"]:
            issue("legacy_titles", "Use titles for new workbooks", name)
        if layer in ("填报", "参数") and not spec["inputs_declared"]:
            issue("missing_inputs", "Declare editable input_ranges, or [] for a read-only sheet", name)
        for span, role, _ in titles:
            if role == "page" and span[2] != spec["body"][2]:
                issue("page_rule_range", "Declare the page rule across the full body width", name)
    expected_fill = ("none", "FFFFFF") if fill == "FFFFFF" else (fill,)
    for span in headers:
        for ref in _refs(span):
            summary["palette_headers"] += 1
            style = effective.get(ref, {})
            if style.get("fill") not in expected_fill:
                issue("header_fill_not_default", f"{layer} field header requires #{fill}", name, ref)
            weight = "thin" if layer == "目录" else "medium"
            if style.get("bottom") != (weight, rule):
                issue("header_rule", f"{layer} field header requires {weight} bottom #{rule}", name, ref)
    for span, role, _ in titles:
        if role not in ("page", "field_group"):
            continue
        for ref in _refs(span):
            style = effective.get(ref, {})
            if style.get("bottom") != ("thin", rule):
                issue("title_rule", f"{layer} {role} requires thin bottom #{rule} across its span", name, ref)
            if style.get("fill") not in ("none", "FFFFFF"):
                issue("header_fill_not_default", "Page and field-group titles require a white background", name, ref)
    for span in totals:
        for ref in _refs(span):
            summary["palette_totals"] += 1
            style = effective.get(ref, {})
            if style.get("fill") not in expected_fill:
                issue("total_fill", f"{layer} total requires #{fill}", name, ref)
            if style.get("top") != ("medium", rule):
                issue("total_rule", f"{layer} total requires medium top #{rule}", name, ref)
            if (not style.get("font_bold") or style.get("font_size") != 11 or style.get("font_color") != "000000"
                    or any(c != "000000" for c in style.get("rich_colors", []))):
                issue("total_font", "Totals require bold black 11 pt type", name, ref)
    for span in spec["input_ranges"]:
        a, b, c, d = span
        if (c-a+1)*(d-b+1) > len(cells):
            issue("missing_input", "Input range exceeds styled cells", name)
            continue
        for ref in _refs(span):
            summary["palette_inputs"] += 1
            style = effective.get(ref, {})
            if (style.get("font_color") != "0000FF" or any(c != "0000FF" for c in style.get("rich_colors", []))
                    or ref not in cells or cells[ref].find(NSP + "f") is not None):
                issue("input_font", "Editable inputs require blue #0000FF and no formula", name, ref)

    # Require coverage of populated report cells so that deleting a header or total
    # declaration cannot silently bypass a failed delivery check.
    blocks = headers + spec["data_ranges"] + totals + [span for span, _, _ in titles]
    headings = headers + totals + [span for span, _, _ in titles]
    report = strict and spec["kind"] == "report"
    for ref, cell in cells.items():
        style = effective.get(ref)
        if not style:
            continue
        expr = cell.findtext(NSP + "f")
        blue = strict and style["font_color"] == "0000FF" and expr is None
        if not (report or blue or expr):
            continue
        x, y = _cell_position(ref)
        left, top, right, bottom = spec["body"]
        if not (left <= x <= right and top <= y <= bottom):
            continue
        if blue and not any(a <= x <= c and b <= y <= d for a, b, c, d in spec["input_ranges"]):
            issue("undeclared_input", "Declare editable blue cells in input_ranges", name, ref)
        if report and _has_content(cell, shared) and not any(a <= x <= c and b <= y <= d for a, b, c, d in blocks):
            issue("unclassified_body_cell", "Declare this field, title, data block or total", name, ref)
        if not expr or not expr.strip():
            continue
        if any(a <= x <= c and b <= y <= d for a, b, c, d in headings):
            continue
        direct = _direct_reference(expr, defined)
        expected = "00B050" if direct else "000000"
        if style["font_color"] != expected:
            issue("formula_font", f"Expected #{expected} for this formula", name, ref)


def _audit_sheet(package, part, root, name, spec, cells, effective, shared, issue, allow_style_overrides, strict):
    if root.find(f"{NSP}mergeCells/{NSP}mergeCell") is not None:
        issue("merged_cells", "Generated workbooks must use unmerged cells", name)
    if any(elem.tag.split("}")[-1] in ("conditionalFormatting", "conditionalFormattings") for elem in root.iter()):
        issue("conditional_formatting_review", "Conditional formatting may override fonts/fills; static style coverage is incomplete", name, warning=True)
    relationships = package.relationships(part)
    for table_part in root.findall(f"{NSP}tableParts/{NSP}tablePart"):
        rel = relationships.get(table_part.get(R + "id"))
        if not rel or not rel.get("Type", "").endswith("/table"):
            raise ValueError(f"Invalid table relationship in {name}")
        table = package.xml(package.resolve(part, rel))
        info = table.find(NSP + "tableStyleInfo")
        if info is not None:
            if _truth(info.get("showRowStripes")) or _truth(info.get("showColumnStripes")):
                issue("table_banding", "Alternating table row/column fills must be disabled", name)
            if info.get("name"):
                issue("table_style_review", "Named table style may override header/body formatting; verify rendered appearance", name, warning=True)

    def check_header(ref, role=None, wanted="center"):
        if ref not in effective:
            issue("header_cell_missing", "Header/title range requires an explicit styled cell", name, ref)
            return
        style = effective[ref]
        if style["font_color"] != "000000" or any(color != "000000" for color in style["rich_colors"]):
            issue("header_font_not_black", "Title/header font must be black", name, ref)
        if style["alignment"].get("horizontal") != wanted:
            code = {"centerContinuous": "title_not_center_continuous", "left": "title_not_left",
                    "center": "title_not_centered" if role else "header_not_centered"}[wanted]
            issue(code, f"Horizontal alignment must be {wanted}", name, ref)
        if not allow_style_overrides:
            expected_size = TITLE_METRICS[role][0] if role else 11
            if not style["font_bold"] or style["font_size"] != expected_size:
                issue("header_font_weight_or_size", f"Expected bold {expected_size} pt", name, ref)
            if "layer" not in spec or role in ("side", "table", "group"):
                fills = ("F0EFEC",) if spec["role"] == "detail" else ("none", "FFFFFF")
                if role == "side":
                    fills = ("E3E3E3",)
                if style["fill"] not in fills:
                    issue("header_fill_not_default", f"Expected {fills} for {spec['role']} title/header", name, ref)
        if not _header_fill_allowed(style["fill"]):
            issue("header_fill_not_muted", "Header/title fill must be none, white, or HSV saturation <= 0.25 and brightness >= 0.8", name, ref)

    if not allow_style_overrides and "layer" not in spec:
        for bounds in spec["key_total_ranges"]:
            for ref in _refs(bounds):
                if effective.get(ref, {}).get("fill") != "EEF2EF":
                    issue("summary_total_fill", "Key summary totals require pale gray-green #EEF2EF", name, ref)

    covered = set()
    bounds = spec.get("bounds")
    if bounds:
        for col, descriptor in spec["columns"].items():
            ref = f"{col}{bounds[1]}"
            check_header(ref)
            if _cell_text(cells.get(ref), shared) != descriptor["header"]:
                issue("header_text_mismatch", f"Expected field name {descriptor['header']!r}", name, ref)
        for ref, cell in cells.items():
            if not _within(ref, bounds):
                if spec["kind"] == "detail" and _has_content(cell, shared):
                    side = any(_within(ref, b) for b in spec["side_ranges"])
                    nav = any(_within(ref, b) for b in spec["navigation_ranges"])
                    if not side and not nav:
                        issue("detail_extra_content", "Content outside table and declared navigation or side ranges", name, ref)
                    elif cell.get("t", "n") in ("n", "d") or cell.find(NSP + "f") is not None:
                        if side and ref not in spec["cell_types"]:
                            issue("side_type_uncovered", "Type all auxiliary values and formulas in cell_types", name, ref)
                        if nav and not re.match(r"(?i)(?:_xlfn\.)?HYPERLINK\(", cell.findtext(NSP + "f", "")):
                            issue("invalid_navigation", "Only navigation links belong in row 3", name, ref)
                continue
            col, row = _cell_position(ref)
            if row == bounds[1] or ref not in effective:
                continue
            style = effective[ref]
            if spec["kind"] == "detail" and style["fill"] not in ("none", "FFFFFF"):
                issue("detail_body_fill", "Detail body cells must have no fill or plain white fill", name, ref)
            if not _has_content(cell, shared):
                continue
            field_type = spec["columns"][_col_name(col)]["type"]
            _check_field(name, ref, cell, style, field_type, shared, issue)
            covered.add(ref)
    for ref, field_type in spec["cell_types"].items():
        if ref not in cells or not _has_content(cells[ref], shared):
            issue("typed_cell_missing", "A cell_types entry references a missing or empty cell", name, ref)
        elif ref not in covered and ref in effective:
            _check_field(name, ref, cells[ref], effective[ref], field_type, shared, issue)
        covered.add(ref)
    if spec["kind"] == "report":
        for ref, cell in cells.items():
            if any(_within(ref, b) for b in spec["navigation_ranges"]) and re.match(r"(?i)(?:_xlfn\.)?HYPERLINK\(", cell.findtext(NSP + "f", "")):
                continue
            if ref not in covered and (cell.get("t", "n") in ("n", "d") or (cell.find(NSP + "f") is not None and any(_within(ref, b) for b in spec["side_ranges"]))) and _has_content(cell, shared):
                issue("report_type_uncovered", "Report numeric/formula cell needs a type in columns or cell_types", name, ref, warning=True)
    for header_range in spec["header_ranges"]:
        for ref in _refs(header_range):
            check_header(ref)
    # Historical title_ranges retain their original 15 pt centered rendering.
    titles = spec["titles"] + [(span, "page", "center") for span in spec["title_ranges"]]
    centered = set()
    for title_range, role, align in titles:
        left = f"{_col_name(title_range[0])}{title_range[1]}"
        if _segmented_title(_cell_text(cells.get(left), shared)):
            issue("segmented_title", "Use a single subject. Move scope or status to a separate note.", name, left)
        wanted = "centerContinuous" if align == "center" and title_range[0] != title_range[2] else align
        for ref in _refs(title_range):
            if ref == left or align == "center":
                check_header(ref, role, wanted)
            if wanted == "centerContinuous" and not spec["title_ranges"]:
                centered.add(ref)
            if ref != left and _has_content(cells.get(ref), shared):
                issue("title_extra_content", "Keep the reserved cells to the right of the title empty", name, ref)
        if not _has_content(cells.get(left), shared):
            issue("title_missing", "Title must be stored in the leftmost cell", name, left)
    if "layer" in spec and not allow_style_overrides and not spec["title_ranges"]:
        for ref, style in effective.items():
            if style["alignment"].get("horizontal") == "centerContinuous" and ref not in centered:
                issue("undeclared_center_span", "Cross-column centering outside a declared title or field group", name, ref)
                break
    notes = {}
    headers = _field_headers(spec)
    for rel in relationships.values():
        if strict and rel.get("Type", "").lower().endswith("/threadedcomment"):
            for comment in package.xml(package.resolve(part, rel)).findall("{*}ThreadedComment"):
                ref = comment.get("ref", "").replace("$", "")
                if any(_within(ref, span) for span in headers):
                    issue("header_marker", "Do not attach threaded comments to field headers", name, ref)
        if rel.get("Type", "").endswith("/comments"):
            comments = package.xml(package.resolve(part, rel))
            for comment in comments.findall(f"{NSP}commentList/{NSP}comment"):
                ref = comment.get("ref", "")
                _cell_position(ref)
                if ref in notes:
                    raise ValueError(f"Duplicate note at {name}!{ref}")
                if strict and any(_within(ref, span) for span in headers):
                    issue("header_marker", "Keep field headers free of note indicators", name, ref)
                notes[ref] = "".join(t.text or "" for t in comment.findall(f"{NSP}text//{NSP}t"))
    for ref, expected in spec["notes"].items():
        if ref not in notes:
            issue("note_missing", "Required traditional cell note is missing or not linked to this worksheet", name, ref)
        elif notes[ref] != expected:
            issue("note_text_mismatch", "Note text does not exactly match the complete expected text", name, ref)

    # Check necessity patterns in actual linked notes, including notes omitted
    # from the generation spec. These are review signals, not deletion rules.
    repeated = {}
    for ref, text in notes.items():
        normalized = " ".join(text.split())
        if normalized:
            repeated.setdefault(normalized, []).append(ref)
    for refs in repeated.values():
        if len(refs) > 1:
            preview = ", ".join(refs[:5]) + (", ..." if len(refs) > 5 else "")
            issue("repeated_note_text", f"Same explanation appears in {len(refs)} cells ({preview}); review whether one header note is sufficient. Preserve user-authored information.", name, warning=True)
    if spec["kind"] == "detail":
        populated = {}
        for ref, cell in cells.items():
            col, row = _cell_position(ref)
            if _within(ref, bounds) and row > bounds[1] and _has_content(cell, shared):
                populated.setdefault(col, []).append(ref)
        for col, refs in populated.items():
            # One record with a specific note is not evidence of copying.
            if len(refs) > 1 and all(ref in notes for ref in refs):
                issue("detail_note_column_filled", f"Every populated data cell in column {_col_name(col)} has a note ({len(refs)} records); review for copied explanations. Prefer a header note or a business remarks field; retain explicitly requested record notes.", name, warning=True)


def _check_field(name, ref, cell, style, field_type, shared, issue):
    expected = TYPE_FORMATS[field_type]
    allowed = {expected, "General"} if field_type == "text" else {expected}
    if style["format"].lower() not in {item.lower() for item in allowed}:
        issue("number_format_mismatch", f"Field type {field_type} requires {expected!r}; actual {style['format']!r}", name, ref)
    kind = cell.get("t", "n")
    if field_type == "text":
        if kind not in ("s", "inlineStr", "str"):
            issue("field_type_mismatch", "Identifiers/text must be stored as text, not numbers", name, ref)
    elif cell.find(NSP + "f") is None:
        value = _cell_text(cell, shared)
        if field_type in ("date", "datetime") and kind == "d":
            return
        try:
            number = float(value)
            valid = kind == "n" and math.isfinite(number)
            if field_type in ("integer", "year", "index"):
                valid = valid and number.is_integer()
        except ValueError:
            valid = False
        if not valid:
            issue("field_type_mismatch", f"Field type {field_type} must contain an appropriate numeric value", name, ref)


def _finish(results):
    results["summary"]["violations"] = len(results["violations"])
    results["summary"]["warnings"] = len(results["warnings"])
    results["summary"]["status"] = "FAIL" if results["violations"] else "REVIEW" if results["warnings"] else "PASS"
    return results


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("target", help="XLSX/XLSM file or unpacked package directory")
    parser.add_argument("--spec", help="UTF-8 JSON output specification")
    parser.add_argument("--strict-delivery", action="store_true",
                        help="Require full layer, header and report coverage for standard new or restyled workbooks")
    parser.add_argument("--allow-style-overrides", action="store_true", help="Skip the default font family, title/header weight and size, exact fill and layout checks for explicitly requested variants")
    parser.add_argument("--json", action="store_true", help="Machine-readable report")
    parser.add_argument("--summary", action="store_true", help="Suppress violation details")
    args = parser.parse_args()
    spec = None
    try:
        if args.spec:
            spec = json.loads(Path(args.spec).read_text(encoding="utf-8-sig"))
            if spec is None:
                raise ValueError("Spec must be a JSON object, not null")
        results = audit(args.target, spec, allow_style_overrides=args.allow_style_overrides,
                        strict_delivery=args.strict_delivery)
    except (OSError, ValueError) as exc:
        results = _finish({"violations": [{"type": "invalid_spec", "detail": str(exc)}], "warnings": [], "summary": {}})
    if args.json:
        print(json.dumps(results, ensure_ascii=False, indent=2))
    else:
        print(f"Target: {args.target}")
        if "mode" in results["summary"]:
            print(f"Mode: {results['summary']['mode']}, palette sheets: {results['summary']['palette_sheets']}")
        print(f"Sheets: {results['summary'].get('sheets_inspected', 0)}/{results['summary'].get('sheets_expected', 0)}; cells: {results['summary'].get('total_cells_inspected', 0)}")
        if not args.summary:
            for level in ("violations", "warnings"):
                for item in results[level]:
                    location = f" [{item['sheet']}!{item.get('cell', '')}]" if "sheet" in item else ""
                    print(f"{level.upper()}{location} {item['type']}: {item['detail']}")
        print(f"{results['summary']['status']} - {len(results['violations'])} violation(s), {len(results['warnings'])} review item(s)")
        if args.spec:
            print("Number formats checked by spec columns and cell_types; uncovered report numbers require review.")
    return 1 if results["violations"] else 2 if args.spec and results["warnings"] else 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
