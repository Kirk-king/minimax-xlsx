# SPDX-License-Identifier: MIT
"""Column sizing shared by the read-only delivery audit and the OOXML fitter."""
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
import math
import re
from statistics import median
import unicodedata


BASE = {"year": 8, "index": 8, "percent": 12, "date": 14, "datetime": 20,
        "integer": 14, "number": 16, "unit_price": 14, "amount": 16, "large_amount": 20}
EXCEL_MAX = 255


def validate_options(sheet, column_name):
    """Validate physical column keys against the body, including mixed report columns."""
    keys = {"width_roles", "width_groups", "width_padding"}
    if not keys.intersection(sheet):
        return
    name = sheet["name"]
    if not sheet.get("body") or "layer" not in sheet:
        raise ValueError(f"{name}: width options require a layered sheet")
    left, _, right, _ = sheet["body"]
    allowed = {column_name(i) for i in range(left, right + 1)}
    roles = sheet.get("width_roles", {})
    groups = sheet.get("width_groups", [])
    if not isinstance(roles, dict) or not set(roles) <= allowed or any(
            role not in ("unit_price", "amount", "large_amount") for role in roles.values()):
        raise ValueError(f"{name}: width_roles requires body columns and unit_price, amount or large_amount")
    if not isinstance(groups, list):
        raise ValueError(f"{name}: width_groups must be an array of column groups")
    used = set()
    for group in groups:
        if (not isinstance(group, list) or len(group) < 2 or any(not isinstance(c, str) for c in group)
                or len(set(group)) != len(group) or not set(group) <= allowed or used.intersection(group)):
            raise ValueError(f"{name}: width_groups requires disjoint groups of two or more body columns")
        used.update(group)
    if sheet.get("width_padding", 2) not in (2, 3):
        raise ValueError(f"{name}: width_padding must be 2 or 3")


def display_units(text, size=11, bold=False):
    units = sum(2 if unicodedata.east_asian_width(c) in ("F", "W") else 1
                for c in text if not unicodedata.combining(c))
    return math.ceil(units * (size or 11) / 11 * (1.06 if bold else 1))


def numeric_text(raw, kind, fmt):
    """Size displayed decimals after rounding. Retain signs, parentheses and fixed literals."""
    value = Decimal(raw)
    if not value.is_finite() or (value and abs(value.adjusted()) > 324):
        raise ValueError("Invalid number")
    if kind in ("date", "datetime"):
        return ("2000-12-31 23:59:59" if kind == "datetime" else "2000-12-31"), value
    parts = fmt.split(";")
    negative = value < 0 and len(parts) > 1
    part = parts[1] if negative else parts[0]
    part = re.sub(r"\[\$([^-\]]*)(?:-[^\]]+)?\]", r"\1", part)
    part = re.sub(r"\[[^\]]+\]|\*.", "", part)
    part = re.sub(r"_.", " ", part).replace('"', "").replace("\\", "")
    match = re.search(r"[#0][#,0]*(?:\.[0#]+)?", part)
    if not match:
        return format(value, "f"), value
    pattern = match.group()
    places = len(pattern.partition(".")[2])
    with localcontext() as ctx:
        ctx.prec = max(28, value.adjusted() + places + 5, len(value.as_tuple().digits) + 3)
        scaled = abs(value) * (100 if "%" in part else 1)
        rounded = scaled.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
    number = format(rounded, ("," if "," in pattern else "") + f".{places}f")
    sign = "-" if value < 0 and not negative else ""
    return sign + part[:match.start()] + number + part[match.end():], value


def _month(text):
    """Recognize unambiguous numeric month labels, optionally with a year and a common suffix."""
    match = re.fullmatch(r"(?:(\d{4})[年./-])?(0?[1-9]|1[0-2])(月?)(.*)", text.strip())
    if not match or (not match[1] and not match[3]) or (not match[3] and match[4]):
        return None
    return int(match[1] or 0) * 12 + int(match[2]), match[4]


class WidthPlan:
    """Keep only the most demanding cell per column, never scan unused Excel cells."""
    def __init__(self, sheet, columns, headers, filtered, date1904=False):
        self.sheet = sheet
        self.current = columns  # absent columns are hidden or outside the body
        self.headers = headers
        self.filtered = filtered
        self.padding = sheet["width_padding"]
        self.date1904 = date1904
        self.required = {}
        self.errors = {}
        self.uncached = 0
        self.numbers = 0
        self.types = {}
        self.months = {}
        self.roles = sheet.get("width_roles", {})
        self.fields = sheet.get("columns", {})
        self.table = sheet.get("bounds")
        self.data = sheet["data_ranges"] + sheet["key_total_ranges"]
        for col, field in self.fields.items():
            if col in columns:
                self.minimum(col, field["type"], col + str(self.table[1]))

    def need(self, col, ref, width):
        if col in self.current and width > self.required.get(col, (0, None))[0]:
            self.required[col] = (width, ref)

    def minimum(self, col, kind, ref, value=None):
        if kind == "text":
            return
        self.types.setdefault(col, set()).add(kind)
        role = self.roles.get(col, "amount") if kind == "number" else kind
        if kind == "number" and value is not None and abs(value) >= 1_000_000_000:
            role = "large_amount"
        self.need(col, ref, BASE[role])

    def field_type(self, col, row, ref):
        if col in self.fields and self.table[1] < row <= self.table[3]:
            return self.fields[col]["type"]
        return self.sheet["cell_types"].get(ref)

    def in_data(self, x, y):
        return any(a <= x <= c and b <= y <= d for a, b, c, d in self.data)

    def add(self, ref, col, x, y, raw, cell_type, formula, style):
        if col not in self.current:
            return
        kind = self.field_type(col, y, ref)
        head = ref in self.headers
        if not head and not kind and not self.in_data(x, y):
            return  # navigation, page/table/group titles, spacers and side notes
        if kind:
            self.minimum(col, kind, ref)
        if not raw:
            if formula and cell_type == "n" and kind != "text":
                self.uncached += 1
            return
        if cell_type == "e":
            self.errors[ref] = "Excel error value. Check the source or formula."
            return
        if head and "width_groups" not in self.sheet:
            label = _month(raw)
            if label:
                self.months[x, y] = (col, *label)
        if not head and cell_type == "n" and kind != "text":
            self.numbers += 1
            try:
                raw, value = numeric_text(raw, kind, style["format"])
            except (InvalidOperation, ValueError):
                self.errors[ref] = "Unusable numeric value or number format"
                return
            if kind:
                self.minimum(col, kind, ref, value)
            if kind in ("date", "datetime") and not 0 <= value < (2957004 if self.date1904 else 2958466):
                self.errors[ref] = "Date/time serial outside Excel's calendar. Check the value and format."
                return
        size = display_units(raw, style.get("font_size"), style.get("font_bold"))
        if head and ref in self.filtered:
            size += 3
        self.need(col, ref, size + self.padding)

    def add_excel(self, measured):
        for col, peak in measured.get("peaks", {}).items():
            if col not in self.current:
                continue
            ref = peak["ref"]
            y = int(ref[len(col):])
            kind = self.field_type(col, y, ref)
            x = 0
            for letter in col:
                x = x * 26 + ord(letter) - 64
            if not kind and ref not in self.headers and not self.in_data(x, y):
                continue
            if kind:
                self.minimum(col, kind, ref, peak.get("value"))
            size = display_units(peak["text"], peak["size"], peak["bold"])
            self.need(col, ref, size + self.padding)
        for ref, width in measured.get("overflow", {}).items():
            col = ref.rstrip("0123456789")
            if col in self.current:
                # ColumnWidth excludes Excel's internal cell padding.
                self.need(col, ref, max(math.ceil(width + 0.75 + self.padding), self.current[col] + 1))
            else:
                self.errors[ref] = "Numeric overflow outside the body. Check this auxiliary cell separately."
        self.errors.update(measured.get("invalid", {}))

    def groups(self):
        if "width_groups" in self.sheet:
            yield from self.sheet["width_groups"]
            return
        # Never link independent tables, different metrics or mixed-type columns.
        blocks = list(self.sheet["header_ranges"])
        if self.table:
            left, top, right, _ = self.table
            blocks.append((left, top, right, top))
        used = set()
        for left, top, right, bottom in blocks:
            for y in range(top, bottom + 1):
                run, previous = [], None
                for x in range(left, right + 2):
                    col, month, metric = self.months.get((x, y), (None, 0, ""))
                    eligible = (x <= right and col not in used and self.types.get(col) == {"number"}
                                and self.roles.get(col, "amount") == "amount")
                    if run and (not eligible or previous != (month - 1, metric)):
                        if len(run) >= 2:
                            sizes = {c: max(self.current[c], self.required[c][0]) for c in run}
                            typical = median(sizes.values())
                            peers = [c for c in run if sizes[c] <= max(typical + 6, typical * 1.35)]
                            if len(peers) >= 2:
                                used.update(peers)
                                yield peers
                        run = []
                    if eligible:
                        run.append(col)
                        previous = (month, metric)

    def finish(self):
        for col in self.roles:
            if col in self.current and "number" not in self.types.get(col, ()):
                raise ValueError(f"{self.sheet['name']}!{col}: width_roles requires a number field")
        for group in self.groups():
            visible = [c for c in group if c in self.current]
            if not visible:
                continue
            if any(c not in self.required for c in visible):
                raise ValueError(f"{self.sheet['name']}: width group includes a spacer")
            kinds = set().union(*(self.types.get(c, ()) for c in visible))
            if "percent" in kinds and len(kinds) > 1:
                raise ValueError(f"{self.sheet['name']}: separate percentage and amount columns")
            target = max(max(self.current[c], self.required[c][0]) for c in visible)
            for col in visible:
                self.need(col, self.required[col][1], target)
        changes = {}
        for col, (need, ref) in self.required.items():
            if need > EXCEL_MAX:
                self.errors[ref] = f"Needs {need:g} characters, above Excel's 255 character column limit"
            elif self.current[col] + 1e-6 < need:
                changes[col] = {"current": self.current[col], "required": need, "cell": ref}
        return {"changes": changes, "errors": self.errors, "uncached": self.uncached,
                "numeric_cells": self.numbers, "columns": len(self.required), "padding": self.padding}
