"""Exercise layout and layer palettes in real D5 tables built from the shipped skeleton."""
import importlib.util
from pathlib import Path
import shutil
import tempfile
import unittest
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
module = importlib.util.spec_from_file_location("layout_audit", ROOT / "scripts/style_audit.py")
audit = importlib.util.module_from_spec(module)
module.loader.exec_module(audit)
Q = audit.NSP

# Expected template slots are independent of the auditor's own palette table.
# Each tuple holds the tab RGB, field header, page, field group and first total style.
LAYERS = {
    "主表": ("526E63", 44, 20, 43, 54),
    "分表": ("526E63", 44, 20, 43, 54),
    "参数": ("456EA4", 45, 48, 51, 58),
    "填报": ("456EA4", 45, 48, 51, 58),
    "测算": ("938155", 46, 49, 52, 62),
    "校验": ("938155", 46, 49, 52, 62),
    "附表": ("999999", 47, None, 53, 66),
    "口径": ("999999", 47, 50, 53, 66),
}


def use_directory(path, sheet, page):
    page.update(layer="目录", name="目录")
    sheet.getroot().remove(sheet.find(Q + "sheetPr"))
    book = path / "xl/workbook.xml"
    book.write_text(book.read_text(encoding="utf-8").replace("Sheet1", "目录"), encoding="utf-8")
    for link in sheet.findall(f".//{Q}hyperlink"):
        link.set("location", link.get("location").replace("Sheet1", "目录"))


def change_style_component(path, cell, source, component="borderId"):
    """Copy just one component so the test cannot be satisfied by unrelated changes."""
    file = path / "xl/styles.xml"
    styles = ET.parse(file)
    xfs = styles.find(Q + "cellXfs")
    variant = ET.fromstring(ET.tostring(xfs[int(cell.get("s"))]))
    variant.set(component, xfs[source].get(component))
    cell.set("s", str(len(xfs)))
    xfs.append(variant)
    xfs.set("count", str(len(xfs)))
    styles.write(file, encoding="utf-8")


def example(target):
    shutil.copytree(ROOT / "templates/minimal_xlsx", target)
    path = target / "xl/worksheets/sheet1.xml"
    sheet = ET.parse(path)
    data = sheet.find(Q + "sheetData")
    for row in list(data)[5:]:
        y = int(row.get("r")) + 2
        row.set("r", str(y))
        for c in row:
            c.set("r", c.get("r")[0] + str(y))
    for n in (6, 7):
        row = ET.Element(Q + "row", r=str(n))
        data.insert(n-1, row)
        for col, style in zip("CDEFGH", [24, 26, 26, 27, 24, 24]):
            c = ET.SubElement(row, Q + "c", r=f"{col}{n}", s=str(style))
            if col == "D" or (col == "E" and n == 6):
                c.set("t", "inlineStr")
                ET.SubElement(ET.SubElement(c, Q + "is"), Q + "t").text = f"00{n}" if col == "D" else "仓储"
            elif col == "F":
                ET.SubElement(c, Q + "v").text = str(n)
    for row, ref, text in [(3, "D3", "查看说明"), (5, "I5", "金额"), (7, "I7", "返回")]:
        c = ET.SubElement(data[row-1], Q + "c", r=ref, s="25" if row in (3, 7) else "23", t="inlineStr")
        ET.SubElement(ET.SubElement(c, Q + "is"), Q + "t").text = text
    styles_path = target / "xl/styles.xml"
    styles = ET.parse(styles_path)
    xfs = styles.find(Q + "cellXfs")
    number_style = ET.fromstring(ET.tostring(xfs[6]))
    number_style.set("fillId", "4")
    xfs.append(number_style)
    xfs.set("count", str(len(xfs)))
    styles.write(styles_path, encoding="utf-8", xml_declaration=True)
    c = ET.SubElement(data[5], Q + "c", r="I6", s=str(len(xfs)-1))
    ET.SubElement(c, Q + "f").text = "SUM(F6:F7)"
    ET.SubElement(c, Q + "v").text = "13"
    sheet.find(Q + "autoFilter").set("ref", "D5:F7")
    links = ET.Element(Q + "hyperlinks")
    ET.SubElement(links, Q + "hyperlink", ref="D3", location="'Sheet1'!I5")
    ET.SubElement(links, Q + "hyperlink", ref="I7", location="'Sheet1'!D5")
    sheet.getroot().insert(len(sheet.getroot())-1, links)
    sheet.write(path, encoding="utf-8", xml_declaration=True)
    wb = target / "xl/workbook.xml"
    wb.write_text(wb.read_text(encoding="utf-8").replace("$F$5", "$F$7"), encoding="utf-8")
    return {"sheets": [{"name": "Sheet1", "kind": "detail", "layer": "附表", "table_range": "D5:F7",
                        "columns": {"D": {"type": "text", "header": "编号"}, "E": {"type": "text", "header": "项目"},
                                    "F": {"type": "number", "header": "金额（元）"}},
                        "navigation_ranges": ["D3"], "side_ranges": ["I5:I7"], "cell_types": {"I6": "number"}}]}


class TitleTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "sample"
        self.spec = example(self.path)
        self.page = self.spec["sheets"][0]
        self.file = self.path / "xl/worksheets/sheet1.xml"
        self.sheet = ET.parse(self.file)
        self.page.pop("table_range")
        self.page.pop("columns")
        self.page.update(kind="report", layer="主表", body_range="D5:F7",
                         data_ranges=["D7:F7"], cell_types={"I6": "number", "F7": "number"},
                         titles=[])
        self.sheet.find(f".//{Q}tabColor").set("rgb", "FF526E63")
        self.heading(5, "page", 20, 24, "center")
        self.heading(6, "table", 39, 19)

    def cell(self, ref):
        return self.sheet.find(f".//{Q}c[@r='{ref}']")

    def heading(self, row, role, style, height, align="left"):
        self.page["titles"] = [t for t in self.page["titles"] if t["range"] != f"D{row}:F{row}"]
        self.page["titles"].append(dict(role=role, range=f"D{row}:F{row}", align=align))
        self.sheet.find(f".//{Q}row[@r='{row}']").set("ht", str(height))
        for col in "DEF":
            c = self.cell(f"{col}{row}")
            c.clear()
            c.set("r", f"{col}{row}")
            c.set("s", str(style) if col == "D" or role == "page" or align == "center" else "24")
            if col == "D":
                c.set("t", "inlineStr")
                ET.SubElement(ET.SubElement(c, Q + "is"), Q + "t").text = "订单收入"

    def check(self, *errors, overrides=False):
        self.sheet.write(self.file, encoding="utf-8")
        result = audit.audit(self.path, self.spec, allow_style_overrides=overrides)
        if errors:
            self.assertTrue(set(errors) <= {e["type"] for e in result["violations"]}, result)
        else:
            self.assertEqual(result["summary"]["status"], "PASS", result)
            self.assertEqual(result["summary"]["titles_inspected"], len(self.page["titles"]))

    def test_page_center_and_left_table_with_white_trailing_cells(self):
        self.check()

    def test_titles_have_one_subject(self):
        for ref in ["D5", "D6"]:
            node = self.cell(ref).find(f"{Q}is/{Q}t")
            for sep in ["  ·  ", "｜", " | ", "—", " - ", " / ", "／", "\n", "  ", " ", "："]:
                with self.subTest(ref=ref, sep=sep):
                    node.text = "订单毛利测算" + sep + "模拟数据"
                    self.check("segmented_title")
            node.text = "订单毛利测算（模拟数据）"
            self.check("segmented_title")
            node.text = "订单毛利测算"
        self.check()

    def test_title_preserves_units_dates_and_english_names(self):
        for text in ["单价（元/件）", "2025–2026年订单收入", "2025-01-01 - 2025-03-31",
                     "2026/01 销售额", "2025年1月—2025年3月", "人效（件/人）", "08:30–12:30",
                     "Gross Profit Forecast", "P/L Analysis", "SKU 毛利测算"]:
            with self.subTest(text=text):
                self.cell("D5").find(f"{Q}is/{Q}t").text = text
                self.check()

    def test_role_specific_alignment_cannot_be_redefined_in_default_spec(self):
        self.heading(6, "table", 20, 19, "center")
        self.check("title_role_alignment", "header_font_weight_or_size")

    def test_left_table_wrong_actual_alignment(self):
        self.cell("D6").set("s", "19")
        self.check("title_not_left", "header_font_weight_or_size")

    def test_height_by_role_even_when_table_starts_at_d5(self):
        self.heading(5, "table", 39, 19)
        self.heading(6, "group", 40, 16)
        self.check()
        self.sheet.find(f".//{Q}row[@r='6']").set("ht", "19")
        self.check("role_height")

    def test_empty_or_obstructed_left_title(self):
        self.cell("D6").find(f"{Q}is/{Q}t").text = ""
        ET.SubElement(self.cell("E6"), Q + "f").text = '""'
        self.check("title_missing", "title_extra_content")

    def test_centered_field_group_requires_full_local_span(self):
        self.heading(6, "field_group", 43, 18, "center")
        self.check()
        self.cell("F6").set("s", "19")
        self.check("title_not_center_continuous")

    def test_undeclared_cross_column_centering(self):
        self.page["titles"].pop(0)
        self.check("undeclared_center_span")

    def test_centered_layers_and_left_layers(self):
        for layer, (rgb, _, page_style, group, _) in LAYERS.items():
            if page_style is None:
                continue  # Source sheets omit page titles.
            with self.subTest(layer=layer):
                self.page["layer"] = layer
                self.sheet.find(f".//{Q}tabColor").set("rgb", "FF" + rgb)
                self.heading(5, "page", page_style, 24, "center" if layer in ("主表", "分表") else "left")
                self.heading(6, "field_group", group, 18, "center")
                self.check()
        self.heading(5, "page", 13, 24, "center")
        self.check("title_role_alignment")
        self.check(overrides=True)

    def test_left_page_rule_reaches_empty_trailing_cells(self):
        self.page["layer"] = "参数"
        self.sheet.find(f".//{Q}tabColor").set("rgb", "FF456EA4")
        self.heading(5, "page", 48, 24)
        self.check()
        self.cell("F5").set("s", "24")
        self.check("title_rule")
        self.cell("F5").set("s", "49")
        self.check("title_rule")

    def test_centered_page_and_group_must_keep_white_fill_and_their_own_rule(self):
        self.heading(6, "field_group", 43, 18, "center")
        self.check()
        for ref, good, wrong in (("E5", 20, 13), ("F6", 43, 42)):
            with self.subTest(ref=ref):
                self.cell(ref).set("s", str(wrong))
                self.check("title_rule")
                self.cell(ref).set("s", str(good))
                change_style_component(self.path, self.cell(ref), 0)
                self.check("title_rule")
                self.cell(ref).set("s", str(good))
        change_style_component(self.path, self.cell("F6"), 44, "fillId")
        self.check("header_fill_not_default")

    def test_visible_width_threshold_and_hidden_column(self):
        cols = self.sheet.find(Q + "cols")
        block = cols[2]
        block.set("max", "5")
        block.set("width", "57.14")
        last = ET.Element(Q + "col", min="6", max="6", style="23", width="57.14")
        cols.insert(3, last)
        self.assertEqual(audit._body_pixels(self.sheet, (4, 5, 6, 7)), 1200)
        self.check()
        last.set("width", "57.29")
        self.assertEqual(audit._body_pixels(self.sheet, (4, 5, 6, 7)), 1201)
        self.check("title_role_alignment")
        self.heading(5, "page", 38, 24)
        self.check()
        last.set("hidden", "1")
        self.heading(5, "page", 20, 24, "center")
        self.check()

    def test_directory_defaults_to_center(self):
        use_directory(self.path, self.sheet, self.page)
        self.heading(5, "page", 13, 24, "center")
        self.heading(6, "field_group", 42, 18, "center")
        self.check()
        self.heading(5, "page", 37, 24)
        self.check("title_role_alignment")

    def test_second_page_title_is_rejected_even_on_separate_rows(self):
        self.heading(6, "page", 20, 24, "center")
        self.check("invalid_spec")

    def test_single_cell_header_and_title_stay_distinct(self):
        self.heading(6, "field_group", 43, 18, "center")
        self.page["titles"][1]["range"] = "D6:E6"
        self.cell("F6").set("s", "44")
        self.page["header_ranges"] = ["F6"]
        self.check()
        self.cell("F6").set("s", "40")
        self.check("header_not_centered")

    def test_reject_overlap_invalid_bounds_and_legacy_mix(self):
        for role, span in [("page", "D6:F6"), ("table", "D5:F5"), ("table", "E6:F6"),
                           ("table", "D6:G6"), ("group", "D6:D7"), ("side", "H6"),
                           ("group", "D7:F7"), ("unknown", "D6:F6")]:
            with self.subTest(role=role, span=span):
                self.page["titles"][1] = dict(role=role, range=span, align="left")
                self.check("invalid_spec")
        self.page["titles"].pop()
        self.page["title_ranges"] = ["D6:F6"]
        self.check("invalid_spec")

    def test_independent_table_spans_and_grouped_fields_stay_in_their_blocks(self):
        item = dict(name="汇总", layer="主表", kind="report", body_range="D5:J12",
                    header_ranges=["D7:F7", "H7:J7", "D11:J11"], data_ranges=["D8:F8", "H8:J8", "D12:J12"],
                    titles=[dict(role="table", range=s, align="left") for s in ("D5:F5", "H5:J5", "D10:J10")])
        audit._validate_spec({"sheets": [item]})
        for role, span in [("table", "D5:G5"), ("group", "G6:H6"), ("field_group", "E6:I6")]:
            with self.subTest(role=role, span=span), self.assertRaises(ValueError):
                item["titles"][0] = dict(role=role, range=span, align="left")
                audit._validate_spec({"sheets": [item]})


class LayoutTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "sample"
        self.spec = example(self.path)
        self.page = self.spec["sheets"][0]
        self.file = self.path / "xl/worksheets/sheet1.xml"
        self.sheet = ET.parse(self.file)

    def cell(self, ref):
        return self.sheet.find(f".//{Q}c[@r='{ref}']")

    def set_palette(self, layer):
        rgb, header, _, _, _ = LAYERS[layer]
        self.page["layer"] = layer
        self.sheet.find(f".//{Q}tabColor").set("rgb", "FF" + rgb)
        for col in "DEF":
            self.cell(col + "5").set("s", str(header))

    def as_report(self):
        self.page.pop("table_range")
        self.page.pop("columns")
        self.page.update(kind="report", role="model", body_range="D5:F7",
                         header_ranges=["D5:F5"], data_ranges=["D6:F7"],
                         cell_types={"F6": "number", "F7": "number", "I6": "number"})

    def result(self, *, overrides=False, strict=False):
        self.sheet.write(self.file, encoding="utf-8")
        return audit.audit(self.path, self.spec, allow_style_overrides=overrides, strict_delivery=strict)

    def test_delivery_requires_real_palette_coverage(self):
        result = self.result(strict=True)
        self.assertEqual(result["summary"]["status"], "PASS", result)
        self.assertEqual(result["summary"]["palette_headers"], 3)
        self.assertEqual(result["summary"]["mode"], "delivery")
        self.assertEqual(self.result(strict=True, overrides=True)["summary"]["status"], "FAIL")
        self.as_report()
        self.page["header_ranges"] = []
        kinds = {item["type"] for item in self.result(strict=True)["violations"]}
        self.assertTrue({"missing_headers", "unclassified_body_cell"} <= kinds)

    def test_unclassified_total_and_overlap_are_rejected(self):
        self.as_report()
        self.page["data_ranges"] = ["D6:F6"]
        self.cell("D7").find(f"{Q}is/{Q}t").text = "合计"
        for col, style in zip("DEF", (66, 66, 67)):
            self.cell(col + "7").set("s", str(style))
        self.assertIn("unclassified_body_cell", {e["type"] for e in self.result(strict=True)["violations"]})
        self.page["key_total_ranges"] = ["D7:F7"]
        result = self.result(strict=True)
        self.assertEqual(result["summary"]["status"], "PASS", result)
        self.assertEqual(result["summary"]["palette_totals"], 3)
        self.page["data_ranges"] = ["D6:F7"]
        self.assertIn("invalid_spec", self.findings())

    def test_parameter_input_range_is_explicit_and_blue(self):
        self.set_palette("参数")
        self.assertIn("missing_inputs", {e["type"] for e in self.result(strict=True)["violations"]})
        self.page["input_ranges"] = []
        self.assertEqual(self.result(strict=True)["summary"]["status"], "PASS")
        self.cell("F6").set("s", "70")
        self.assertIn("undeclared_input", {e["type"] for e in self.result(strict=True)["violations"]})
        self.page["input_ranges"] = ["F6:F7"]
        self.assertIn("input_font", self.findings())
        self.cell("F7").set("s", "70")
        report = self.result(strict=True)
        self.assertEqual(report["summary"]["status"], "PASS", report)
        self.assertEqual(report["summary"]["palette_inputs"], 2)
        self.page["input_ranges"] = ["F5:F7"]
        self.assertIn("invalid_spec", self.findings())

    def test_direct_references_and_calculations_have_distinct_fonts(self):
        self.set_palette("测算")
        cell = self.cell("F6")
        formula = ET.Element(Q + "f")
        cell.insert(0, formula)
        for expr, green in [("'Sheet1'!$F$7", True), ("Sheet1!F7", True),
                            ("tblOrders[金额]", True), ("[@金额]", True),
                            ("SUM(tblOrders[金额])", False), ("Sheet1!F7*2", False),
                            ("F7", False), ("SUM(F7)", False)]:
            with self.subTest(expr=expr):
                formula.text = expr
                cell.set("s", "35" if green else "33")
                self.assertEqual(self.findings(), set())
                cell.set("s", "33" if green else "35")
                self.assertIn("formula_font", self.findings())
        self.assertTrue(audit._direct_reference("Rate", {"rate"}))
        self.assertFalse(audit._direct_reference("Rate*2", {"rate"}))

    def findings(self):
        return {e["type"] for e in self.result()["violations"]}

    def test_detail_with_real_navigation_blank_and_side_calculation(self):
        report = audit.audit(self.path, self.spec)
        self.assertEqual(report["summary"]["status"], "PASS", report)
        self.assertEqual(report["summary"]["layout_sheets"], 1)
        self.assertEqual(report["summary"]["palette_sheets"], 1)

    def test_detail_header_and_tab_for_each_layer(self):
        for layer in LAYERS:
            with self.subTest(layer=layer):
                self.set_palette(layer)
                report = self.result()
                self.assertEqual(report["summary"]["status"], "PASS", report)
                self.assertEqual(report["summary"]["palette_sheets"], 1)
                self.sheet.find(f".//{Q}tabColor").set("rgb", "FF000000")
                self.assertEqual(self.findings(), {"tab_color"})
        use_directory(self.path, self.sheet, self.page)
        for col in "DEF":
            self.cell(col + "5").set("s", "18")
        self.assertEqual(self.findings(), set())

    def test_green_tab_does_not_excuse_gray_fields_on_model_report(self):
        self.as_report()
        self.set_palette("分表")
        self.assertEqual(self.findings(), set())
        for col in "DEF":
            self.cell(col + "5").set("s", "47")
        self.assertEqual(self.findings(), {"header_fill_not_default", "header_rule"})
        report = self.result(overrides=True)
        self.assertEqual(report["summary"]["status"], "PASS", report)
        self.assertEqual(report["summary"]["palette_sheets"], 0)

    def test_all_gray_fallback_fails_every_non_gray_layer(self):
        for layer, (rgb, *_) in LAYERS.items():
            if rgb == "999999":
                continue
            with self.subTest(layer=layer):
                self.page["layer"] = layer
                self.assertEqual(self.findings(), {"tab_color", "header_fill_not_default", "header_rule"})

    def test_header_rule_missing_wrong_color_or_too_thin(self):
        self.set_palette("参数")
        for source in (0, 44, 48):  # no border, green medium, blue thin
            with self.subTest(source=source):
                change_style_component(self.path, self.cell("F5"), source)
                report = self.result()
                self.assertEqual([(e["type"], e["cell"]) for e in report["violations"]],
                                 [("header_rule", "F5")])

    def test_gray_fill_with_correct_tab_and_rule_still_fails(self):
        self.set_palette("分表")
        change_style_component(self.path, self.cell("E5"), 47, "fillId")
        self.assertEqual(self.findings(), {"header_fill_not_default"})

    def test_layered_totals_cover_label_amount_integer_and_percent(self):
        self.as_report()
        self.page.update(data_ranges=["D6:F6"], key_total_ranges=["D7:F7"])
        self.cell("D7").find(f"{Q}is/{Q}t").text = "合计"
        ET.SubElement(self.cell("E7"), Q + "v").text = "6"
        for layer, (*_, total) in LAYERS.items():
            self.set_palette(layer)
            self.page["role"] = {"主表": "summary", "校验": "check"}.get(layer, "model")
            self.cell("D7").set("s", str(total))
            self.cell("F7").set("s", str(total + 1))
            for offset, kind in ((2, "integer"), (3, "percent")):
                with self.subTest(layer=layer, kind=kind):
                    self.page["cell_types"]["E7"] = kind
                    self.cell("E7").set("s", str(total + offset))
                    report = self.result()
                    self.assertEqual(report["summary"]["status"], "PASS", report)
            with self.subTest(layer=layer, mismatch="other layer"):
                self.cell("F7").set("s", "55" if total != 54 else "67")
                self.assertEqual(self.findings(), {"total_fill", "total_rule"})

    def test_total_rule_must_be_on_top_with_the_layer_color(self):
        self.as_report()
        self.set_palette("测算")
        self.page.update(data_ranges=["D6:F6"], key_total_ranges=["D7:F7"])
        for col, style in zip("DEF", (62, 62, 63)):
            self.cell(col + "7").set("s", str(style))
        self.assertEqual(self.findings(), set())
        for source in (0, 46, 58):  # no border, gold bottom, blue top
            with self.subTest(source=source):
                change_style_component(self.path, self.cell("E7"), source)
                report = self.result()
                self.assertEqual([(e["type"], e["cell"]) for e in report["violations"]],
                                 [("total_rule", "E7")])
        self.cell("E7").set("s", "62")
        change_style_component(self.path, self.cell("E7"), 66, "fillId")
        self.assertEqual(self.findings(), {"total_fill"})

    def test_editable_input_slots_keep_blue_font_white_fill_and_fine_grid(self):
        styles = audit.Styles(ET.parse(self.path / "xl/styles.xml").getroot())
        for index, fmt in ((70, 164), (71, 167), (72, 165)):
            with self.subTest(index=index):
                style = styles.effective(index)
                self.assertEqual(style["font_color"], "0000FF")
                self.assertEqual(style["fill"], "FFFFFF")
                self.assertTrue(style["fine_box"])
                self.assertEqual(style["numFmtId"], fmt)

    def test_detail_side_heading_keeps_gray_and_shared_row_height(self):
        self.spec["sheets"][0]["titles"] = [{"role": "side", "range": "I5", "align": "left"}]
        c = self.sheet.find(f".//{Q}c[@r='I5']")
        c.set("s", "41")
        self.assertEqual(self.findings(), set())
        c.set("s", "40")
        self.assertIn("header_fill_not_default", self.findings())
        self.spec["sheets"][0]["titles"] = [{"role": "page", "range": "D5:F5", "align": "center"}]
        self.assertIn("invalid_spec", self.findings())

    def test_last_field_and_unstyled_empty_cell(self):
        self.sheet.find(f".//{Q}c[@r='F6']").set("s", "6")
        row = self.sheet.find(f".//{Q}row[@r='7']")
        row.remove(row.find(f"{Q}c[@r='E7']"))
        self.assertTrue({"data_border", "missing_data_cell"} <= self.findings())

    def test_short_data_rows(self):
        for n in (6, 7):
            self.sheet.find(f".//{Q}row[@r='{n}']").set("ht", "4")
        self.assertTrue({"detail_height", "short_data_row"} <= self.findings())

    def test_white_margin_and_exterior(self):
        self.sheet.find(f".//{Q}c[@r='G6']").set("s", "23")
        self.sheet.find(f".//{Q}col[@min='9']").set("style", "24")
        self.assertTrue({"white_frame", "gray_background"} <= self.findings())

    def test_gray_left_columns_and_double_right_margin(self):
        row = self.sheet.find(f".//{Q}row[@r='5']")
        row.insert(0, ET.Element(Q + "c", r="B5", s="24"))
        row.find(f"{Q}c[@r='H5']").set("s", "23")
        self.assertTrue({"exterior_fill", "white_frame"} <= self.findings())

    def test_missing_tenth_row_corner(self):
        row = self.sheet.find(f".//{Q}row[@r='17']")
        row.remove(row.find(f"{Q}c[@r='H17']"))
        self.assertIn("missing_frame", self.findings())

    def test_bottom_margin_is_exactly_ten_rows(self):
        data = self.sheet.find(Q + "sheetData")
        ET.SubElement(ET.SubElement(data, Q + "row", r="18"), Q + "c", r="D18", s="24")
        self.assertIn("exterior_fill", self.findings())

    def test_no_data_or_lines_in_bottom_margin(self):
        self.sheet.find(f".//{Q}c[@r='D11']").set("s", "26")
        ET.SubElement(self.sheet.find(f".//{Q}c[@r='E12']"), Q + "v").text = "1"
        self.assertIn("white_frame", self.findings())

    def test_hidden_bottom_margin(self):
        self.sheet.find(f".//{Q}row[@r='15']").set("hidden", "1")
        self.assertIn("hidden_margin", self.findings())

    def test_hidden_gray_column(self):
        self.sheet.find(f".//{Q}col[@min='1']").set("hidden", "1")
        self.assertIn("hidden_margin", self.findings())

    def test_sidebar_cannot_occupy_second_white_column(self):
        self.spec["sheets"][0]["side_ranges"] = ["H5:I7"]
        self.assertIn("invalid_spec", self.findings())

    def test_navigation_starts_after_left_margin(self):
        self.spec["sheets"][0]["navigation_ranges"] = ["C3:D3"]
        self.assertIn("invalid_spec", self.findings())

    def test_frame_must_fit_in_excel(self):
        for body in ("C5:E7", "D5:XFC7", "D5:F1048567"):
            with self.subTest(body=body), self.assertRaises(ValueError):
                audit._validate_spec({"sheets": [{"name": "汇总", "kind": "report", "layer": "主表",
                                                  "body_range": body}]})
        valid = {"name": "汇总", "kind": "report", "layer": "主表", "body_range": "D5:XFB1048566"}
        self.assertIn("汇总", audit._validate_spec({"sheets": [valid]}))

    def test_sidebar_cannot_hide_untyped_formula(self):
        self.spec["sheets"][0].pop("cell_types")
        self.assertIn("side_type_uncovered", self.findings())

    def test_sidebar_cannot_be_extended_into_table(self):
        self.spec["sheets"][0]["side_ranges"] = ["F5:I7"]
        self.assertIn("invalid_spec", self.findings())

    def test_lost_links_and_panes(self):
        root = self.sheet.getroot()
        root.remove(root.find(Q + "hyperlinks"))
        root.find(f".//{Q}pane").set("xSplit", "0")
        self.assertTrue({"missing_navigation_link", "frozen_pane"} <= self.findings())

    def test_report_blocks_need_a_spacer(self):
        spec = self.spec["sheets"][0]
        spec.pop("table_range")
        spec.pop("columns")
        spec.update(kind="report", body_range="D5:F7", data_ranges=["D6:E7", "F6:F7"])
        self.assertIn("invalid_spec", self.findings())

    def test_wrong_tab_color(self):
        self.sheet.find(f".//{Q}tabColor").set("rgb", "FF526E63")
        self.assertIn("tab_color", self.findings())

    def test_layer_numbering_and_visible_directory_threshold(self):
        names = ["主表 - 指标", "分表1 - 地区", "分表2 - 产品", "参数 - 单价", "测算 - 费用", "附表 - 底数"]
        root = ET.Element(Q + "workbook")
        sheets = ET.SubElement(root, Q + "sheets")
        for name in names:
            ET.SubElement(sheets, Q + "sheet", name=name)
        def errors():
            issues = []
            audit._audit_layers(root, {c.get("name"): {"layer": c.get("name")[:2]} for c in sheets},
                                lambda kind, *a, **k: issues.append(kind))
            return issues
        self.assertEqual(errors(), ["directory_missing"])
        sheets[-1].set("state", "hidden")
        self.assertEqual(errors(), [])
        sheets[1].set("name", "分表一-地区")
        self.assertEqual(errors(), ["layer_name"])
        sheets[1].set("name", names[1])
        sheets[-1].set("state", "visible")
        sheets.insert(0, ET.Element(Q + "sheet", name="目录"))
        self.assertEqual(errors(), [])
