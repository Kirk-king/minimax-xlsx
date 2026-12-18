"""Exercise the shipped skeleton as a real C5 detail table, including an empty field."""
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


def example(target):
    shutil.copytree(ROOT / "templates/minimal_xlsx", target)
    path = target / "xl/worksheets/sheet1.xml"
    sheet = ET.parse(path)
    data = sheet.find(Q + "sheetData")
    bottom = data[-1]
    bottom.set("r", "8")
    for c in bottom:
        c.set("r", c.get("r")[0] + "8")
    for n in (6, 7):
        row = ET.Element(Q + "row", r=str(n))
        data.insert(n-1, row)
        for col, style in zip("BCDEF", [24, 26, 26, 27, 24]):
            c = ET.SubElement(row, Q + "c", r=f"{col}{n}", s=str(style))
            if col == "C" or (col == "D" and n == 6):
                c.set("t", "inlineStr")
                ET.SubElement(ET.SubElement(c, Q + "is"), Q + "t").text = f"00{n}" if col == "C" else "仓储"
            elif col == "E":
                ET.SubElement(c, Q + "v").text = str(n)
    for row, ref, text in [(3, "C3", "查看说明"), (5, "G5", "金额"), (6, "G6", "合计"), (7, "G7", "返回")]:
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
    c = ET.SubElement(data[5], Q + "c", r="H6", s=str(len(xfs)-1))
    ET.SubElement(c, Q + "f").text = "SUM(E6:E7)"
    ET.SubElement(c, Q + "v").text = "13"
    sheet.find(Q + "autoFilter").set("ref", "C5:E7")
    links = ET.Element(Q + "hyperlinks")
    ET.SubElement(links, Q + "hyperlink", ref="C3", location="'Sheet1'!G5")
    ET.SubElement(links, Q + "hyperlink", ref="G7", location="'Sheet1'!C5")
    sheet.getroot().insert(len(sheet.getroot())-1, links)
    sheet.write(path, encoding="utf-8", xml_declaration=True)
    wb = target / "xl/workbook.xml"
    wb.write_text(wb.read_text(encoding="utf-8").replace("$E$5", "$E$7"), encoding="utf-8")
    return {"sheets": [{"name": "Sheet1", "kind": "detail", "layer": "附表", "table_range": "C5:E7",
                        "columns": {"C": {"type": "text", "header": "编号"}, "D": {"type": "text", "header": "项目"},
                                    "E": {"type": "number", "header": "金额（元）"}},
                        "navigation_ranges": ["C3"], "side_ranges": ["G5:H7"], "cell_types": {"H6": "number"}}]}


class LayoutTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "sample"
        self.spec = example(self.path)
        self.file = self.path / "xl/worksheets/sheet1.xml"
        self.sheet = ET.parse(self.file)

    def findings(self):
        self.sheet.write(self.file, encoding="utf-8")
        return {e["type"] for e in audit.audit(self.path, self.spec)["violations"]}

    def test_detail_with_real_navigation_blank_and_side_calculation(self):
        report = audit.audit(self.path, self.spec)
        self.assertEqual(report["summary"]["status"], "PASS", report)
        self.assertEqual(report["summary"]["layout_sheets"], 1)

    def test_last_field_and_unstyled_empty_cell(self):
        self.sheet.find(f".//{Q}c[@r='E6']").set("s", "6")
        row = self.sheet.find(f".//{Q}row[@r='7']")
        row.remove(row.find(f"{Q}c[@r='D7']"))
        self.assertTrue({"data_border", "missing_data_cell"} <= self.findings())

    def test_short_data_rows(self):
        for n in (6, 7):
            self.sheet.find(f".//{Q}row[@r='{n}']").set("ht", "4")
        self.assertTrue({"detail_height", "short_data_row"} <= self.findings())

    def test_white_margin_and_exterior(self):
        self.sheet.find(f".//{Q}c[@r='F6']").set("s", "23")
        self.sheet.find(f".//{Q}col[@min='7']").set("style", "24")
        self.assertTrue({"white_frame", "gray_background"} <= self.findings())

    def test_sidebar_cannot_hide_untyped_formula(self):
        self.spec["sheets"][0].pop("cell_types")
        self.assertIn("side_type_uncovered", self.findings())

    def test_sidebar_cannot_be_extended_into_table(self):
        self.spec["sheets"][0]["side_ranges"] = ["E5:H7"]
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
        spec.update(kind="report", body_range="C5:E7", data_ranges=["C6:D7", "E6:E7"])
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
