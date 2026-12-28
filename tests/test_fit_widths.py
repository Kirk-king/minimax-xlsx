"""Exercise the static width command with packaged workbooks, without Excel."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile

if __package__:
    from .test_page_layout import Q, ROOT, example
else:
    from test_page_layout import Q, ROOT, example

SHEET = "xl/worksheets/sheet1.xml"
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))
import column_widths as cw
import xlsx_fit_widths as edit


def cell(root, ref):
    return root.find(f".//{Q}c[@r='{ref}']")


def widths(sheet):
    return [float(next(c.get("width") for c in sheet.find(Q + "cols")
                       if int(c.get("min")) <= i <= int(c.get("max")))) for i in range(1, 10)]


class WidthTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.base = Path(tmp.name)
        self.pkg = self.base / "package"
        self.spec = example(self.pkg)
        self.page = self.spec["sheets"][0]
        self.sheet = ET.parse(self.pkg / SHEET).getroot()
        side = cell(self.sheet, "I6")
        side.set("s", "23")
        side[:] = []
        self.page["cell_types"] = {}
        self.draft = self.base / "draft.xlsx"
        self.output = self.base / "fitted.xlsx"

    def pack(self):
        ET.ElementTree(self.sheet).write(self.pkg / SHEET, encoding="utf-8")
        self.draft.with_suffix(".json").write_text(json.dumps(self.spec), encoding="utf-8")
        for tool, args in (("xlsx_hide_gridlines.py", []), ("xlsx_pack.py", [self.draft])):
            subprocess.run([sys.executable, "-B", SCRIPTS / tool, self.pkg, *args],
                           check=True, capture_output=True, timeout=20)

    def fit(self, source, target=None, *, success=True):
        cmd = [sys.executable, "-B", SCRIPTS / "xlsx_fit_widths.py", source, "--spec",
               source.with_suffix(".json"), "--engine", "static", "--json"]
        if target:
            cmd.extend(["--output", target, "--out-spec", target.with_suffix(".json")])
        result = subprocess.run(cmd, capture_output=True, timeout=30)
        if not success:
            self.assertNotEqual(result.returncode, 0, result.stdout)
            return
        self.assertEqual(result.returncode, 0, (result.stdout, result.stderr))
        self.assertIs(json.loads(result.stdout)["summary"]["excel_verified"], False)
        with ZipFile(target or source) as z:
            return ET.fromstring(z.read(SHEET))

    def test_negative_cached_amount_splits_only_the_required_column(self):
        cell(self.sheet, "D6").find(f"{Q}is/{Q}t").text = "####"
        cell(self.sheet, "I5").find(f"{Q}is/{Q}t").text = "右侧说明" * 12
        c = cell(self.sheet, "F7")
        c.set("s", "33")
        c.insert(0, ET.Element(Q + "f"))
        c.find(Q + "f").text = "-9876543210987.65"
        c.find(Q + "v").text = "-9876543210987.65"
        self.page["width_padding"] = 3
        self.pack()
        original = self.draft.read_bytes()
        self.fit(self.draft, success=False)
        fitted = self.fit(self.draft, self.output)
        self.assertEqual(self.draft.read_bytes(), original)
        before, after = widths(self.sheet), widths(fitted)
        self.assertGreaterEqual(after[5], len("-9,876,543,210,987.65") + 3)
        self.assertEqual(after[:5] + after[6:], before[:5] + before[6:])
        self.assertTrue(all(c.get("style") == "23" for c in fitted.find(Q + "cols")))
        c = cell(fitted, "F7")
        self.assertEqual((c.get("s"), c.findtext(Q + "f"), c.findtext(Q + "v")),
                         ("33", "-9876543210987.65", "-9876543210987.65"))
        with ZipFile(self.output) as z:
            styles = ET.fromstring(z.read("xl/styles.xml"))
        xf = styles.find(Q + "cellXfs")[33]
        self.assertEqual(xf.get("numFmtId"), "164")
        self.assertEqual(styles.find(f".//{Q}numFmt[@numFmtId='164']").get("formatCode"), "#,##0.00")
        self.assertNotIn(xf.find(Q + "alignment").get("shrinkToFit"), ("1", "true"))
        self.assertEqual(styles.find(Q + "fonts")[int(xf.get("fontId"))].find(Q + "sz").get("val"), "11")
        self.fit(self.output)
        twice = self.fit(self.output, self.base / "again.xlsx")
        self.assertEqual(widths(twice), after)

    def test_month_group_allows_for_the_filter_button(self):
        label = "一月仓储服务结算金额（元）"
        self.page.update(width_groups=[["E", "F"]], width_roles={"E": "amount", "F": "amount"})
        self.page["columns"]["E"] = {"type": "number", "header": label}
        cell(self.sheet, "E5").find(f"{Q}is/{Q}t").text = label
        for ref in ("E6", "E7"):
            c = cell(self.sheet, ref)
            c.clear()
            c.attrib.update(r=ref, s="27")
            ET.SubElement(c, Q + "v").text = "1"
        self.pack()
        filtered = widths(self.fit(self.draft, self.output))
        self.assertEqual(filtered[4], filtered[5])
        self.sheet.remove(self.sheet.find(Q + "autoFilter"))
        self.sheet.find(f".//{Q}row[@r='5']").set("ht", "18")
        self.pack()
        plain = widths(self.fit(self.draft, self.base / "plain.xlsx"))
        self.assertGreater(filtered[4], plain[4])
        self.assertGreaterEqual(plain[4], 2 * len(label))

    def test_bold_total_crosses_page_threshold_without_restyling_shared_title(self):
        self.page.pop("table_range")
        self.page.pop("columns")
        self.page.update(kind="report", layer="主表", body_range="D5:F8", header_ranges=["D6:F6"],
                         titles=[dict(role="page", range="D5:F5", align="center")],
                         data_ranges=["D7:F7"], key_total_ranges=["D8:F8"],
                         cell_types={"F7": "number", "F8": "number"})
        self.sheet.find(f".//{Q}tabColor").set("rgb", "FF526E63")
        self.sheet.remove(self.sheet.find(Q + "autoFilter"))
        # Before fitting: 18 + 132 + 18 characters = 1,176 px.
        cols = self.sheet.find(Q + "cols")
        cols.remove(cols[2])
        for n, width in enumerate((18, 132, 18), 4):
            cols.insert(n-2, ET.Element(Q + "col", min=str(n), max=str(n), width=str(width),
                                        style="23", customWidth="1"))
        data = self.sheet.find(Q + "sheetData")
        row = ET.SubElement(data, Q + "row", r="18", ht="12", customHeight="1")
        for col in "CDEFGH":
            ET.SubElement(row, Q + "c", r=col + "18", s="24")
        for y, height, styles, labels in [(5, 24, (20, 20, 20), ("月度仓储服务费用及结算差额汇总", "", "")),
                                           (6, 18, (44, 44, 44), ("月份", "仓库", "金额")),
                                           (8, 16, (54, 54, 55), ("合计", "", ""))]:
            data[y-1].attrib.update(ht=str(height), customHeight="1")
            for col, style, label in zip("DEF", styles, labels):
                c = cell(self.sheet, col + str(y))
                c.clear()
                c.attrib.update(r=col + str(y), s=str(style))
                if label:
                    c.set("t", "inlineStr")
                    ET.SubElement(ET.SubElement(c, Q + "is"), Q + "t").text = label
        total = cell(self.sheet, "F8")
        ET.SubElement(total, Q + "f").text = "F7*1000000000000"
        ET.SubElement(total, Q + "v").text = "7000000000000"
        book = self.pkg / "xl/workbook.xml"
        book.write_text(book.read_text(encoding="utf-8").replace("$F$7", "$F$8"), encoding="utf-8")
        self.pack()
        sheet = self.fit(self.draft, self.output)
        self.assertEqual(widths(sheet)[3:5], [18, 132])
        self.assertGreater(sum(widths(sheet)[3:6]) * 7, 1200)
        item = json.loads(self.output.with_suffix(".json").read_text(encoding="utf-8"))["sheets"][0]
        self.assertEqual(item["titles"][0]["align"], "left")
        with ZipFile(self.output) as z:
            xfs = ET.fromstring(z.read("xl/styles.xml")).find(Q + "cellXfs")
        self.assertEqual(xfs[20].find(Q + "alignment").get("horizontal"), "centerContinuous")
        for col in "DEF":
            xf = xfs[int(cell(sheet, col + "5").get("s"))]
            self.assertEqual(xf.find(Q + "alignment").get("horizontal"), "left")
        self.assertEqual(xfs[int(cell(sheet, "F8").get("s"))].get("numFmtId"), "164")
        self.fit(self.output)

    def test_reject_invalid_padding_and_source_overwrite(self):
        self.pack()
        original = self.draft.read_bytes()
        self.fit(self.draft, self.draft, success=False)
        self.assertEqual(self.draft.read_bytes(), original)
        self.page["width_padding"] = -1
        self.pack()
        self.fit(self.draft, self.output, success=False)
        self.assertFalse(self.output.exists())
        self.assertFalse(self.output.with_suffix(".json").exists())

    def test_negative_date_is_not_a_width_problem(self):
        self.page["columns"]["F"]["type"] = "date"
        for ref in ("F6", "F7"):
            cell(self.sheet, ref).set("s", "30")
        cell(self.sheet, "F6").find(Q + "v").text = "-1"
        self.pack()
        self.fit(self.draft, success=False)

    def test_static_review_for_uncached_formula_and_interrupted_verification(self):
        c = cell(self.sheet, "F6")
        c.set("s", "33")
        c.remove(c.find(Q + "v"))
        ET.SubElement(c, Q + "f").text = "F7*10000000000"
        self.pack()
        report = edit.run(self.draft, self.spec, engine="static")["summary"]
        self.assertEqual((report["status"], report["uncached"], report["excel_verified"]), ("REVIEW", 1, False))
        ET.SubElement(c, Q + "v").text = "7"
        self.pack()
        with patch.object(edit.excel_width_probe, "probe", return_value={
                "available": False, "sheets": {}, "reason": "timed out", "failed": True}):
            self.assertEqual(edit.run(self.draft, self.spec)["summary"]["status"], "REVIEW")
            with self.assertRaisesRegex(ValueError, "timed out"):
                edit.run(self.draft, self.spec, engine="excel")

    def test_high_risk_streams_width_plan_without_repacking(self):
        cell(self.sheet, "F6").find(Q + "v").text = "9999999999999"
        self.pack()
        with patch.object(edit.xlsx_reader, "HIGH_RISK_FILE_BYTES", 1), patch.object(
                edit.excel_width_probe, "probe", side_effect=AssertionError("Excel started")):
            report = edit.run(self.draft, self.spec, self.output, self.output.with_suffix(".json"))
        self.assertEqual(report["summary"]["status"], "REVIEW")
        self.assertIn("F", report["passes"][0]["sheets"]["Sheet1"]["changes"])
        self.assertFalse(self.output.exists())

    def test_strict_audit_enforces_the_same_static_widths(self):
        cell(self.sheet, "F6").find(Q + "v").text = "-1234567890123.45"
        self.pack()
        audit = edit.audit.audit
        report = audit(self.draft, self.spec, strict_delivery=True)
        self.assertEqual([v["type"] for v in report["violations"]], ["column_too_narrow"])
        self.assertEqual(report["summary"]["width_numeric_cells"], 2)
        self.assertEqual(audit(self.draft, self.spec)["summary"]["width_sheets"], 0)
        self.fit(self.draft, self.output)
        self.assertEqual(audit(self.output, self.spec, strict_delivery=True)["summary"]["status"], "PASS")

    def test_invalid_roles_and_groups(self):
        for options in ({"width_roles": {"I": "amount"}}, {"width_roles": {"F": "date"}},
                        {"width_groups": [["D", "E"], ["E", "F"]]}, {"width_groups": [["F", "F"]]}):
            with self.subTest(options=options), self.assertRaises(ValueError):
                edit.audit._validate_spec({"sheets": [dict(self.page, **options)]})


class CalculationTests(unittest.TestCase):
    def test_display_format_and_rounding(self):
        for raw, kind, fmt, text in [
            ("-12345.6", "number", '[$¥-804]#,##0.00;[Red]([$¥-804]#,##0.00)', "(¥12,345.60)"),
            ("999.995", "number", "#,##0.00", "1,000.00"),
            ("-1.23456", "percent", "0.00%", "-123.46%"),
            ("1E+35", "number", "0.00", "1" + "0" * 35 + ".00"),
        ]:
            self.assertEqual(cw.numeric_text(raw, kind, fmt)[0], text)

    def plan(self, cols, **options):
        spec = dict(name="Test", width_padding=2, header_ranges=[(4, 5, 8, 5)],
                    cell_types={}, data_ranges=[(4, 6, 8, 12)], key_total_ranges=[], **options)
        return cw.WidthPlan(spec, cols, {col+"5" for col in cols}, set())

    def test_monthly_amounts_group_with_independent_outlier(self):
        def groups(**opts):
            p = self.plan({"D": 16, "E": 22, "F": 18, "G": 42, "H": 19}, **opts)
            for x, col in enumerate("DEFGH", 4):
                label = f"{x-3}月" + ("成本" if col == "H" else "收入")
                p.add(col + "5", col, x, 5, label, "inlineStr", False, {})
                p.minimum(col, "number", col + "6")
            return p.finish()["changes"]
        changes = groups()
        self.assertEqual({c: v["required"] for c, v in changes.items()}, {"D": 22, "F": 22})
        self.assertFalse(groups(width_groups=[]))

    def test_minimum_widths_and_recalculated_peaks(self):
        for kind, base in (("year", 8), ("index", 8), ("integer", 14), ("date", 14),
                           ("datetime", 20), ("percent", 12), ("number", 16)):
            p = self.plan({"D": 4})
            p.minimum("D", kind, "D6")
            self.assertEqual(p.finish()["changes"]["D"]["required"], base)
        p = self.plan({"D": 4, "E": 4}, width_roles={"D": "unit_price"})
        p.minimum("D", "number", "D6")
        p.minimum("E", "number", "E6", -1_000_000_000)
        p.add_excel({"peaks": {"D": dict(ref="D3", text="0"*30, size=11, bold=True)}})
        self.assertEqual([v["required"] for v in p.finish()["changes"].values()], [14, 20])

    def test_model_padding_and_explicit_override(self):
        page = dict(name="test", layer="测算", kind="report", body_range="D5:G10")
        for options, expected in (({}, 3), (dict(width_padding=2), 2)):
            validated = edit.audit._validate_spec({"sheets": [dict(page, **options)]})
            self.assertEqual(validated["test"]["width_padding"], expected)
