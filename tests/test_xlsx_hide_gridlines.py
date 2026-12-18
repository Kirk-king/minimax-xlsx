"""Regression checks for the gridline-off delivery rule (template, helper, checks)."""
import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

SKILL = Path(__file__).resolve().parents[1]
SCRIPTS = SKILL / "scripts"
TEMPLATE = SKILL / "templates" / "minimal_xlsx"
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
Q = "{" + NS + "}"

sys.path.insert(0, str(SCRIPTS))

import ooxml_check  # noqa: E402
import xlsx_hide_gridlines as hide  # noqa: E402


def worksheet_xml(prefix: str = "") -> str:
    p = f"{prefix}:" if prefix else ""
    if prefix:
        xmlns = f'xmlns:{prefix}="{NS}"'
    else:
        xmlns = f'xmlns="{NS}"'
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<{p}worksheet {xmlns}>'
        f'<{p}dimension ref="A1:B2"/>'
        f'<{p}sheetViews><{p}sheetView tabSelected="1" workbookViewId="0">'
        f'<{p}pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        f"</{p}sheetView></{p}sheetViews>"
        f'<{p}sheetFormatPr defaultRowHeight="15"/>'
        f'<{p}sheetData><{p}row r="1"><{p}c r="A1" t="inlineStr"><{p}is><{p}t>x</{p}t></{p}is></{p}c></{p}row></{p}sheetData>'
        f"</{p}worksheet>"
    )


class HideGridlinesTextTests(unittest.TestCase):
    def test_sets_attribute_and_keeps_other_view_attributes(self):
        text = worksheet_xml()
        new_text, changed = hide.hide_gridlines_in_text(text)
        self.assertTrue(changed)
        root = ET.fromstring(new_text)
        view = root.find(f"{Q}sheetViews/{Q}sheetView")
        self.assertEqual(view.get("showGridLines"), "0")
        self.assertEqual(view.get("tabSelected"), "1")
        self.assertIsNotNone(view.find(f"{Q}pane"))

    def test_replaces_visible_value(self):
        text = worksheet_xml().replace('tabSelected="1"', 'tabSelected="1" showGridLines="1"')
        new_text, changed = hide.hide_gridlines_in_text(text)
        self.assertTrue(changed)
        self.assertIn('showGridLines="0"', new_text)
        self.assertNotIn('showGridLines="1"', new_text)

    def test_inserts_sheetviews_when_missing(self):
        text = (
            f'<worksheet xmlns="{NS}"><dimension ref="A1:B2"/>'
            '<sheetFormatPr defaultRowHeight="15"/>'
            '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c></row></sheetData>'
            "</worksheet>"
        )
        new_text, changed = hide.hide_gridlines_in_text(text)
        self.assertTrue(changed)
        root = ET.fromstring(new_text)
        children = [child.tag.rsplit("}", 1)[-1] for child in list(root)]
        self.assertIn("sheetViews", children)
        self.assertLess(children.index("sheetViews"), children.index("sheetData"))
        view = root.find(f"{Q}sheetViews/{Q}sheetView")
        self.assertEqual(view.get("showGridLines"), "0")
        self.assertEqual(view.get("workbookViewId"), "0")

    def test_empty_sheetviews_gets_a_view_child(self):
        text = f'<worksheet xmlns="{NS}"><sheetViews></sheetViews><sheetData/></worksheet>'
        new_text, changed = hide.hide_gridlines_in_text(text)
        self.assertTrue(changed)
        root = ET.fromstring(new_text)
        view = root.find(f"{Q}sheetViews/{Q}sheetView")
        self.assertIsNotNone(view)
        self.assertEqual(view.get("showGridLines"), "0")

    def test_self_closing_sheetviews_is_expanded(self):
        text = f'<worksheet xmlns="{NS}"><sheetViews/><sheetData/></worksheet>'
        new_text, changed = hide.hide_gridlines_in_text(text)
        self.assertTrue(changed)
        root = ET.fromstring(new_text)
        self.assertEqual(
            root.find(f"{Q}sheetViews/{Q}sheetView").get("showGridLines"), "0"
        )

    def test_idempotent(self):
        text = worksheet_xml()
        once, _ = hide.hide_gridlines_in_text(text)
        twice, changed = hide.hide_gridlines_in_text(once)
        self.assertFalse(changed)
        self.assertEqual(once, twice)

    def test_prefixed_worksheet_namespace_is_preserved(self):
        new_text, changed = hide.hide_gridlines_in_text(worksheet_xml("x"))
        self.assertTrue(changed)
        self.assertIn("<x:sheetView", new_text)
        root = ET.fromstring(new_text)
        view = root.find(f"{Q}sheetViews/{Q}sheetView")
        self.assertEqual(view.get("showGridLines"), "0")

    def test_every_view_in_a_multi_view_sheet_is_hidden(self):
        text = (
            f'<worksheet xmlns="{NS}"><sheetViews>'
            '<sheetView workbookViewId="0" showGridLines="1"/>'
            '<sheetView workbookViewId="1"/>'
            '</sheetViews><sheetData/></worksheet>'
        )
        new_text, changed = hide.hide_gridlines_in_text(text)
        self.assertTrue(changed)
        root = ET.fromstring(new_text)
        views = root.findall(f"{Q}sheetViews/{Q}sheetView")
        self.assertEqual(len(views), 2)
        self.assertEqual([v.get("showGridLines") for v in views], ["0", "0"])


class OoxmlCheckGridlineTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.root = self.tmp / "book"
        shutil.copytree(TEMPLATE, self.root)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def set_sheet_view(self, attrs: str):
        path = self.root / "xl" / "worksheets" / "sheet1.xml"
        text = path.read_text(encoding="utf-8")
        text = text.replace('tabSelected="1" showGridLines="0"', f'tabSelected="1" {attrs}')
        path.write_text(text, encoding="utf-8")

    def gridline_errors(self, *, allow=False):
        result = ooxml_check.run_checks(self.root, allow_gridlines=allow)
        return [e for e in result["errors"] if e["type"] == "gridlines_visible"]

    def test_template_passes(self):
        self.assertEqual(self.gridline_errors(), [])

    def test_visible_gridlines_fail(self):
        self.set_sheet_view('showGridLines="1"')
        errors = self.gridline_errors()
        self.assertEqual(len(errors), 1)
        self.assertIn("Sheet1", errors[0]["message"])

    def test_missing_sheetviews_fail(self):
        path = self.root / "xl" / "worksheets" / "sheet1.xml"
        text = path.read_text(encoding="utf-8")
        start = text.index("<sheetViews>")
        end = text.index("</sheetViews>") + len("</sheetViews>")
        path.write_text(text[:start] + text[end:], encoding="utf-8")
        self.assertTrue(self.gridline_errors())

    def test_allow_gridlines_escape_hatch(self):
        self.set_sheet_view('showGridLines="1"')
        self.assertEqual(self.gridline_errors(allow=True), [])

    def test_chartsheet_is_not_checked_for_gridlines(self):
        chartsheets = self.root / "xl" / "chartsheets"
        chartsheets.mkdir()
        (chartsheets / "sheet1.xml").write_text(
            f'<chartsheet xmlns="{NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>',
            encoding="utf-8",
        )
        workbook = self.root / "xl" / "workbook.xml"
        workbook.write_text(
            workbook.read_text(encoding="utf-8").replace(
                "</sheets>", '<sheet name="Chart1" sheetId="3" r:id="rId5"/></sheets>'
            ),
            encoding="utf-8",
        )
        rels = self.root / "xl" / "_rels" / "workbook.xml.rels"
        rels.write_text(
            rels.read_text(encoding="utf-8").replace(
                "</Relationships>",
                '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/'
                'officeDocument/2006/relationships/chartsheet" '
                'Target="chartsheets/sheet1.xml"/></Relationships>',
            ),
            encoding="utf-8",
        )
        self.assertEqual(self.gridline_errors(), [])


class CliTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.root = self.tmp / "book"
        shutil.copytree(TEMPLATE, self.root)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_helper_cli_and_pack_gate(self):
        sheet = self.root / "xl" / "worksheets" / "sheet1.xml"
        original = sheet.read_text(encoding="utf-8")
        sheet.write_text(original.replace('showGridLines="0"', 'showGridLines="1"'), encoding="utf-8")
        out = self.tmp / "out.xlsx"

        pack = subprocess.run(
            [sys.executable, str(SCRIPTS / "xlsx_pack.py"), str(self.root), str(out)],
            capture_output=True,
            text=True,
        )
        self.assertNotEqual(pack.returncode, 0)
        self.assertIn("--allow-gridlines", pack.stderr)

        helper = subprocess.run(
            [sys.executable, str(SCRIPTS / "xlsx_hide_gridlines.py"), str(self.root)],
            capture_output=True,
            text=True,
        )
        self.assertEqual(helper.returncode, 0, helper.stderr)
        self.assertIn('showGridLines="0"', sheet.read_text(encoding="utf-8"))

        pack = subprocess.run(
            [sys.executable, str(SCRIPTS / "xlsx_pack.py"), str(self.root), str(out)],
            capture_output=True,
            text=True,
        )
        self.assertEqual(pack.returncode, 0, pack.stderr)
        self.assertTrue(out.is_file())

        check = subprocess.run(
            [sys.executable, str(SCRIPTS / "ooxml_check.py"), str(out), "--json"],
            capture_output=True,
            text=True,
        )
        self.assertEqual(check.returncode, 0, check.stdout + check.stderr)
        self.assertNotIn("gridlines_visible", check.stdout)


if __name__ == "__main__":
    unittest.main()
