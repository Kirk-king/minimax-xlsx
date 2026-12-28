"""Check input messages, existing validation rules and full definitions."""
from pathlib import Path
import sys
import tempfile
import unittest
from lxml import etree as ET

if __package__:
    from .test_page_layout import Q, ROOT, example
else:
    from test_page_layout import Q, ROOT, example

sys.path.insert(0, str(ROOT / "scripts"))
import style_audit as audit
from xlsx_add_prompts import add_prompts, _group


class PromptTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.pkg = Path(tmp.name) / "draft"
        self.spec = example(self.pkg)
        self.page = self.spec["sheets"][0]
        self.path = self.pkg / "xl/worksheets/sheet1.xml"
        self.root = ET.parse(str(self.path)).getroot()
        self.page.update(header_prompts={"F5": "实付金额扣除退款。"}, required_prompts=["F5"])

    def write(self):
        ET.ElementTree(self.root).write(str(self.path), encoding="utf-8")

    def add(self):
        result = add_prompts(self.pkg, self.spec)
        self.root = ET.parse(str(self.path)).getroot()
        return result

    def report(self):
        return audit.audit(self.pkg, self.spec, strict_delivery=True)

    def test_delivery_and_idempotence(self):
        self.assertIn("prompt_missing", [v["type"] for v in self.report()["violations"]])
        self.add()
        before = self.path.read_bytes()
        self.assertEqual(self.add()["written"], 0)
        self.assertEqual(self.path.read_bytes(), before)
        self.assertEqual(self.report()["summary"]["prompts_verified"], 1)
        self.assertEqual(self.report()["summary"]["status"], "PASS")
        self.assertFalse(list(self.pkg.rglob("*.vml")))
        rule = self.root.find(".//" + Q + "dataValidation")
        self.assertEqual(rule.get("type"), "none")
        rule.set("showInputMessage", "0")
        self.write()
        self.assertIn("prompt_hidden", [v["type"] for v in self.report()["violations"]])

    def test_target_and_limits(self):
        for ref, text in [("F7", "数据行"), ("F5", " "), ("F5", "甲"*256), ("F5", "金额（元）"),
                          ("D3", "导航"), ("F5", "😀"*128), ("F5:F6", "跨多格")]:
            self.page.update(header_prompts={ref: text}, required_prompts=[])
            with self.subTest(ref=ref), self.assertRaises(ValueError):
                self.add()
        self.page.update(header_prompts={}, required_prompts=["F5"])
        with self.assertRaises(ValueError):
            self.add()

    def test_preserve_single_cell_list(self):
        group = _group(self.root)
        dv = ET.SubElement(group, Q+"dataValidation", type="list", sqref="F5", showErrorMessage="1")
        ET.SubElement(dv, Q+"formula1").text = '"A,B"'
        self.write()
        self.add()
        rule = self.root.find(".//"+Q+"dataValidation")
        self.assertEqual((rule.get("type"), rule.get("showErrorMessage"), rule.findtext(Q+"formula1")),
                         ("list", "1", '"A,B"'))
        self.assertEqual(self.report()["summary"]["prompts_verified"], 1)

    def test_conflicts_do_not_change_package(self):
        group = _group(self.root)
        rule = ET.SubElement(group, Q+"dataValidation", type="decimal")
        for attrs in (dict(sqref="F5:F200"), dict(sqref="D5 E5 $F$5"), dict(sqref="F5", prompt="原说明")):
            rule.attrib.update(attrs)
            self.write()
            before = self.path.read_bytes()
            with self.assertRaises(ValueError):
                self.add()
            self.assertEqual(before, self.path.read_bytes())

    def test_no_new_hyperlinks_or_side_text(self):
        paths = [dict(h.attrib) for h in self.root.iter(Q + "hyperlink")]
        cells = [ET.tostring(c) for c in self.root.iter(Q + "c")]
        self.add()
        self.assertEqual(paths, [dict(h.attrib) for h in self.root.iter(Q + "hyperlink")])
        self.assertEqual(cells, [ET.tostring(c) for c in self.root.iter(Q + "c")])

    def test_message_content_mismatch(self):
        self.add()
        self.root.find(".//" + Q + "dataValidation").set("prompt", "实付")
        self.write()
        self.assertIn("prompt_mismatch", [v["type"] for v in self.report()["violations"]])

    def test_never_redirect_a_header(self):
        links = self.root.find(Q+"hyperlinks")
        ET.SubElement(links, Q+"hyperlink", ref="F5", location="Sheet1!D5")
        self.write()
        before = self.path.read_bytes()
        with self.assertRaisesRegex(ValueError, "hyperlink"):
            self.add()
        self.assertEqual(before, self.path.read_bytes())

    def test_long_message_not_truncated(self):
        self.page["header_prompts"]["F5"] = "结算金额" * 12
        self.add()
        self.assertEqual(self.root.find(".//" + Q + "dataValidation").get("prompt"), "结算金额" * 12)
        self.assertIn("prompt_length", [v["type"] for v in self.report()["warnings"]])
