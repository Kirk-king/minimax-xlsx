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

    def test_hidden_input_messages_and_error_alerts_are_preserved(self):
        group = _group(self.root)
        attrs = dict(type="list", sqref="F6:F7", showInputMessage="0", prompt="原说明",
                     showErrorMessage="1", errorTitle="检查取值", error="请从列表选择")
        dv = ET.SubElement(group, Q+"dataValidation", **attrs)
        ET.SubElement(dv, Q+"formula1").text = '"A,B"'
        ET.SubElement(group, Q+"dataValidation", type="whole", sqref="E6:E7",
                      showInputMessage="true", error="请输入整数", showErrorMessage="1")
        self.write()
        self.add()
        self.assertEqual(self.report()["summary"]["status"], "PASS")
        rule = self.root.find(".//"+Q+"dataValidation[@sqref='F6:F7']")
        self.assertEqual(dict(rule.attrib), attrs)
        self.assertEqual(rule.findtext(Q+"formula1"), '"A,B"')

    def test_message_on_one_detail_cell_blocks_generation_without_overwriting(self):
        ET.SubElement(_group(self.root), Q+"dataValidation", type="decimal", sqref="F7",
                      showInputMessage="1", prompt=self.page["header_prompts"]["F5"])
        self.write()
        before = self.path.read_bytes()
        with self.assertRaisesRegex(ValueError, "F7"):
            self.add()
        self.assertEqual(self.path.read_bytes(), before)
        self.assertIn(("non_header_prompt", "F7"),
                      [(e["type"], e.get("cell")) for e in self.report()["violations"]])

    def test_large_or_multi_area_rules_even_without_header_spec(self):
        self.page.pop("required_prompts")
        self.page.pop("header_prompts")
        rule = ET.SubElement(_group(self.root), Q+"dataValidation", showInputMessage="true", promptTitle="金额")
        for raw, ref in [("$F$5:$F$1048576", "F6"), ("D5 $E$7", "E7"), ("D3", "D3")]:
            with self.subTest(raw=raw):
                rule.set("sqref", raw)
                self.write()
                self.assertEqual([(e["type"], e.get("cell")) for e in self.report()["violations"]],
                                 [("non_header_prompt", ref)])

    def test_x14_selection_message_with_empty_prompt_plan(self):
        self.page.update(required_prompts=[], header_prompts={})
        ext = ET.SubElement(ET.SubElement(self.root, Q+"extLst"), Q+"ext", uri="test")
        group = ET.SubElement(ext, audit.X14+"dataValidations", count="1")
        rule = ET.SubElement(group, audit.X14+"dataValidation", showInputMessage="1", prompt="说明")
        ET.SubElement(rule, audit.XM+"sqref").text = "D5 $E$6:$E$7"
        self.write()
        self.assertEqual([(e["type"], e.get("cell")) for e in self.report()["violations"]],
                         [("non_header_prompt", "E6")])
        rule.set("showInputMessage", "0")
        self.write()
        self.assertEqual(self.report()["summary"]["status"], "PASS")

    def test_report_total_and_parameter_input_are_silent(self):
        self.page.pop("table_range")
        self.page.pop("columns")
        self.page.update(kind="report", layer="参数", body_range="D5:F7", header_ranges=["D5:F5"],
                         data_ranges=["D6:F6"], input_ranges=["F6"], key_total_ranges=["D7:F7"])
        group = _group(self.root)
        ET.SubElement(group, Q+"dataValidation", sqref="F6 F7", showInputMessage="1", prompt="金额")
        self.write()
        self.assertEqual([e["cell"] for e in self.report()["violations"] if e["type"] == "non_header_prompt"],
                         ["F6", "F7"])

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
