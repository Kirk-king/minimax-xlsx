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
        self.assertNotIn("promptTitle", rule.attrib)
        self.assertEqual(rule.get("prompt"), self.page["header_prompts"]["F5"])
        rule.set("showInputMessage", "0")
        self.write()
        self.assertIn("prompt_hidden", [v["type"] for v in self.report()["violations"]])

    def test_matching_legacy_title_is_removed_without_touching_the_rule(self):
        body = self.page["header_prompts"]["F5"]
        group = _group(self.root)
        dv = ET.SubElement(group, Q+"dataValidation", type="list", sqref="F5", showInputMessage="true",
                           promptTitle="金额（元）", prompt=body, showErrorMessage="1",
                           errorTitle="取值范围", error="请选择列表中的值", showDropDown="0")
        ET.SubElement(dv, Q+"formula1").text = '"A,B"'
        attrs = dict(dv.attrib)
        del attrs["promptTitle"]
        self.write()
        before = self.report()
        self.assertIn("prompt_title", [v["type"] for v in before["violations"]])
        self.assertEqual(before["summary"]["prompts_verified"], 0)
        self.assertEqual(self.add()["written"], 1)
        actual = self.root.find(".//"+Q+"dataValidation")
        self.assertEqual(dict(actual.attrib), attrs)
        self.assertEqual(actual.findtext(Q+"formula1"), '"A,B"')
        self.assertEqual(self.add()["written"], 0)
        self.assertEqual(self.report()["summary"]["status"], "PASS")

    def test_preserve_different_or_disabled_messages(self):
        body = self.page["header_prompts"]["F5"]
        rule = ET.SubElement(_group(self.root), Q+"dataValidation", sqref="F5")
        for title, text, enabled in [("人工提示", body, "1"), ("金额（元）", "原有说明", "1"),
                                     ("金额（元）", body, "0"), ("", body, "0")]:
            with self.subTest(title=title, text=text, enabled=enabled):
                rule.attrib.update(dict(promptTitle=title, prompt=text, showInputMessage=enabled))
                self.write()
                before = self.path.read_bytes()
                with self.assertRaisesRegex(ValueError, "retained"):
                    self.add()
                self.assertEqual(self.path.read_bytes(), before)

    def test_no_blank_lines_or_repeated_label_in_message(self):
        before = self.path.read_bytes()
        for body in ["\n已扣退款。", "已扣退款。\n", "已扣退款。\n　\n不含税。", "金额（元）\n已扣退款。",
                     "金额（元）：已扣退款。", "金额: 已扣退款。", "金额（元）  - 已扣退款。"]:
            with self.subTest(body=body):
                self.page["header_prompts"]["F5"] = body
                with self.assertRaises(ValueError):
                    self.add()
                self.assertEqual(self.path.read_bytes(), before)

    def test_audit_detects_repeated_label_or_blank_line_in_actual_body(self):
        self.add()
        dv = self.root.find(".//"+Q+"dataValidation")
        for body in ["金额（元）\n已扣退款。", "已扣退款。\n\n不含税。", " \n已扣退款。"]:
            with self.subTest(body=body):
                dv.set("prompt", body)
                self.write()
                result = self.report()
                self.assertIn("prompt_body", [v["type"] for v in result["violations"]])
                self.assertEqual(result["summary"]["prompts_verified"], 0)

    def test_header_is_not_limited_by_unused_input_title(self):
        label = "Long field label exceeding thirty-two characters"
        self.page["columns"]["F"]["header"] = label
        cell = self.root.find(".//"+Q+"c[@r='F5']")
        cell.clear()
        cell.attrib.update(dict(r="F5", s="47", t="inlineStr"))
        ET.SubElement(ET.SubElement(cell, Q+"is"), Q+"t").text = label
        self.write()
        self.add()
        self.assertNotIn("promptTitle", self.root.find(".//"+Q+"dataValidation").attrib)
        self.assertEqual(self.report()["summary"]["prompts_verified"], 1)

    def test_empty_title_attribute_is_normalized_once(self):
        ET.SubElement(_group(self.root), Q+"dataValidation", sqref="F5", showInputMessage="1",
                      promptTitle="", prompt=self.page["header_prompts"]["F5"])
        self.write()
        self.assertEqual(self.add()["written"], 1)
        self.assertNotIn("promptTitle", self.root.find(".//"+Q+"dataValidation").attrib)
        self.assertEqual(self.add()["written"], 0)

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
                expected = [("non_header_prompt", ref)]
                if raw.startswith("D5 "):
                    expected.append(("unexpected_header_prompt", "D5"))
                self.assertCountEqual([(e["type"], e.get("cell")) for e in self.report()["violations"]], expected)

    def test_x14_selection_message_with_empty_prompt_plan(self):
        self.page.update(required_prompts=[], header_prompts={})
        ext = ET.SubElement(ET.SubElement(self.root, Q+"extLst"), Q+"ext", uri="test")
        group = ET.SubElement(ext, audit.X14+"dataValidations", count="1")
        rule = ET.SubElement(group, audit.X14+"dataValidation", showInputMessage="1", prompt="说明")
        ET.SubElement(rule, audit.XM+"sqref").text = "D5 $E$6:$E$7"
        self.write()
        self.assertCountEqual([(e["type"], e.get("cell")) for e in self.report()["violations"]],
                              [("non_header_prompt", "E6"), ("unexpected_header_prompt", "D5")])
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

    def test_long_message_blocked_without_modifying_original(self):
        before = self.path.read_bytes()
        for body in ("甲"*31, "a"*61, "第一句\n第二句\n第三句"):
            self.page["header_prompts"]["F5"] = body
            with self.subTest(body=body), self.assertRaisesRegex(ValueError, "side_definitions"):
                self.add()
            self.assertEqual(self.path.read_bytes(), before)

    def test_existing_long_prompt_requires_side_text_in_delivery_only(self):
        text = "结算金额" * 12
        self.page["header_prompts"]["F5"] = text
        ET.SubElement(_group(self.root), Q+"dataValidation", sqref="F5", showInputMessage="1",
                      promptTitle="金额（元）", prompt=text)
        self.write()
        self.assertIn("prompt_length", [v["type"] for v in self.report()["violations"]])
        review = audit.audit(self.pkg, self.spec)
        self.assertIn("prompt_length", [v["type"] for v in review["warnings"]])
        self.assertEqual(self.root.find(".//" + Q + "dataValidation").get("prompt"), text)

    def test_short_message_boundary(self):
        self.page["header_prompts"]["F5"] = "甲"*15+"\n"+"乙"*15
        self.add()
        self.assertEqual(self.report()["summary"]["status"], "PASS")

    def side(self):
        lines = ["金额", "收入扣除退款。", "合计按净额汇总。"]
        self.page.update(header_prompts={}, required_prompts=[], required_definitions=["F5"],
                         side_definitions={"F5": {"range": "I5:I7", "lines": lines}},
                         titles=[{"range": "I5", "role": "side", "align": "left"}], cell_types={})
        links = self.root.find(Q+"hyperlinks")
        links.remove(links.find(Q+"hyperlink[@ref='I7']"))
        self.root.find(".//"+Q+"col[@min='9']").set("width", "30")
        for i, line in enumerate(lines, 5):
            cell = self.root.find(".//"+Q+f"c[@r='I{i}']")
            cell.clear()
            cell.attrib.update(dict(r=f"I{i}", s="41" if i == 5 else "23", t="inlineStr"))
            ET.SubElement(ET.SubElement(cell, Q+"is"), Q+"t").text = line
        self.write()

    def test_side_text_only_and_mixed_with_short_messages(self):
        self.side()
        self.assertEqual(self.add()["written"], 0)
        self.assertIsNone(self.root.find(Q+"dataValidations"))
        self.page.update(header_prompts={"E5": "结算项目名称。"}, required_definitions=["F5", "E5"])
        self.add()
        report = self.report()
        self.assertEqual(report["summary"]["status"], "PASS", report)
        for key in ("side_definitions_expected", "side_definitions_verified", "prompts_verified"):
            self.assertEqual(report["summary"][key], 1)

    def test_required_definitions_and_mutually_exclusive_locations(self):
        self.side()
        for updates in [dict(required_definitions=["F5", "D5"]), dict(required_prompts=["F5"]),
                        dict(header_prompts={"F5": "重复"}),
                        dict(side_definitions={"F6": self.page["side_definitions"]["F5"]}, required_definitions=[]),
                        dict(titles=[]), dict(side_ranges=["I5:I6"])]:
            with self.subTest(updates=updates), self.assertRaises(ValueError):
                audit._validate_spec({"sheets": [dict(self.page, **updates)]})

    def test_side_blocks_must_be_complete_and_distinct(self):
        self.side()
        definition = self.page["side_definitions"]["F5"]
        for entry in [dict(range="I5:I6", lines=["金额", ""]), dict(range="I5:I7", lines=["金额", "说明"]),
                      dict(range="I5:I6", lines=["金额", "一\n二"]), dict(range="I5:J5", lines=["金额", "说明"]),
                      dict(range="H5:H6", lines=["金额", "说明"]), dict(range="I6:I7", lines=["金额", "说明"])]:
            with self.subTest(entry=entry), self.assertRaises(ValueError):
                self.page["side_definitions"]["F5"] = entry
                self.add()
        self.page["side_definitions"] = {"E5": definition, "F5": definition}
        with self.assertRaises(ValueError):
            self.add()

    def test_missing_or_changed_side_text_and_formula_are_rejected(self):
        self.side()
        c = self.root.find(".//"+Q+"c[@r='I7']")
        for value in ("合计", "", "合计按净额汇总。"):
            c.find(".//"+Q+"t").text = value
            if value.endswith("。"):
                ET.SubElement(c, Q+"f").text = '"合计按净额汇总。"'
            self.write()
            result = self.report()
            self.assertIn(("side_text", "I7"), [(e["type"], e.get("cell")) for e in result["violations"]])
            self.assertEqual(result["summary"]["side_definitions_verified"], 0)

    def test_side_text_must_stay_visible_and_editable(self):
        self.side()
        col = self.root.find(".//"+Q+"col[@min='9']")
        row = self.root.find(".//"+Q+"row[@r='6']")
        for el, key, value in [(col, "width", "8"), (row, "hidden", "1"), (col, "hidden", "1")]:
            saved = dict(el.attrib)
            el.set(key, value)
            self.write()
            self.assertIn("side_visibility", [e["type"] for e in self.report()["violations"]])
            el.attrib.clear()
            el.attrib.update(saved)
        ET.SubElement(self.root, Q+"sheetProtection", sheet="1")
        self.write()
        self.assertIn("side_locked", [e["type"] for e in self.report()["violations"]])

    def test_side_heading_must_correspond_to_the_field(self):
        self.side()
        self.page["side_definitions"]["F5"]["lines"][0] = "项目"
        self.root.find(".//"+Q+"c[@r='I5']//"+Q+"t").text = "项目"
        self.write()
        self.assertIn("side_header", [e["type"] for e in self.report()["violations"]])

    def test_reject_duplicate_popup_and_links_for_side_text(self):
        self.side()
        ET.SubElement(_group(self.root), Q+"dataValidation", sqref="F5", showInputMessage="1", prompt="重复")
        links = self.root.find(Q+"hyperlinks")
        link = ET.SubElement(links, Q+"hyperlink", ref="F5", location="Sheet1!I5")
        for ref in ("F5", "I5:I7"):
            link.set("ref", ref)
            self.write()
            self.assertTrue({"unexpected_header_prompt", "side_link"} <=
                            {e["type"] for e in self.report()["violations"]})

    def test_header_note_marker_fails_delivery_but_is_preserved(self):
        from xlsx_add_notes import add_notes
        self.add()
        self.page["notes"] = {"E5": "保留原有记录"}
        add_notes(self.pkg, self.spec)
        self.assertIn("header_marker", [e["type"] for e in self.report()["violations"]])
        self.assertNotIn("header_marker", [e["type"] for e in audit.audit(self.pkg, self.spec)["violations"]])
        self.assertTrue(list(self.pkg.rglob("*.vml")))
