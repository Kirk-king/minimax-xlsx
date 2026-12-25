"""Regression checks for the user-facing style audit contract (real OOXML/CLI)."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "style_audit.py"
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
OREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
Q = "{" + NS + "}"


def fixture():
    # Nonstandard part locations catch path guessing and basename fallbacks.
    parts = {
        "xl/workbook.xml": f'<workbook xmlns="{NS}" xmlns:r="{OREL}"><sheets><sheet name="Detail" sheetId="1" r:id="rId1"/><sheet name="Report" sheetId="2" r:id="rId2"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{REL}"><Relationship Id="rId1" Type="{OREL}/worksheet" Target="/xl/worksheets/nested/detail.xml"/><Relationship Id="rId2" Type="{OREL}/worksheet" Target="worksheets/report.xml"/><Relationship Id="styles" Type="{OREL}/styles" Target="styles.xml"/></Relationships>',
        "xl/styles.xml": f'''<styleSheet xmlns="{NS}"><numFmts count="2"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/><numFmt numFmtId="165" formatCode="yyyy-mm-dd hh:mm:ss"/></numFmts><fonts count="4"><font><sz val="11"/><name val="楷体"/><color rgb="FF000000"/></font><font><b/><sz val="11"/><name val="楷体"/><color rgb="FFFFFFFF"/></font><font><b/><sz val="11"/><name val="楷体"/><color rgb="FF000000"/></font><font><b/><sz val="15"/><name val="楷体"/><color rgb="FF000000"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF0EFEC"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="10">
        <xf fontId="0" fillId="0" numFmtId="0"><alignment vertical="center"/></xf>
        <xf fontId="2" fillId="2" numFmtId="0"><alignment horizontal="center" vertical="center"/></xf>
        <xf fontId="0" fillId="0" numFmtId="49"><alignment vertical="center"/></xf>
        <xf fontId="0" fillId="0" numFmtId="4"><alignment vertical="center"/></xf>
        <xf fontId="0" fillId="0" numFmtId="10"><alignment vertical="center"/></xf>
        <xf fontId="0" fillId="0" numFmtId="164"><alignment vertical="center"/></xf>
        <xf fontId="0" fillId="0" numFmtId="1"><alignment vertical="center"/></xf>
        <xf fontId="0" fillId="0" numFmtId="3"><alignment vertical="center"/></xf>
        <xf fontId="3" fillId="0" numFmtId="0"><alignment vertical="center" horizontal="centerContinuous"/></xf>
        <xf fontId="2" fillId="0" numFmtId="0"><alignment horizontal="center" vertical="center"/></xf>
        </cellXfs></styleSheet>''',
        "xl/worksheets/nested/detail.xml": f'''<worksheet xmlns="{NS}" xmlns:r="{OREL}"><sheetData><row r="1">
        <c r="A1" s="1" t="inlineStr"><is><t>Order</t></is></c><c r="B1" s="1" t="inlineStr"><is><t>Amount</t></is></c><c r="C1" s="1" t="inlineStr"><is><t>Rate</t></is></c><c r="D1" s="1" t="inlineStr"><is><t>Date</t></is></c><c r="E1" s="1" t="inlineStr"><is><t>Year</t></is></c><c r="F1" s="1" t="inlineStr"><is><t>Count</t></is></c></row><row r="2"><c r="A2" s="2" t="inlineStr"><is><t>000123456789012345</t></is></c><c r="B2" s="3"><v>2026</v></c><c r="C2" s="4"><v>1.25</v></c><c r="D2" s="5"><v>46000</v></c><c r="E2" s="6"><v>2026</v></c><c r="F2" s="7"><v>3</v></c></row></sheetData></worksheet>''',
        "xl/worksheets/report.xml": f'<worksheet xmlns="{NS}"><sheetData><row r="1"><c r="A1" s="8" t="inlineStr"><is><t>Report</t></is></c><c r="B1" s="8"/></row><row r="3"><c r="A3" s="9" t="inlineStr"><is><t>Metric</t></is></c><c r="B3" s="9" t="inlineStr"><is><t>Value</t></is></c></row></sheetData></worksheet>',
        "xl/worksheets/nested/_rels/detail.xml.rels": f'<Relationships xmlns="{REL}"><Relationship Id="note" Type="{OREL}/comments" Target="../../comments/detail-note.xml"/></Relationships>',
        "xl/comments/detail-note.xml": f'<comments xmlns="{NS}"><authors><author>Codex</author></authors><commentList><comment ref="B1" authorId="0"><text><r><t>Currency:</t></r><r><t> CNY</t></r></text></comment></commentList></comments>',
    }
    spec = {"sheets": [
        {"name": "Detail", "kind": "detail", "table_range": "A1:F2", "columns": {
            "A": {"type": "text", "header": "Order"}, "B": {"type": "number", "header": "Amount"},
            "C": {"type": "percent", "header": "Rate"}, "D": {"type": "date", "header": "Date"},
            "E": {"type": "year", "header": "Year"}, "F": {"type": "integer", "header": "Count"}},
         "notes": {"B1": "Currency: CNY"}},
        {"name": "Report", "kind": "report", "header_ranges": ["A3:B3"], "title_ranges": ["A1:B1"], "notes": {}}
    ]}
    return parts, spec


class StyleAuditTests(unittest.TestCase):
    def setUp(self):
        self.parts, self.spec = fixture()

    def alter(self, part, action):
        root = ET.fromstring(self.parts[part])
        action(root)
        self.parts[part] = ET.tostring(root, encoding="unicode")

    def style(self, index, action):
        self.alter("xl/styles.xml", lambda root: action(root.find(Q + "cellXfs")[index]))

    def detail(self, action):
        self.alter("xl/worksheets/nested/detail.xml", action)

    def report_number(self, ref="B4", style="3", value="2026", formula=False):
        def add(root):
            row = ET.SubElement(root.find(Q + "sheetData"), Q + "row", {"r": ref[1:]})
            cell = ET.SubElement(row, Q + "c", {"r": ref, "s": style})
            if formula:
                ET.SubElement(cell, Q + "f").text = "SUM(1,2)"
            if value is not None:
                ET.SubElement(cell, Q + "v").text = value
        self.alter("xl/worksheets/report.xml", add)

    def audit(self, spec=True, directory=False, json_output=True, strict=False):
        with tempfile.TemporaryDirectory(prefix="xlsx-style-test-") as temp:
            base = Path(temp)
            target = base / ("unpacked" if directory else "sample.xlsx")
            if directory:
                for name, content in self.parts.items():
                    dest = target / name
                    dest.parent.mkdir(parents=True, exist_ok=True)
                    dest.write_text(content, encoding="utf-8")
            else:
                with zipfile.ZipFile(target, "w") as package:
                    for name, content in self.parts.items():
                        package.writestr(name, content.encode("utf-8"))
            command = [sys.executable, str(SCRIPT), str(target)]
            if json_output:
                command.append("--json")
            if strict:
                command.append("--strict-delivery")
            if spec:
                spec_path = base / "spec.json"
                spec_path.write_text(json.dumps(self.spec), encoding="utf-8")
                command += ["--spec", str(spec_path)]
            proc = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", timeout=20)
            if json_output:
                self.assertTrue(proc.stdout.lstrip().startswith("{"), proc.stdout + proc.stderr)
                return proc.returncode, json.loads(proc.stdout)
            return proc.returncode, proc.stdout

    def assertViolation(self, kind):
        code, result = self.audit()
        self.assertEqual(code, 1, result)
        self.assertIn(kind, {item["type"] for item in result["violations"]}, result)

    def test_valid_typed_workbook_with_amount_2026_and_rate_above_100_percent(self):
        code, result = self.audit()
        self.assertEqual(code, 0, result)
        self.assertEqual(result["summary"].get("sheets_inspected"), 2)
        self.assertEqual(result["summary"]["legacy_titles_inspected"], 1)
        self.assertEqual(result["summary"]["titles_inspected"], 0)
        self.assertEqual(result["warnings"], [])
        self.assertEqual(result["summary"]["mode"], "legacy")
        self.assertEqual(result["summary"]["palette_sheets"], 0)

    def test_delivery_cli_rejects_missing_spec_and_legacy_specs(self):
        for spec in (False, True):
            with self.subTest(spec=spec):
                code, result = self.audit(spec=spec, strict=True)
                self.assertEqual(code, 1, result)
                self.assertEqual(result["violations"][0]["type"], "invalid_spec")

    def test_zero_notes_is_a_complete_valid_output(self):
        self.spec["sheets"][0].pop("notes")
        self.spec["sheets"][1].pop("notes")
        del self.parts["xl/worksheets/nested/_rels/detail.xml.rels"]
        del self.parts["xl/comments/detail-note.xml"]
        code, result = self.audit()
        self.assertEqual(code, 0, result)
        self.assertEqual(result["warnings"], [])

    def test_repeated_explanation_requires_review_without_deletion(self):
        def duplicate(root):
            comment = ET.SubElement(root.find(Q + "commentList"), Q + "comment", {"ref": "C1", "authorId": "0"})
            ET.SubElement(ET.SubElement(comment, Q + "text"), Q + "t").text = " Currency:   CNY "
        self.alter("xl/comments/detail-note.xml", duplicate)
        self.spec["sheets"][0]["notes"]["C1"] = " Currency:   CNY "
        original = dict(self.parts)
        code, result = self.audit()
        self.assertEqual(code, 2, result)
        self.assertEqual(result["violations"], [])
        self.assertIn("repeated_note_text", {item["type"] for item in result["warnings"]})
        self.assertEqual(self.parts, original)

    def populated_amount_rows(self, count):
        def populate(root):
            data = root.find(Q + "sheetData")
            for n in range(3, count + 2):
                row = ET.SubElement(data, Q + "row", {"r": str(n)})
                c = ET.SubElement(row, Q + "c", {"r": f"B{n}", "s": "3"})
                ET.SubElement(c, Q + "v").text = str(n * 10)
        self.detail(populate)
        self.spec["sheets"][0]["table_range"] = f"A1:F{count+1}"

    def add_record_notes(self, refs):
        def add(root):
            for ref in refs:
                comment = ET.SubElement(root.find(Q + "commentList"), Q + "comment", {"ref": ref, "authorId": "0"})
                ET.SubElement(ET.SubElement(comment, Q + "text"), Q + "t").text = f"Record explanation for {ref}"
        self.alter("xl/comments/detail-note.xml", add)

    def test_entire_data_column_annotated_requires_review_even_if_text_differs(self):
        self.populated_amount_rows(100)
        self.add_record_notes([f"B{row}" for row in range(2, 102)])
        code, result = self.audit()
        self.assertEqual(code, 2, result)
        self.assertEqual(result["violations"], [])
        self.assertIn("detail_note_column_filled", {item["type"] for item in result["warnings"]})

    def test_one_header_note_covers_a_hundred_records(self):
        self.populated_amount_rows(100)
        code, result = self.audit()
        self.assertEqual(code, 0, result)
        self.assertEqual(result["warnings"], [])

    def test_sparse_record_note_is_not_automatically_rejected(self):
        self.populated_amount_rows(100)
        self.add_record_notes(["B2"])
        code, result = self.audit()
        self.assertEqual(code, 0, result)
        self.assertEqual(result["warnings"], [])

    def test_single_record_note_does_not_count_as_column_copying(self):
        self.add_record_notes(["B2"])
        code, result = self.audit()
        self.assertEqual(code, 0, result)

    def test_unpacked_relative_note_and_absolute_sheet_relationships(self):
        code, result = self.audit(directory=True)
        self.assertEqual(code, 0, result)
        self.assertEqual(result["summary"].get("sheets_inspected"), 2)

    def test_no_spec_does_not_guess_year_or_percentage_error_from_value(self):
        code, result = self.audit(spec=False)
        types = {item["type"] for item in result["violations"] + result["warnings"]}
        self.assertNotIn("year_with_comma_format", types)
        self.assertNotIn("percent_value_gt_1", types)
        self.assertEqual(result["summary"].get("sheets_inspected"), 2)

    def test_report_mixed_row_types_are_checked_by_cell(self):
        self.report_number()
        self.report_number("B5", "4", "1.25")
        self.spec["sheets"][1]["cell_types"] = {"B4": "number", "B5": "percent"}
        code, result = self.audit()
        self.assertEqual(code, 0, result)

    def test_report_cell_type_wrong_format_fails(self):
        self.report_number()
        self.spec["sheets"][1]["cell_types"] = {"B4": "percent"}
        self.assertViolation("number_format_mismatch")

    def test_report_untyped_number_requires_review(self):
        self.report_number()
        code, result = self.audit()
        self.assertEqual(code, 2, result)
        self.assertIn("report_type_uncovered", {item["type"] for item in result["warnings"]})

    def test_report_uncached_untyped_formula_requires_review(self):
        self.report_number(value=None, formula=True)
        code, result = self.audit()
        self.assertEqual(code, 2, result)
        self.assertIn("report_type_uncovered", {item["type"] for item in result["warnings"]})

    def test_report_cell_type_unknown_fails(self):
        self.report_number()
        self.spec["sheets"][1]["cell_types"] = {"B4": "guess"}
        self.assertViolation("invalid_spec")

    def test_report_typed_missing_cell_fails(self):
        self.spec["sheets"][1]["cell_types"] = {"B4": "number"}
        self.assertViolation("typed_cell_missing")

    def test_null_spec_cannot_disable_checks(self):
        self.spec = None
        self.assertViolation("invalid_spec")

    def test_rich_text_header_white_run_fails(self):
        def rich(root):
            cell = root.find(f".//{Q}c[@r='A1']")
            inner = cell.find(Q + "is")
            inner.clear()
            run = ET.SubElement(inner, Q + "r")
            properties = ET.SubElement(run, Q + "rPr")
            ET.SubElement(properties, Q + "color", {"rgb": "FFFFFFFF"})
            ET.SubElement(run, Q + "t").text = "Order"
        self.detail(rich)
        self.assertViolation("header_font_not_black")

    def test_white_header_font_fails(self):
        self.style(1, lambda xf: xf.set("fontId", "1"))
        self.assertViolation("header_font_not_black")

    def test_noncentered_header_fails(self):
        self.style(1, lambda xf: xf.find(Q + "alignment").set("horizontal", "left"))
        self.assertViolation("header_not_centered")

    def test_noncentered_vertical_body_fails(self):
        self.style(3, lambda xf: xf.find(Q + "alignment").set("vertical", "bottom"))
        self.assertViolation("vertical_not_centered")

    def test_automatic_wrap_fails(self):
        self.style(2, lambda xf: xf.find(Q + "alignment").set("wrapText", "1"))
        self.assertViolation("automatic_wrap")

    def test_one_decimal_percentage_fails(self):
        self.style(4, lambda xf: xf.set("numFmtId", "9"))
        self.assertViolation("number_format_mismatch")

    def test_numeric_identifier_fails_even_with_text_format(self):
        def numeric(root):
            cell = root.find(f".//{Q}c[@r='A2']")
            cell.attrib.pop("t")
            cell.remove(cell.find(Q + "is"))
            ET.SubElement(cell, Q + "v").text = "123456789012345"
        self.detail(numeric)
        self.assertViolation("field_type_mismatch")

    def test_general_format_text_identifier_is_allowed(self):
        self.style(2, lambda xf: xf.set("numFmtId", "0"))
        code, result = self.audit()
        self.assertEqual(code, 0, result)

    def test_body_fill_fails(self):
        self.style(3, lambda xf: xf.set("fillId", "2"))
        self.assertViolation("detail_body_fill")

    def test_default_detail_header_requires_warm_gray(self):
        self.style(1, lambda xf: xf.set("fillId", "0"))
        self.assertViolation("header_fill_not_default")

    def test_default_title_requires_bold_15pt(self):
        self.style(8, lambda xf: xf.set("fontId", "2"))
        self.assertViolation("header_font_weight_or_size")

    def test_default_body_requires_kaiti(self):
        self.alter("xl/styles.xml", lambda root: root.find(Q + "fonts")[0].find(Q + "name").set("val", "Arial"))
        self.assertViolation("unexpected_cell_font")

    def test_saturated_header_fill_fails(self):
        self.style(1, lambda xf: xf.set("fillId", "3"))
        self.assertViolation("header_fill_not_muted")

    def test_merged_cells_fail(self):
        self.detail(lambda root: ET.SubElement(ET.SubElement(root, Q + "mergeCells", {"count": "1"}), Q + "mergeCell", {"ref": "A1:B1"}))
        self.assertViolation("merged_cells")

    def test_title_ordinary_center_fails(self):
        self.style(8, lambda xf: xf.find(Q + "alignment").set("horizontal", "center"))
        self.assertViolation("title_not_center_continuous")

    def test_title_right_cell_text_fails(self):
        def add(root):
            cell = root.find(f".//{Q}c[@r='B1']")
            cell.set("t", "inlineStr")
            ET.SubElement(ET.SubElement(cell, Q + "is"), Q + "t").text = "Extra"
        self.alter("xl/worksheets/report.xml", add)
        self.assertViolation("title_extra_content")

    def test_missing_note_fails(self):
        self.spec["sheets"][0]["notes"]["C1"] = "Expected explanation"
        self.assertViolation("note_missing")

    def test_truncated_note_fails(self):
        self.parts["xl/comments/detail-note.xml"] = self.parts["xl/comments/detail-note.xml"].replace(" CNY", " CN")
        self.assertViolation("note_text_mismatch")

    def test_unlinked_comment_file_cannot_satisfy_note(self):
        del self.parts["xl/worksheets/nested/_rels/detail.xml.rels"]
        self.assertViolation("note_missing")

    def test_detail_extra_content_fails(self):
        def add(root):
            row = ET.SubElement(root.find(Q + "sheetData"), Q + "row", {"r": "4"})
            cell = ET.SubElement(row, Q + "c", {"r": "A4", "s": "0", "t": "inlineStr"})
            ET.SubElement(ET.SubElement(cell, Q + "is"), Q + "t").text = "Explanation"
        self.detail(add)
        self.assertViolation("detail_extra_content")

    def test_detail_header_text_mismatch_fails(self):
        self.spec["sheets"][0]["columns"]["A"]["header"] = "Different name"
        self.assertViolation("header_text_mismatch")

    def test_table_banding_fails(self):
        self.detail(lambda root: ET.SubElement(ET.SubElement(root, Q + "tableParts", {"count": "1"}), Q + "tablePart", {"{" + OREL + "}id": "table"}))
        self.parts["xl/worksheets/nested/_rels/detail.xml.rels"] = self.parts["xl/worksheets/nested/_rels/detail.xml.rels"].replace("</Relationships>", f'<Relationship Id="table" Type="{OREL}/table" Target="../../tables/table.xml"/></Relationships>')
        self.parts["xl/tables/table.xml"] = f'<table xmlns="{NS}" ref="A1:F2"><tableStyleInfo name="TableStyleMedium2" showRowStripes="1" showColumnStripes="0"/></table>'
        self.assertViolation("table_banding")

    def test_conditional_formatting_is_review_required_not_pass(self):
        self.detail(lambda root: ET.SubElement(ET.SubElement(root, Q + "conditionalFormatting", {"sqref": "B2"}), Q + "cfRule", {"type": "expression", "priority": "1", "dxfId": "0"}))
        code, result = self.audit()
        self.assertEqual(code, 2, result)
        self.assertIn("conditional_formatting_review", {x["type"] for x in result["warnings"]})
        text_code, output = self.audit(json_output=False)
        self.assertEqual(text_code, 2)
        self.assertNotIn("PASS", output)

    def test_uncovered_sheet_fails_spec_validation(self):
        self.spec["sheets"].pop()
        self.assertViolation("spec_sheet_coverage")

    def test_unknown_type_fails_spec_validation(self):
        self.spec["sheets"][0]["columns"]["B"]["type"] = "money-ish"
        self.assertViolation("invalid_spec")

    def test_missing_column_spec_fails(self):
        del self.spec["sheets"][0]["columns"]["B"]
        self.assertViolation("invalid_spec")

    def test_detail_note_outside_shifted_table_fails(self):
        self.spec["sheets"][0]["table_range"] = "A2:F3"
        self.assertViolation("invalid_spec")

    def test_missing_relationship_target_fails_instead_of_skipping_sheet(self):
        del self.parts["xl/worksheets/nested/detail.xml"]
        self.assertViolation("package_error")

    def test_path_traversal_relationship_is_rejected(self):
        self.parts["xl/_rels/workbook.xml.rels"] = self.parts["xl/_rels/workbook.xml.rels"].replace("worksheets/report.xml", "../../outside.xml")
        self.assertViolation("package_error")


if __name__ == "__main__":
    unittest.main()
