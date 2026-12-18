"""Regression tests for comment placement, preservation and atomic validation."""
import hashlib
import io
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

ROOT = Path(__file__).resolve().parents[1]
NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


class NotesTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.book = self.root / "book"
        shutil.copytree(ROOT / "templates/minimal_xlsx", self.book)
        self.spec = self.root / "spec.json"

    def run_notes(self, notes, **kwargs):
        spec = kwargs.pop("spec", {"sheets": [{"name": "Sheet1", "notes": notes}]})
        self.spec.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
        return subprocess.run(
            [sys.executable, "-X", "utf8", str(ROOT / "scripts/xlsx_add_notes.py"), str(self.book),
             "--spec", str(self.spec)] + (["--replace"] if kwargs.get("replace") else []),
            capture_output=True, text=True, encoding="utf-8",
        )

    def hashes(self):
        return {p.relative_to(self.book).as_posix(): hashlib.sha256(p.read_bytes()).hexdigest()
                for p in self.book.rglob("*") if p.is_file()}

    def pack_read(self):
        import openpyxl  # independent read-only consumer; never saves the workbook
        path = self.root / "read.xlsx"
        with zipfile.ZipFile(path, "w") as z:
            for p in self.book.rglob("*"):
                if p.is_file():
                    z.write(p, p.relative_to(self.book).as_posix())
        return openpyxl.load_workbook(io.BytesIO(path.read_bytes()))

    def test_unicode_note_is_attached_to_exact_cell_and_readable(self):
        result = self.run_notes({"B1": "金额单位：元\n口径：A < B & C；保留空白  "})
        self.assertEqual(result.returncode, 0, result.stderr)
        wb = self.pack_read()
        self.addCleanup(wb.close)
        self.assertEqual(wb["Sheet1"]["B1"].comment.text, "金额单位：元\n口径：A < B & C；保留空白  ")
        self.assertIsNone(wb["Sheet1"]["A1"].comment)
        self.assertEqual(wb["Sheet1"]["B1"].comment.author, "Codex")

    def test_omitted_or_empty_notes_creates_no_parts(self):
        before = self.hashes()
        for entry in ({"name": "Sheet1"}, {"name": "Sheet1", "notes": {}}):
            result = self.run_notes({}, spec={"sheets": [entry]})
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertEqual(json.loads(result.stdout), {"notes_written": 0, "files_changed": 0})
            self.assertEqual(self.hashes(), before)

    def test_empty_notes_preserves_existing_user_notes(self):
        result = self.run_notes({"B1": "已有记录口径"})
        self.assertEqual(result.returncode, 0, result.stderr)
        before = self.hashes()
        result = self.run_notes({})
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.hashes(), before)

    def test_repeated_notes_are_idempotent_and_new_notes_preserve_existing(self):
        self.assertEqual(self.run_notes({"B1": "单位：元"}).returncode, 0)
        before = self.hashes()
        self.assertEqual(self.run_notes({"B1": "单位：元"}).returncode, 0)
        self.assertEqual(before, self.hashes())
        self.assertEqual(self.run_notes({"C2": "本条记录的备注"}).returncode, 0)
        wb = self.pack_read()
        self.addCleanup(wb.close)
        self.assertEqual(wb["Sheet1"]["B1"].comment.text, "单位：元")
        self.assertEqual(wb["Sheet1"]["C2"].comment.text, "本条记录的备注")

    def test_conflicting_note_requires_explicit_replace(self):
        self.assertEqual(self.run_notes({"B1": "原有说明"}).returncode, 0)
        before = self.hashes()
        self.assertNotEqual(self.run_notes({"B1": "替换说明"}).returncode, 0)
        self.assertEqual(before, self.hashes())
        result = self.run_notes({"B1": "替换说明"}, replace=True)
        self.assertEqual(result.returncode, 0, result.stderr)
        wb = self.pack_read()
        self.addCleanup(wb.close)
        self.assertEqual(wb["Sheet1"]["B1"].comment.text, "替换说明")

    def test_missing_sheet_fails_before_any_files_are_changed(self):
        before = self.hashes()
        spec = {"sheets": [{"name": "Sheet1", "notes": {"A1": "first"}},
                           {"name": "Missing", "notes": {"B1": "second"}}]}
        result = self.run_notes({}, spec=spec)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("Unknown sheet", result.stderr)
        self.assertEqual(before, self.hashes())

    def test_invalid_cell_address_fails_without_changes(self):
        before = self.hashes()
        for address in ("A0", "XFE1", "A1048577", "A1:B2"):
            with self.subTest(address=address):
                result = self.run_notes({address: "note"})
                self.assertNotEqual(result.returncode, 0)
                self.assertIn("Invalid cell", result.stderr)
                self.assertEqual(before, self.hashes())

    def test_unrelated_parts_and_cell_content_are_preserved(self):
        marker = self.book / "custom-data.bin"
        marker.write_bytes(b"do not change\x00\xff")
        styles = (self.book / "xl/styles.xml").read_bytes()
        original_data = ET.tostring(ET.parse(self.book / "xl/worksheets/sheet1.xml").find("s:sheetData", NS))
        result = self.run_notes({"A1": "说明"})
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(marker.read_bytes(), b"do not change\x00\xff")
        self.assertEqual((self.book / "xl/styles.xml").read_bytes(), styles)
        sheet = ET.parse(self.book / "xl/worksheets/sheet1.xml")
        self.assertEqual(ET.tostring(sheet.find("s:sheetData", NS)), original_data)
        self.assertEqual(len(sheet.findall("s:legacyDrawing", NS)), 1)

    def test_prefixed_package_namespaces_keep_notes_readable(self):
        ET.register_namespace("s", NS["s"])
        ET.register_namespace("p", "http://schemas.openxmlformats.org/package/2006/relationships")
        ET.register_namespace("ct", "http://schemas.openxmlformats.org/package/2006/content-types")
        for relative in ("xl/worksheets/sheet1.xml", "xl/_rels/workbook.xml.rels", "[Content_Types].xml"):
            path = self.book / relative
            ET.ElementTree(ET.fromstring(path.read_bytes())).write(path, encoding="utf-8", xml_declaration=True)
        result = self.run_notes({"B1": "第一条"})
        self.assertEqual(result.returncode, 0, result.stderr)
        sheet = ET.parse(self.book / "xl/worksheets/sheet1.xml")
        self.assertEqual(len(sheet.findall("s:legacyDrawing", NS)), 1)
        # Exercise an existing comments/relationships document with prefixes too.
        for path in list(self.book.glob("xl/comments*.xml")) + list(self.book.glob("xl/worksheets/_rels/*.rels")):
            ET.ElementTree(ET.fromstring(path.read_bytes())).write(path, encoding="utf-8", xml_declaration=True)
        result = self.run_notes({"C2": "第二条"})
        self.assertEqual(result.returncode, 0, result.stderr)
        before = self.hashes()
        self.assertEqual(self.run_notes({"C2": "第二条"}).returncode, 0)
        self.assertEqual(before, self.hashes())
        wb = self.pack_read()
        self.addCleanup(wb.close)
        self.assertEqual(wb["Sheet1"]["B1"].comment.text, "第一条")
        self.assertEqual(wb["Sheet1"]["C2"].comment.text, "第二条")


if __name__ == "__main__":
    unittest.main()
