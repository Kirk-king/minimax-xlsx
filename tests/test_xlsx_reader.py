import importlib.util
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path


SCRIPT_PATH = Path(__file__).parents[1] / "scripts" / "xlsx_reader.py"
SPEC = importlib.util.spec_from_file_location("xlsx_reader", SCRIPT_PATH)
XLSX_READER = importlib.util.module_from_spec(SPEC)
assert SPEC.loader is not None
SPEC.loader.exec_module(XLSX_READER)


def build_minimal_xlsx(path: Path, *, include_external_link: bool = False) -> None:
    workbook = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""
    relationships = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1"
    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
    Target="worksheets/sheet1.xml"/>
</Relationships>"""
    worksheet = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Value</t></is></c></row></sheetData>
</worksheet>"""

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("xl/workbook.xml", workbook)
        archive.writestr("xl/_rels/workbook.xml.rels", relationships)
        archive.writestr("xl/worksheets/sheet1.xml", worksheet)
        if include_external_link:
            archive.writestr(
                "xl/externalLinks/externalLink1.xml",
                "<externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>",
            )


class XlsxPreflightTests(unittest.TestCase):
    def test_inspect_xlsx_package_lists_sheets_without_pandas(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            workbook_path = Path(temporary_directory) / "small.xlsx"
            build_minimal_xlsx(workbook_path)

            metadata = XLSX_READER.inspect_xlsx_package(workbook_path)

            self.assertEqual(metadata["sheet_count"], 1)
            self.assertEqual(metadata["sheets"][0]["name"], "Data")
            self.assertEqual(metadata["sheets"][0]["part"], "xl/worksheets/sheet1.xml")
            self.assertFalse(metadata["high_risk"])

    def test_external_link_marks_package_high_risk(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            workbook_path = Path(temporary_directory) / "linked.xlsx"
            build_minimal_xlsx(workbook_path, include_external_link=True)

            metadata = XLSX_READER.inspect_xlsx_package(workbook_path)

            self.assertTrue(metadata["high_risk"])
            self.assertIn("external links", " ".join(metadata["risk_reasons"]))

    def test_metadata_cli_works_without_site_packages(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            workbook_path = Path(temporary_directory) / "small.xlsx"
            build_minimal_xlsx(workbook_path)

            result = subprocess.run(
                [sys.executable, "-S", str(SCRIPT_PATH), str(workbook_path), "--metadata", "--json"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )

            self.assertEqual(result.returncode, 0, result.stderr)
            payload = json.loads(result.stdout)
            self.assertEqual(payload["sheet_count"], 1)

    def test_high_risk_default_read_is_refused_before_pandas_import(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            workbook_path = Path(temporary_directory) / "linked.xlsx"
            build_minimal_xlsx(workbook_path, include_external_link=True)

            result = subprocess.run(
                [sys.executable, "-S", str(SCRIPT_PATH), str(workbook_path)],
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )

            self.assertEqual(result.returncode, 2)
            self.assertIn("high-risk workbook", result.stderr.lower())
            self.assertNotIn("pandas is not installed", result.stderr.lower())


if __name__ == "__main__":
    unittest.main()
