#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""
xlsx_reader.py — Structure discovery and data analysis tool for Excel/CSV files.

Usage:
    python3 xlsx_reader.py <file>                   # full structure report
    python3 xlsx_reader.py <file> --metadata        # lightweight OOXML preflight
    python3 xlsx_reader.py <file> --sheet Sales     # analyze one sheet
    python3 xlsx_reader.py <file> --json            # machine-readable output
    python3 xlsx_reader.py <file> --quality         # data quality audit only

Supports: .xlsx, .xlsm, .csv, .tsv
Does NOT modify the source file in any way.

Exit codes:
    0 — success
    1 — file not found / unsupported format / encoding failure
    2 — unsafe full-load request for a high-risk workbook
"""

import sys
import json
import argparse
import posixpath
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


MIB = 1024 * 1024
HIGH_RISK_FILE_BYTES = 50 * MIB
HIGH_RISK_UNCOMPRESSED_BYTES = 200 * MIB
HIGH_RISK_SHEET_BYTES = 20 * MIB

SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


# ---------------------------------------------------------------------------
# Lightweight OOXML preflight
# ---------------------------------------------------------------------------

def _normalize_ooxml_part(target: str, base_part: str = "xl/workbook.xml") -> str:
    """Resolve an OOXML relationship target to a ZIP member path."""
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_part), target))


def inspect_xlsx_package(file_path: str | Path) -> dict:
    """Inspect workbook structure from ZIP metadata without loading cell data."""
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"File not found: {file_path}")

    with zipfile.ZipFile(path) as archive:
        members = [item for item in archive.infolist() if not item.is_dir()]
        member_by_name = {item.filename: item for item in members}
        total_uncompressed = sum(item.file_size for item in members)

        workbook_root = ET.fromstring(archive.read("xl/workbook.xml"))
        relationships_root = ET.fromstring(
            archive.read("xl/_rels/workbook.xml.rels")
        )
        relationship_targets = {
            relationship.attrib["Id"]: _normalize_ooxml_part(
                relationship.attrib.get("Target", "")
            )
            for relationship in relationships_root.findall(
                f"{{{PACKAGE_REL_NS}}}Relationship"
            )
        }

        sheets = []
        for sheet in workbook_root.findall(
            f".//{{{SPREADSHEET_NS}}}sheet"
        ):
            relationship_id = sheet.attrib.get(f"{{{OFFICE_REL_NS}}}id", "")
            part_name = relationship_targets.get(relationship_id)
            part_info = member_by_name.get(part_name) if part_name else None
            sheets.append({
                "name": sheet.attrib.get("name", ""),
                "state": sheet.attrib.get("state", "visible"),
                "part": part_name,
                "uncompressed_bytes": part_info.file_size if part_info else None,
                "compressed_bytes": part_info.compress_size if part_info else None,
            })

        worksheet_members = [
            item for item in members
            if item.filename.startswith("xl/worksheets/")
            and item.filename.endswith(".xml")
        ]
        largest_worksheet = max(
            worksheet_members,
            key=lambda item: item.file_size,
            default=None,
        )
        embedded_members = [
            item for item in members if item.filename.startswith("xl/embeddings/")
        ]
        external_link_members = [
            item for item in members if item.filename.startswith("xl/externalLinks/")
        ]
        pivot_members = [
            item for item in members
            if item.filename.startswith("xl/pivotTables/")
            or item.filename.startswith("xl/pivotCache/")
        ]
        connection_members = [
            item for item in members if item.filename == "xl/connections.xml"
        ]

    file_size = path.stat().st_size
    risk_reasons = []
    if file_size >= HIGH_RISK_FILE_BYTES:
        risk_reasons.append(
            f"compressed file size is {file_size / MIB:.1f} MiB (limit: 50 MiB)"
        )
    if total_uncompressed >= HIGH_RISK_UNCOMPRESSED_BYTES:
        risk_reasons.append(
            "OOXML uncompressed size is "
            f"{total_uncompressed / MIB:.1f} MiB (limit: 200 MiB)"
        )
    if largest_worksheet and largest_worksheet.file_size >= HIGH_RISK_SHEET_BYTES:
        risk_reasons.append(
            "largest worksheet XML is "
            f"{largest_worksheet.file_size / MIB:.1f} MiB (limit: 20 MiB)"
        )
    if embedded_members:
        risk_reasons.append(f"contains {len(embedded_members)} embedded workbook/object part(s)")
    if external_link_members:
        risk_reasons.append(f"contains {len(external_link_members)} external links part(s)")
    if pivot_members:
        risk_reasons.append(f"contains {len(pivot_members)} pivot-related part(s)")
    if connection_members:
        risk_reasons.append("contains workbook connections")

    return {
        "file": str(path),
        "file_bytes": file_size,
        "zip_entry_count": len(members),
        "uncompressed_bytes": total_uncompressed,
        "sheet_count": len(sheets),
        "sheets": sheets,
        "largest_worksheet": None if largest_worksheet is None else {
            "part": largest_worksheet.filename,
            "uncompressed_bytes": largest_worksheet.file_size,
            "compressed_bytes": largest_worksheet.compress_size,
        },
        "embedded_part_count": len(embedded_members),
        "embedded_uncompressed_bytes": sum(item.file_size for item in embedded_members),
        "external_link_part_count": len(external_link_members),
        "pivot_part_count": len(pivot_members),
        "connection_part_count": len(connection_members),
        "high_risk": bool(risk_reasons),
        "risk_reasons": risk_reasons,
    }


def render_metadata_report(metadata: dict) -> str:
    """Render compact, human-readable output for an OOXML preflight."""
    lines = [
        f"FILE: {metadata['file']}",
        f"Compressed size: {metadata['file_bytes'] / MIB:.2f} MiB",
        f"OOXML uncompressed size: {metadata['uncompressed_bytes'] / MIB:.2f} MiB",
        f"ZIP entries: {metadata['zip_entry_count']}",
        f"Sheets ({metadata['sheet_count']}): "
        + ", ".join(sheet["name"] for sheet in metadata["sheets"]),
        f"Risk: {'HIGH' if metadata['high_risk'] else 'normal'}",
    ]
    if metadata["risk_reasons"]:
        lines.append("Risk reasons:")
        lines.extend(f"  - {reason}" for reason in metadata["risk_reasons"])
    return "\n".join(lines)


def selected_sheet_requires_override(metadata: dict, sheet_name: str) -> bool:
    """Return true when even a targeted sheet exceeds the safe XML threshold."""
    for sheet in metadata["sheets"]:
        if sheet["name"] == sheet_name:
            size = sheet.get("uncompressed_bytes")
            return size is not None and size >= HIGH_RISK_SHEET_BYTES
    return False


# ---------------------------------------------------------------------------
# Format detection and loading
# ---------------------------------------------------------------------------

def detect_and_load(file_path: str, sheet_name_filter: str | None = None) -> dict:
    """
    Load file into {sheet_name: DataFrame} dict.
    CSV/TSV files are mapped to a single-key dict using the file stem as key.

    Raises ValueError for unsupported formats or encoding failures.
    """
    try:
        import pandas as pd
    except ImportError:
        raise RuntimeError(
            "pandas is not installed. Run: pip install pandas openpyxl"
        )

    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"File not found: {file_path}")

    suffix = path.suffix.lower()

    if suffix in (".xlsx", ".xlsm"):
        target = sheet_name_filter if sheet_name_filter else None
        result = pd.read_excel(file_path, sheet_name=target)
        # pd.read_excel with sheet_name=None returns dict; with a name, returns DataFrame
        if isinstance(result, dict):
            return result
        else:
            return {sheet_name_filter: result}

    elif suffix in (".csv", ".tsv"):
        sep = "\t" if suffix == ".tsv" else ","
        encodings = ["utf-8-sig", "gbk", "utf-8", "latin-1"]
        last_error = None
        for enc in encodings:
            try:
                import pandas as pd
                df = pd.read_csv(file_path, sep=sep, encoding=enc)
                df._reader_encoding = enc  # attach metadata (non-standard, for reporting)
                return {path.stem: df}
            except (UnicodeDecodeError, Exception) as e:
                last_error = e
                continue
        raise ValueError(
            f"Cannot decode {file_path}. Tried encodings: {encodings}. "
            f"Last error: {last_error}"
        )

    elif suffix == ".xls":
        raise ValueError(
            ".xls is a legacy binary format not supported by this tool. "
            "Please open the file in Excel and save as .xlsx, then retry."
        )

    else:
        raise ValueError(
            f"Unsupported file format: {suffix}. "
            "Supported formats: .xlsx, .xlsm, .csv, .tsv"
        )


# ---------------------------------------------------------------------------
# Structure discovery
# ---------------------------------------------------------------------------

def explore_structure(sheets: dict) -> dict:
    """
    Return a structured dict describing each sheet.
    Keys: sheet_name -> {shape, columns, dtypes, null_counts, preview}
    """
    result = {}
    for sheet_name, df in sheets.items():
        null_counts = df.isnull().sum()
        null_info = {
            col: {"count": int(cnt), "pct": round(cnt / max(len(df), 1) * 100, 1)}
            for col, cnt in null_counts.items()
            if cnt > 0
        }
        result[sheet_name] = {
            "shape": {"rows": df.shape[0], "cols": df.shape[1]},
            "columns": list(df.columns),
            "dtypes": {col: str(dtype) for col, dtype in df.dtypes.items()},
            "null_columns": null_info,
            "preview": df.head(5).to_dict(orient="records"),
        }
    return result


# ---------------------------------------------------------------------------
# Data quality audit
# ---------------------------------------------------------------------------

def audit_quality(sheets: dict) -> dict:
    """
    Return data quality findings per sheet.
    Checks: nulls, duplicates, mixed-type columns, potential year formatting issues.
    """
    import pandas as pd

    findings = {}
    for sheet_name, df in sheets.items():
        sheet_findings = []

        # Null values
        null_counts = df.isnull().sum()
        for col, cnt in null_counts.items():
            if cnt > 0:
                pct = round(cnt / max(len(df), 1) * 100, 1)
                sheet_findings.append({
                    "type": "null_values",
                    "column": col,
                    "count": int(cnt),
                    "pct": pct,
                    "note": f"Column '{col}' has {cnt} null values ({pct}%). "
                            "If this column contains Excel formulas, null values may "
                            "indicate that the formula cache has not been populated "
                            "(file was never opened in Excel after the formulas were written)."
                })

        # Duplicate rows
        dup_count = int(df.duplicated().sum())
        if dup_count > 0:
            sheet_findings.append({
                "type": "duplicate_rows",
                "count": dup_count,
                "note": f"{dup_count} fully duplicate rows found."
            })

        # Mixed-type object columns (numeric data stored as text)
        for col in df.select_dtypes(include="object").columns:
            numeric_converted = pd.to_numeric(df[col], errors="coerce")
            convertible = int(numeric_converted.notna().sum())
            non_null_total = int(df[col].notna().sum())
            if 0 < convertible < non_null_total:
                sheet_findings.append({
                    "type": "mixed_type",
                    "column": col,
                    "convertible_to_numeric": convertible,
                    "non_convertible": non_null_total - convertible,
                    "note": f"Column '{col}' appears to contain mixed types: "
                            f"{convertible} values can be parsed as numbers, "
                            f"{non_null_total - convertible} cannot. "
                            "Use pd.to_numeric(df[col], errors='coerce') to unify."
                })

        # Year column formatting (e.g., 2024.0 stored as float)
        for col in df.select_dtypes(include="number").columns:
            col_lower = str(col).lower()
            # "年" is the Chinese character for "year" — detect year columns in CJK spreadsheets
            if "year" in col_lower or "yr" in col_lower or "年" in col_lower:
                if df[col].dropna().between(1900, 2200).all():
                    if df[col].dtype == float:
                        sheet_findings.append({
                            "type": "year_as_float",
                            "column": col,
                            "note": f"Column '{col}' appears to be a year column stored as float "
                                    "(e.g., 2024.0). Convert with df[col].astype(int).astype(str) "
                                    "to get clean year strings like '2024'."
                        })

        # Outliers via IQR on numeric columns
        for col in df.select_dtypes(include="number").columns:
            series = df[col].dropna()
            if len(series) < 4:
                continue
            Q1, Q3 = series.quantile(0.25), series.quantile(0.75)
            IQR = Q3 - Q1
            if IQR == 0:
                continue
            outlier_mask = (df[col] < Q1 - 1.5 * IQR) | (df[col] > Q3 + 1.5 * IQR)
            outlier_count = int(outlier_mask.sum())
            if outlier_count > 0:
                sheet_findings.append({
                    "type": "outliers_iqr",
                    "column": col,
                    "count": outlier_count,
                    "note": f"Column '{col}' has {outlier_count} potential outlier(s) "
                            f"(outside 1.5×IQR bounds: [{Q1 - 1.5*IQR:.2f}, {Q3 + 1.5*IQR:.2f}])."
                })

        findings[sheet_name] = sheet_findings

    return findings


# ---------------------------------------------------------------------------
# Summary statistics
# ---------------------------------------------------------------------------

def compute_stats(sheets: dict) -> dict:
    """Compute descriptive statistics for numeric columns per sheet."""
    stats = {}
    for sheet_name, df in sheets.items():
        numeric_df = df.select_dtypes(include="number")
        if numeric_df.empty:
            stats[sheet_name] = {}
            continue
        desc = numeric_df.describe().round(4)
        stats[sheet_name] = desc.to_dict()
    return stats


# ---------------------------------------------------------------------------
# Human-readable report rendering
# ---------------------------------------------------------------------------

def render_report(
    file_path: str,
    structure: dict,
    quality: dict,
    stats: dict,
) -> str:
    lines = []
    p = lines.append

    p("=" * 60)
    p(f"ANALYSIS REPORT: {Path(file_path).name}")
    p("=" * 60)

    # File overview
    sheet_list = list(structure.keys())
    total_rows = sum(s["shape"]["rows"] for s in structure.values())
    p(f"\nSheets ({len(sheet_list)}): {', '.join(sheet_list)}")
    p(f"Total rows across all sheets: {total_rows:,}")

    for sheet_name, info in structure.items():
        p(f"\n{'─' * 50}")
        p(f"Sheet: {sheet_name}")
        p(f"{'─' * 50}")
        p(f"  Size: {info['shape']['rows']:,} rows × {info['shape']['cols']} cols")
        p(f"  Columns: {info['columns']}")

        # Data types
        p("\n  Column types:")
        for col, dtype in info["dtypes"].items():
            p(f"    {col}: {dtype}")

        # Nulls
        if info["null_columns"]:
            p("\n  Null values (columns with nulls only):")
            for col, null_info in info["null_columns"].items():
                p(f"    {col}: {null_info['count']} nulls ({null_info['pct']}%)")
        else:
            p("\n  Null values: none")

        # Stats
        sheet_stats = stats.get(sheet_name, {})
        if sheet_stats:
            p("\n  Numeric column statistics:")
            numeric_cols = list(sheet_stats.keys())
            # Show only first 6 to keep report readable
            for col in numeric_cols[:6]:
                col_stats = sheet_stats[col]
                p(f"    {col}:")
                p(f"      count={col_stats.get('count', 'N/A')}  "
                  f"mean={col_stats.get('mean', 'N/A')}  "
                  f"min={col_stats.get('min', 'N/A')}  "
                  f"max={col_stats.get('max', 'N/A')}")
            if len(numeric_cols) > 6:
                p(f"    ... and {len(numeric_cols) - 6} more numeric columns")

        # Quality findings for this sheet
        sheet_quality = quality.get(sheet_name, [])
        if sheet_quality:
            p(f"\n  Data quality issues ({len(sheet_quality)} found):")
            for finding in sheet_quality:
                p(f"    [{finding['type'].upper()}] {finding['note']}")
        else:
            p("\n  Data quality: no issues found")

        # Preview
        if info["preview"]:
            p("\n  Preview (first 3 rows):")
            import pandas as pd
            preview_df = pd.DataFrame(info["preview"][:3])
            for line in preview_df.to_string(index=False).splitlines():
                p(f"    {line}")

    p("\n" + "=" * 60)
    quality_issue_count = sum(len(v) for v in quality.values())
    if quality_issue_count == 0:
        p("RESULT: No data quality issues detected.")
    else:
        p(f"RESULT: {quality_issue_count} data quality issue(s) found. See details above.")
    p("=" * 60)

    return "\n".join(lines)


# ---------------------------------------------------------------------------
# CLI entry point
# ---------------------------------------------------------------------------

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Read and analyze Excel/CSV files without modifying them."
    )
    parser.add_argument("file", help="Path to .xlsx, .xlsm, .csv, or .tsv file")
    parser.add_argument("--sheet", help="Analyze a specific sheet only", default=None)
    parser.add_argument(
        "--metadata", action="store_true",
        help="Inspect OOXML package and sheet names without loading cell data"
    )
    parser.add_argument(
        "--allow-full-load", action="store_true",
        help="Explicitly allow pandas to load a workbook flagged as high risk"
    )
    parser.add_argument(
        "--json", action="store_true", help="Output machine-readable JSON"
    )
    parser.add_argument(
        "--quality", action="store_true",
        help="Run data quality audit only (skip stats)"
    )
    args = parser.parse_args()

    path = Path(args.file)
    if not path.exists():
        print(f"ERROR: File not found: {args.file}", file=sys.stderr)
        sys.exit(1)

    suffix = path.suffix.lower()
    package_metadata = None
    if suffix in (".xlsx", ".xlsm"):
        try:
            package_metadata = inspect_xlsx_package(path)
        except (zipfile.BadZipFile, KeyError, ET.ParseError, OSError) as error:
            print(f"ERROR: Cannot inspect OOXML package: {error}", file=sys.stderr)
            sys.exit(1)

        if args.metadata:
            if args.json:
                print(json.dumps(package_metadata, indent=2, ensure_ascii=False))
            else:
                print(render_metadata_report(package_metadata))
            return

        unsafe_full_load = package_metadata["high_risk"] and not args.sheet
        unsafe_targeted_load = (
            bool(args.sheet)
            and selected_sheet_requires_override(package_metadata, args.sheet)
        )
        if (unsafe_full_load or unsafe_targeted_load) and not args.allow_full_load:
            reason_text = "; ".join(package_metadata["risk_reasons"])
            if unsafe_targeted_load:
                next_step = (
                    "The selected sheet itself exceeds the 20 MiB XML limit. "
                    "Use a range/column-specific streaming reader, or rerun with "
                    "--allow-full-load inside a monitored subprocess."
                )
            else:
                next_step = (
                    "Run --metadata first, then choose one sheet with --sheet. "
                    "Use --allow-full-load only inside a monitored subprocess."
                )
            print(
                f"ERROR: Refusing high-risk workbook full load: {reason_text}. "
                f"{next_step}",
                file=sys.stderr,
            )
            sys.exit(2)
    elif args.metadata:
        basic_metadata = {
            "file": str(path),
            "file_bytes": path.stat().st_size,
            "format": suffix,
            "high_risk": path.stat().st_size >= HIGH_RISK_FILE_BYTES,
        }
        if args.json:
            print(json.dumps(basic_metadata, indent=2, ensure_ascii=False))
        else:
            print(
                f"FILE: {path}\nSize: {path.stat().st_size / MIB:.2f} MiB\n"
                f"Format: {suffix}"
            )
        return

    try:
        sheets = detect_and_load(args.file, sheet_name_filter=args.sheet)
    except (FileNotFoundError, ValueError, RuntimeError) as e:
        print(f"ERROR: {e}", file=sys.stderr)
        sys.exit(1)

    structure = explore_structure(sheets)
    quality = audit_quality(sheets)
    stats = {} if args.quality else compute_stats(sheets)

    if args.json:
        output = {
            "file": args.file,
            "structure": structure,
            "quality": quality,
            "stats": stats,
        }
        # Convert preview records to serializable form (handle non-JSON types)
        print(json.dumps(output, indent=2, ensure_ascii=False, default=str))
    else:
        report = render_report(args.file, structure, quality, stats)
        print(report)


if __name__ == "__main__":
    main()
