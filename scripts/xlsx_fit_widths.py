#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""Check numeric displays and widen a temporary XLSX draft with its generation spec.

With no output paths this is read-only. Supply both --output and --out-spec to
produce a new workbook and matching spec. Exit 0 for success, 1 for failure,
2 for required review (uncached formulas, interrupted checks or high-risk fitting).
"""
import argparse
from copy import deepcopy
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from zipfile import BadZipFile

from lxml import etree as ET

if __package__:
    from . import excel_width_probe, style_audit as audit, xlsx_reader
else:
    import excel_width_probe
    import style_audit as audit
    import xlsx_reader

Q = audit.NSP
SCRIPTS = Path(__file__).resolve().parent


def _rows(stream, tag):
    """Visit only the requested elements. Keep sheet metadata and discard finished rows."""
    iterator = ET.iterparse(stream, events=("end",), tag=Q + tag, resolve_entities=False,
                            load_dtd=False, no_network=True)
    for _, node in iterator:
        yield node
        node.clear()
        parent = node.getparent()
        while node.getprevious() is not None:
            del parent[0]


def _measure_sheet(pkg, part, sheet, styles, shared, date1904, measured):
    plan = None
    cache, inherited, pending = {}, {}, []
    with pkg.archive.open(part) as stream:
        for row in _rows(stream, "row"):
            if plan is None:
                root = row.getroottree().getroot()
                plan = audit.width_plan(pkg, part, root, sheet, date1904)
                for col in root.findall(f"{Q}cols/{Q}col"):
                    if col.get("style"):
                        first = max(int(col.get("min")), sheet["body"][0])
                        last = min(int(col.get("max")), sheet["body"][2])
                        for i in range(first, last + 1):
                            inherited[i] = col.get("style")
            row_style = row.get("s") if audit._truth(row.get("customFormat")) else None
            for cell in row.findall(Q + "c"):
                ref = cell.get("r")
                x, y = audit._cell_position(ref)
                col = audit._col_name(x)
                if col not in plan.current:
                    continue
                idx = int(cell.get("s") or row_style or inherited.get(x, "0"))
                if idx not in cache:
                    cache[idx] = styles.effective(idx)
                record = (ref, col, x, y, audit._cell_text(cell, shared), cell.get("t", "n"),
                          cell.find(Q + "f") is not None, cache[idx])
                if ref in plan.headers:
                    pending.append(record)  # filters and tableParts follow sheetData
                else:
                    plan.add(*record)
    if plan is None:
        raise ValueError(f"{sheet['name']}: no worksheet rows")
    plan.filtered = audit.width_plan(pkg, part, root, sheet, date1904).filtered
    for record in pending:
        plan.add(*record)
    if measured is not None:
        plan.add_excel(measured)
    result = plan.finish()
    result["part"] = part
    result["overflow"] = list(measured["overflow"]) if measured else []
    result["checked"] = measured["checked"] if measured else 0
    return result


def measure(path, specs, probe):
    pkg = audit.Package(path)
    try:
        workbook, rels, sheets = pkg.workbook()
        if {name for name, _ in sheets} != set(specs):
            raise ValueError("Spec must cover each worksheet exactly once")
        if probe["available"] and set(probe["sheets"]) != set(specs):
            raise ValueError("Excel did not verify every worksheet")
        prop = pkg.xml(workbook).find(Q + "workbookPr")
        date1904 = prop is not None and audit._truth(prop.get("date1904"))
        styles_part = audit._part_by_type(pkg, workbook, rels, "styles", "xl/styles.xml")
        if not styles_part:
            raise ValueError("Missing workbook styles")
        styles = audit.Styles(pkg.xml(styles_part))
        strings = audit._part_by_type(pkg, workbook, rels, "sharedStrings", "xl/sharedStrings.xml")
        shared = []
        if strings:
            with pkg.archive.open(strings) as stream:
                shared = ["".join(t.text or "" for t in si.iter(Q + "t")) for si in _rows(stream, "si")]
        return {name: _measure_sheet(pkg, part, specs[name], styles, shared, date1904,
                                     probe["sheets"].get(name)) for name, part in sheets}, styles_part
    finally:
        pkg.close()


def _widen(cols, changes):
    """Split shared col spans without widening adjacent fields or changing their attributes."""
    wanted = {audit._cell_position(c + "1")[0]: v["required"] for c, v in changes.items()}
    if cols is None:
        raise ValueError("The default D5 layout requires explicit column definitions")
    replacement = []
    for col in cols:
        if col.tag != Q + "col":
            replacement.append(col)
            continue
        start, end = int(col.get("min")), int(col.get("max"))
        for x in sorted(k for k in wanted if start <= k <= end):
            if x > start:
                left = deepcopy(col)
                left.set("min", str(start))
                left.set("max", str(x - 1))
                replacement.append(left)
            single = deepcopy(col)
            single.attrib.update({"min": str(x), "max": str(x), "customWidth": "1",
                                  "width": f"{wanted.pop(x):g}"})
            single.attrib.pop("bestFit", None)
            replacement.append(single)
            start = x + 1
        if start <= end:
            col.set("min", str(start))
            replacement.append(col)
    if wanted:
        raise ValueError("At least one target column has no definition")
    cols[:] = replacement


def _align_page(root, spec, xfs, variants):
    """Clone only affected title styles. Other users of the original XF keep their alignment."""
    body = audit._range(spec.get("body_range") or spec["table_range"])
    for item in spec.get("titles", []):
        if item["role"] != "page":
            continue
        wanted = audit._title_alignment(root, dict(body=body, layer=spec["layer"]), "page")
        if wanted == item["align"]:
            continue
        span = audit._range(item["range"])
        refs = set(audit._refs(span))
        align = "left" if wanted == "left" else "center" if len(refs) == 1 else "centerContinuous"
        for cell in root.findall(f"{Q}sheetData/{Q}row[@r='{span[1]}']/{Q}c"):
            if cell.get("r") not in refs:
                continue
            refs.remove(cell.get("r"))
            original = int(cell.get("s", "0"))
            key = (original, align)
            if key not in variants:
                xf = deepcopy(xfs[original])
                alignment = xf.find(Q + "alignment")
                if alignment is None:
                    raise ValueError("Page title needs an explicit alignment")
                xf.set("applyAlignment", "1")
                alignment.set("horizontal", align)
                variants[key] = len(xfs)
                xfs.append(xf)
            cell.set("s", str(variants[key]))
        if refs:
            raise ValueError("Incomplete page title span")
        item["align"] = wanted
        return wanted


def _save(root, path):
    root.getroottree().write(str(path), encoding="UTF-8", xml_declaration=True, standalone=True)


def _stage(source, dest, spec, plans, styles_part):
    pkg = audit.Package(source)
    folder = dest.parent / "package"
    folder.mkdir()
    try:
        for member in pkg.archive.infolist():
            if member.is_dir():
                continue
            path = (folder / member.filename).resolve()
            if not path.is_relative_to(folder) or ":" in member.filename or "\\" in member.filename:
                raise ValueError("Invalid workbook part path")
            path.parent.mkdir(parents=True, exist_ok=True)
            with pkg.archive.open(member) as src, path.open("xb") as file:
                shutil.copyfileobj(src, file)
    finally:
        pkg.close()
    parser = ET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
    styles = ET.parse(str(folder / styles_part), parser).getroot()
    xfs = styles.find(Q + "cellXfs")
    variants = {}
    for sheet in spec["sheets"]:
        plan = plans[sheet["name"]]
        if not plan["changes"]:
            continue
        path = folder / plan["part"]
        root = ET.parse(str(path), parser).getroot()
        _widen(root.find(Q + "cols"), plan["changes"])
        plan["page_align"] = _align_page(root, sheet, xfs, variants)
        _save(root, path)
    if variants:
        xfs.set("count", str(len(xfs)))
        _save(styles, folder / styles_part)
    proc = subprocess.run([sys.executable, "-B", str(SCRIPTS / "xlsx_pack.py"), str(folder), str(dest)],
                          capture_output=True, timeout=300)
    if proc.returncode:
        raise ValueError((proc.stdout + proc.stderr).decode("utf-8", "replace")[-1500:])


def run(source, spec, output=None, out_spec=None, engine="auto"):
    if (output is None) != (out_spec is None):
        raise ValueError("Provide --output and --out-spec together")
    if source.suffix.lower() != ".xlsx":
        raise ValueError("Use a macro-free XLSX draft")
    if output:
        if output.suffix.lower() != ".xlsx" or out_spec.suffix.lower() != ".json":
            raise ValueError("Outputs must be an XLSX and its JSON spec")
        if any(p.exists() or p.is_symlink() or not p.parent.is_dir() for p in (output, out_spec)):
            raise ValueError("Choose two unused paths in existing directories. No files are overwritten.")
    specs = audit._validate_spec(spec)
    if any("layer" not in s for s in specs.values()):
        raise ValueError("Width fitting requires a generation spec with layer on every sheet")
    meta = xlsx_reader.inspect_xlsx_package(source)
    if {s["name"] for s in meta["sheets"]} != set(specs):
        raise ValueError("Worksheet coverage mismatch")
    report = {"passes": [], "summary": {"excel_verified": False}}
    summary = report["summary"]
    interrupted = False
    path = source
    with tempfile.TemporaryDirectory(prefix="xlsx-width-") as tmp:
        for turn in range(4):
            reason = ("Static mode requested" if engine == "static" else ", ".join(meta["risk_reasons"]))
            probe = ({"available": False, "reason": reason, "sheets": {}} if reason
                     else excel_width_probe.probe(path))
            if not probe["available"] and (engine == "excel" or (turn and summary["engine"] == "excel")):
                raise ValueError(probe["reason"] or "Excel verification unavailable")
            if not probe["available"]:
                engine = "static"
                summary.setdefault("reason", probe["reason"])
                interrupted |= bool(probe.get("failed"))
            plans, styles_part = measure(path, specs, probe)
            report["passes"].append({"sheets": plans, **{k: probe[k] for k in ("worker_pid", "excel_pid") if k in probe}})
            summary.update(engine="excel" if probe["available"] else "static", sheets=len(plans),
                           checked=sum(p["checked"] for p in plans.values()),
                           uncached=sum(p["uncached"] for p in plans.values()),
                           overflow=sum(len(p["overflow"]) for p in plans.values()))
            if any(p["errors"] for p in plans.values()):
                summary["status"] = "FAIL"
                return report
            if not any(p["changes"] for p in plans.values()):
                break
            if output and meta["high_risk"]:
                # Repacking parses the entire worksheet. Keep large jobs on the
                # streaming path and feed the plan back into the draft generator.
                summary.update(status="REVIEW", output_written=False,
                               action="Apply the reported widths during generation and recheck the draft.")
                return report
            if not output or turn == 3:
                summary["status"] = "FAIL"
                return report
            folder = Path(tmp) / str(turn)
            folder.mkdir()
            revised = folder / "fitted.xlsx"
            _stage(path, revised, spec, plans, styles_part)
            specs = audit._validate_spec(spec)
            path = revised
        summary["excel_verified"] = probe["available"] and not summary["overflow"]
        summary["status"] = "REVIEW" if interrupted or (summary["uncached"] and not summary["excel_verified"]) else "PASS"
        if output:
            with path.open("rb") as src, output.open("xb") as dst:
                shutil.copyfileobj(src, dst)
            with out_spec.open("x", encoding="utf-8") as file:
                json.dump(spec, file, indent=2, ensure_ascii=False)
            summary["output_written"] = True
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("--spec", required=True, type=Path)
    parser.add_argument("--output", type=Path)
    parser.add_argument("--out-spec", type=Path)
    parser.add_argument("--engine", choices=("auto", "excel", "static"), default="auto")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    try:
        spec = json.loads(args.spec.read_text(encoding="utf-8-sig"))
        report = run(args.source, spec, args.output, args.out_spec, args.engine)
    except (ValueError, TypeError, KeyError, IndexError, OSError, RuntimeError, ET.XMLSyntaxError, BadZipFile,
            audit.ET.ParseError, subprocess.TimeoutExpired) as exc:
        report = {"summary": {"status": "FAIL", "excel_verified": False, "reason": str(exc)}}
    print(json.dumps(report, ensure_ascii=False, indent=2 if args.json else None))
    return {"PASS": 0, "FAIL": 1, "REVIEW": 2}[report["summary"]["status"]]


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
