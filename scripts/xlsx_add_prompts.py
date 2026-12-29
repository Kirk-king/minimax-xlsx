#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""Attach short field definitions as Excel input messages in a temporary OOXML directory.

Usage: xlsx_add_prompts.py UNPACKED --spec spec.json
Write only the body. Remove a legacy title only when it repeats the field label
and the enabled message exactly matches the plan. Preflight all selected headers.
"""
import argparse
import json
from pathlib import Path
import sys
import tempfile

from lxml import etree as ET

if __package__:
    from . import style_audit as audit
    from .ooxml_check import WORKSHEET_ORDER
else:
    import style_audit as audit
    from ooxml_check import WORKSHEET_ORDER

Q = audit.NSP
MESSAGE = {"showInputMessage", "promptTitle", "prompt"}


def _group(root):
    tag = "dataValidations"
    group = root.find(Q + tag)
    if group is not None:
        return group
    group = ET.Element(Q + tag)
    for i, child in enumerate(root):
        if isinstance(child.tag, str) and WORKSHEET_ORDER.get(ET.QName(child).localname, -1) > WORKSHEET_ORDER[tag]:
            root.insert(i, group)
            break
    else:
        root.append(group)
    return group


def _protected(rule):
    """All attributes except input messages plus every validation formula and extension."""
    return ({k: v for k, v in rule.attrib.items() if k not in MESSAGE},
            [ET.tostring(child, with_tail=False) for child in rule])


def _prepare(root, sheet, shared):
    prompts = sheet["header_prompts"]
    for _, ref, raw in audit.misplaced_prompts(root, sheet):
        raise ValueError(f"{sheet['name']}!{ref}: existing non-header input message ({raw}) retained. "
                         "Review before adding header definitions.")
    rules = audit.prompt_rules(root, sheet)
    cells = {}
    for row in root.iter(Q + "row"):
        for c in row.iterchildren(Q + "c"):
            ref = c.get("r")
            if ref in prompts:
                if ref in cells:
                    raise ValueError(f"{sheet['name']}!{ref}: duplicate target cell")
                cells[ref] = c
    group = _group(root)
    original = [(rule, _protected(rule)) for rule in group.findall(Q + "dataValidation")]
    changes = 0
    for ref, body in prompts.items():
        label = audit.prompt_header(sheet, ref, cells, shared)
        problem = audit.prompt_body_error(label, body)
        if problem:
            raise ValueError(f"{sheet['name']}!{ref}: {problem}")
        if audit.long_prompt(body):
            raise ValueError(f"{sheet['name']}!{ref}: move the complete definition to side_definitions. "
                             "Do not truncate it or create a second copy.")
        rule = rules[ref]
        if rule is None:
            rule = ET.SubElement(group, Q + "dataValidation", type="none", sqref=ref,
                                 showErrorMessage="0", allowBlank="1")
        elif rule.get("promptTitle") or rule.get("prompt"):
            if (rule.get("promptTitle", "") not in ("", label) or rule.get("prompt") != body
                    or not audit._truth(rule.get("showInputMessage"))):
                raise ValueError(f"{sheet['name']}!{ref}: existing input message retained. Review before changing it.")
            if "promptTitle" in rule.attrib:
                del rule.attrib["promptTitle"]
                changes += 1
            continue
        rule.attrib.pop("promptTitle", None)
        rule.attrib.update({"showInputMessage": "1", "prompt": body})
        changes += 1
    if changes:
        group.set("count", str(len(group.findall(Q + "dataValidation"))))
        if any(_protected(rule) != saved for rule, saved in original):
            raise ValueError(f"{sheet['name']}: original validation constraints changed")
    return changes


def add_prompts(directory, spec):
    directory = Path(directory).resolve()
    if not directory.is_dir():
        raise ValueError("Use an unpacked working copy")
    sheets = audit._validate_spec(spec)
    pkg = audit.Package(directory)
    workbook, rels, parts = pkg.workbook()
    if {name for name, _ in parts} != set(sheets) or len(parts) != len(sheets):
        raise ValueError("Spec must cover every worksheet exactly once")
    selected = [(name, part) for name, part in parts if sheets[name].get("header_prompts")]
    total = sum(len(sheets[name]["header_prompts"]) for name, _ in selected)
    result = dict(sheets=len(selected), expected=total, written=0)
    if not selected:
        return result
    shared = []
    sp = audit._part_by_type(pkg, workbook, rels, "sharedStrings", "xl/sharedStrings.xml")
    if sp:
        shared = ["".join(t.text or "" for t in si.iter(Q + "t"))
                  for si in pkg.xml(sp).findall(Q + "si")]
    parser = ET.XMLParser(resolve_entities=False, load_dtd=False, no_network=True)
    # Stage beside the package. A conflict on another sheet leaves every part intact.
    with tempfile.TemporaryDirectory(prefix=".header-messages-", dir=directory.parent) as tmp:
        staged = []
        for idx, (name, part) in enumerate(selected):
            source = (directory / part).resolve()
            if not source.is_relative_to(directory) or source in [p for p, _, _ in staged]:
                raise ValueError(f"Invalid worksheet path for {name}")
            state = source.stat()
            doc = ET.parse(str(source), parser)
            changed = _prepare(doc.getroot(), sheets[name], shared)
            if not changed:
                continue
            dest = Path(tmp) / f"{idx}.xml"
            doc.write(str(dest), encoding="UTF-8", xml_declaration=True, standalone=True)
            staged.append((source, dest, state.st_mtime_ns))
            result["written"] += changed
        if any(source.stat().st_mtime_ns != stamp for source, _, stamp in staged):
            raise ValueError("A target sheet changed during processing")
        for source, dest, _ in staged:
            dest.replace(source)
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    parser.add_argument("--spec", type=Path, required=True)
    args = parser.parse_args()
    try:
        result = add_prompts(args.directory, json.loads(args.spec.read_text(encoding="utf-8-sig")))
    except (OSError, ValueError, TypeError, KeyError, ET.XMLSyntaxError, audit.ET.ParseError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    print(json.dumps(result))
    return 0


if __name__ == "__main__":
    sys.exit(main())
