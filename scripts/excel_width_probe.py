#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""Read numeric display text in a private Excel process. No workbook is saved."""

from collections import defaultdict
import json
import math
from pathlib import Path
import re
import subprocess
import sys
import time
import unicodedata
import xml.etree.ElementTree as ET
import zipfile


def _unavailable(reason, failed=False):
    return {"available": False, "reason": reason, "sheets": {}, "failed": failed}


def probe(path, timeout=180):
    """Return display peaks and hash overflows by sheet. Widths are Excel ColumnWidth units."""
    if sys.platform != "win32":
        return _unavailable("Windows desktop Excel unavailable")
    if not 0 < timeout <= 300:
        raise ValueError("Excel probe timeout must be in (0, 300] seconds")
    cmd = [sys.executable, "-B", str(Path(__file__).resolve()), "--worker", str(Path(path).resolve())]
    with subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                          creationflags=subprocess.CREATE_NO_WINDOW) as worker:
        try:
            output, _ = worker.communicate(timeout=timeout)
        except subprocess.TimeoutExpired:
            # The worker owns the sole handle to a kill-on-close job for its Excel instance.
            worker.kill()
            output, _ = worker.communicate()
            result = _unavailable(f"Excel probe timed out after {timeout}s", failed=True)
        else:
            try:
                result = json.loads(output.splitlines()[-1])
                if worker.returncode or "available" not in result:
                    raise ValueError
            except (ValueError, IndexError, TypeError):
                result = _unavailable("Excel worker failed", failed=True)
        result["worker_pid"] = worker.pid
        if output.startswith(b"excel_pid="):
            import win32process
            pid = int(output.splitlines()[0].split(b"=")[1])
            # Job object termination is asynchronous. Verify exit without killing by PID.
            deadline = time.monotonic() + 4
            while pid in win32process.EnumProcesses():
                if time.monotonic() > deadline:
                    raise RuntimeError(f"Excel worker {worker.pid} exited but Excel PID {pid} is still running")
                time.sleep(0.05)
            result["excel_pid"] = pid
        return result


def _numeric_columns(source):
    """Sparse physical addresses only. A styled exterior can make UsedRange enormous."""
    from xlsx_reader import SPREADSHEET_NS
    q = "{" + SPREADSHEET_NS + "}"
    cols = defaultdict(list)
    for _, node in ET.iterparse(source):
        if node.tag == q + "row":
            node.clear()
        elif node.tag == q + "c":
            if node.find(q + "f") is not None or (node.get("t", "n") in ("n", "d")
                                                  and node.find(q + "v") is not None):
                col, row = re.fullmatch(r"([A-Z]+)(\d+)", node.attrib["r"]).groups()
                cols[col].append(int(row))
            node.clear()
    return cols


def _score(text, size, bold):
    units = sum(2 if unicodedata.east_asian_width(c) in ("W", "F") else 1
                for c in re.sub(r"\s+", " ", text.strip()))
    return units * size / 11 * (1.1 if bold else 1)


def _column(sheet, col, rows, report):
    column = sheet.Range(f"{col}1").EntireColumn
    if column.Hidden:
        return
    overflow = {}
    best = 0

    def consider(ref, text, value, bold, size):
        nonlocal best
        score = _score(text, size, bold)
        if score > best:
            best = score
            report["peaks"][col] = dict(ref=ref, text=text, value=value, size=size, bold=bold)

    # Read this column at its initial width before any trial expansion.
    start = 0
    while start < len(rows):
        end = start + 1
        while end < len(rows) and rows[end] - rows[start] < 1024:
            end += 1
        block = sheet.Range(f"{col}{rows[start]}:{col}{rows[end - 1]}")
        values = block.Value2
        if end == start + 1:
            values = ((values,),)
        font = block.Font
        bold, size = font.Bold, font.Size
        for row in rows[start:end]:
            ref = f"{col}{row}"
            value = values[row - rows[start]][0]
            if type(value) not in (float, int):  # text including literal hashes, bool or blank
                continue
            cell = sheet.Range(ref)
            text = cell.Text or ""
            if type(value) is int and value < -2_000_000_000 and text.startswith("#"):
                report["invalid"][ref] = "Excel error " + text
                continue
            report["checked"] += 1
            if not text.strip():  # hidden sections such as ;;;
                continue
            cell_bold = bool(bold if bold is not None else cell.Font.Bold)
            cell_size = float(size if size is not None else cell.Font.Size)
            if re.fullmatch(r"#+", text.strip()):
                overflow[ref] = (value, cell_bold, cell_size)
            else:
                consider(ref, text, value, cell_bold, cell_size)
        start = end

    if not overflow:
        return
    original = column.ColumnWidth
    try:
        width = original
        while overflow:
            width = min(255, max(10, math.ceil(width * 1.25), width + 1))
            column.ColumnWidth = width
            actual = column.ColumnWidth
            for ref, (value, bold, size) in list(overflow.items()):
                cell = sheet.Range(ref)
                text = cell.Text or ""
                if text.strip() and not re.fullmatch(r"#+", text.strip()):
                    report["overflow"][ref] = actual
                    consider(ref, text, value, bold, size)
                    del overflow[ref]
                elif width == 255:
                    date = re.search(r"[ymdhs]", re.sub(r'"[^"]*"', "", str(cell.NumberFormat)), re.I)
                    report["invalid"][ref] = ("negative date/time" if value < 0 and date
                                              else "hashes persist at maximum width, check number format")
                    del overflow[ref]
    finally:
        column.ColumnWidth = original


def _excel_job(pid):
    """Keep COM-launched Excel within the worker's lifetime, including forced timeout."""
    import win32api
    import win32con
    import win32job
    job = win32job.CreateJobObject(None, "")
    kind = win32job.JobObjectExtendedLimitInformation
    info = win32job.QueryInformationJobObject(job, kind)
    info["BasicLimitInformation"]["LimitFlags"] |= win32job.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
    win32job.SetInformationJobObject(job, kind, info)
    handle = win32api.OpenProcess(win32con.PROCESS_SET_QUOTA | win32con.PROCESS_TERMINATE, False, pid)
    try:
        win32job.AssignProcessToJobObject(job, handle)
    finally:
        handle.Close()
    return job


def _run(path):
    from xlsx_reader import inspect_xlsx_package
    if path.suffix.lower() != ".xlsx":
        return _unavailable("Automatic Excel probing requires a macro-free .xlsx")
    meta = inspect_xlsx_package(path)
    if meta["high_risk"]:
        return _unavailable(", ".join(meta["risk_reasons"]))
    with zipfile.ZipFile(path) as z:
        if any(name.lower().startswith(("xl/vba", "xl/macrosheets/", "xl/activex/",
                                        "xl/querytables/", "xl/connections", "xl/externallinks/"))
               for name in z.namelist()) or b"macroenabled" in z.read("[Content_Types].xml").lower():
            return _unavailable("Macros, controls or data links require separate review")

        try:
            import win32process
            from win32com.client import DispatchEx
        except ImportError:
            return _unavailable("pywin32 unavailable")
        before = set(win32process.EnumProcesses())
        try:
            app = DispatchEx("Excel.Application")
        except Exception as exc:
            return _unavailable(f"Desktop Excel unavailable: {exc}")
        pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
        if pid in before:
            return _unavailable("Could not isolate a new Excel process")
        job = book = None
        try:
            job = _excel_job(pid)
            print(f"excel_pid={pid}", flush=True)
            app.Visible = app.DisplayAlerts = app.EnableEvents = app.AskToUpdateLinks = False
            app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            book = app.Workbooks.Open(str(path), ReadOnly=True, UpdateLinks=0, AddToMru=False,
                                      IgnoreReadOnlyRecommended=True, CorruptLoad=0)
            if not book.ReadOnly or book.Worksheets.Count != len(meta["sheets"]):
                raise ValueError("Unexpected workbook state")
            app.Calculation = -4105  # xlCalculationAutomatic, including data tables
            app.CalculateFullRebuild()
            while app.CalculationState != 0:  # xlDone. The parent enforces the time limit.
                # ForceFullCalculation keeps xlPending set even after a synchronous
                # rebuild. Only accept that state for a ready, fully rebuilt book.
                if (app.CalculationState == 2 and book.ForceFullCalculation and app.Ready
                        and book.CalculationVersion == app.CalculationVersion):
                    break
                time.sleep(0.05)
            app.Calculation = -4135  # keep volatile results stable during width trials
            sheets = {}
            for item in meta["sheets"]:
                sheet = book.Worksheets(item["name"])
                report = sheets[item["name"]] = {"checked": 0, "overflow": {}, "invalid": {}, "peaks": {}}
                with z.open(item["part"]) as source:
                    for col, rows in _numeric_columns(source).items():
                        _column(sheet, col, rows, report)
            return {"available": True, "reason": "", "sheets": sheets}
        finally:
            try:
                if book is not None:
                    book.Close(SaveChanges=False)
            finally:
                try:
                    app.Quit()
                finally:
                    if job:
                        job.Close()


if __name__ == "__main__" and len(sys.argv) == 3 and sys.argv[1] == "--worker":
    try:
        result = _run(Path(sys.argv[2]))
    except Exception as exc:
        result = _unavailable(f"Excel display check failed ({type(exc).__name__}): {exc}", failed=True)
    print(json.dumps(result, ensure_ascii=True))
