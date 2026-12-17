"""LibreOffice, kept only for the research benches and the test-data generators (decided 2026-12-17: the reader,
the stores, the agent and the screens run no LibreOffice; the values are the ones the file saved).

    recalculated     every formula recalculated (OOXMLRecalcMode = always), the values read back as the reader reads
                     them: the D4 benches give it to ingest.formula_layers.analyse(recalc=...)
    resolve_dynamic  the cells every INDIRECT / OFFSET call reads, computed in helper cells: the D5 benches give it
                     to ingest.relations.analyse(resolved=...)
    shown            every sheet's cells as shown (number formats, dates, Japanese locale) and the file printed to
                     PDF: the D6 Excel map (ingest.pdf_excel) and the D2 Excel pages
"""

from __future__ import annotations

import csv
import os
import shutil
import subprocess
import tempfile
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

from ingest.formula_layers import PKGS, read_values
from ingest.relations import Workbook, calls, is_number, key, operands, rect, split_ref

XCU = ('<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry" '
       'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
       '<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse">'
       '<value>0</value></prop></item></oor:items>')
JA = "1041"  # LibreOffice language id for Japanese: dates and number formats shown as Japanese Excel shows them


def soffice() -> str:
    """$SOFFICE, the PATH, or the build unpacked under out/xlsx_tools_pkgs (bench.xlsx_tools)."""
    unpacked = sorted(PKGS.glob("libreoffice/opt/*/program/soffice"))
    found = os.environ.get("SOFFICE") or shutil.which("soffice") or shutil.which("libreoffice") or \
        (str(unpacked[-1]) if unpacked else None)
    if not found:
        raise RuntimeError("LibreOffice not found (set SOFFICE)")
    return found


def recalculated(path: Path) -> dict[tuple[str, str], object]:
    """LibreOffice opens the file, recalculates every formula and saves it; the values are read back."""
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        shutil.copy(path, t / "book.xlsx")  # LibreOffice does not open some paths with spaces / Japanese
        prof = t / "profile"
        (prof / "user").mkdir(parents=True)
        (prof / "user" / "registrymodifications.xcu").write_text(XCU)
        subprocess.run([soffice(), "--headless", f"-env:UserInstallation=file://{prof}", "--convert-to", "xlsx",
                        "--outdir", str(t / "o"), str(t / "book.xlsx")], capture_output=True, timeout=300)
        if not (t / "o" / "book.xlsx").exists():
            raise RuntimeError("LibreOffice did not write the recalculated file")
        return read_values(t / "o" / "book.xlsx")


def resolve_dynamic(wb: Workbook) -> dict[str, list[str]]:
    """{formula cell: keys of the cells its INDIRECT / OFFSET calls read}, computed by LibreOffice."""
    asks = []  # (formula cell, sheet, call)
    for t, f in wb.formulas.items():
        here = t.rsplit("!", 1)[0]
        texts = [f] + [wb.name(here, x) or "" for x in operands(f) if rect(split_ref(x, here)[1]) is None]
        for text in texts:
            for c in calls(text):
                asks.append((t, here, c))
    if not asks:
        return {}
    book = openpyxl.load_workbook(wb.path)
    with tempfile.TemporaryDirectory() as tmp:
        place = {}
        for i, (t, here, c) in enumerate(asks):
            ws = book[here]
            row = ws.max_row + 5 if i == 0 or asks[i - 1][1] != here else place[i - 1][1] + 1
            for j, fn in enumerate(("ROW", "COLUMN", "ROWS", "COLUMNS", "_xlfn.SHEET")):
                ws.cell(row=row, column=1 + j).value = f"={fn}({c})"
            place[i] = (here, row)
        book.save(Path(tmp) / "helper.xlsx")
        vals = recalculated(Path(tmp) / "helper.xlsx")
    out: dict[str, list[str]] = {}
    for i, (t, here, c) in enumerate(asks):
        s, row = place[i]
        got = [vals.get((s, f"{get_column_letter(1 + j)}{row}")) for j in range(5)]
        if not all(is_number(v) for v in got):
            continue  # LibreOffice could not compute the call: the cell stays flagged, nothing is guessed
        r, c1, n, m, sh = (int(v) for v in got)
        if 1 <= sh <= len(wb.sheets):
            out.setdefault(t, []).append(key(wb.sheets[sh - 1], (r, c1, r + n - 1, c1 + m - 1)))
    return out


def shown(xlsx: Path, tmp: Path) -> tuple[dict[str, dict[tuple[int, int], str]], Path | None]:
    """Every sheet's cells as shown (sheet name -> (row, col) -> text), and the file printed to PDF."""
    so = soffice()
    # C.UTF-8, as bench/make_excel_fake.py: where ja_JP is not installed, LANG=ja_JP.UTF-8 leaves LibreOffice unable
    # to load a path with Japanese characters or to write a CSV named after a Japanese sheet, without an error. The
    # CSV filter itself is set to Japanese (JA)
    env = {**os.environ, "LANG": "C.UTF-8", "LC_ALL": "C.UTF-8"}
    common = [so, "--headless", f"-env:UserInstallation=file://{tmp}/profile"]
    out = ["--outdir", str(tmp), str(xlsx)]  # --outdir must follow --convert-to directly
    # CSV filter: comma, quote, UTF-8, from row 1, language Japanese, ..., save as shown, ..., every sheet (-1)
    subprocess.run(common + ["--convert-to", f"csv:Text - txt - csv (StarCalc):44,34,76,1,,{JA},false,true,true,false,false,-1"] + out,
                   env=env, capture_output=True, timeout=300, check=True)
    # each sheet on one page (LibreOffice's own option), so page N of the images is sheet N of the result
    subprocess.run(common + ["--convert-to", 'pdf:calc_pdf_Export:{"SinglePageSheets":{"type":"boolean","value":"true"}}'] + out,
                   env=env, capture_output=True, timeout=300, check=True)
    sheets = {}
    for f in tmp.glob(f"{xlsx.stem}-*.csv"):
        cells = {}
        with f.open(encoding="utf-8") as fh:
            for r, row in enumerate(csv.reader(fh), 1):
                for c, v in enumerate(row, 1):
                    if v.strip():
                        cells[(r, c)] = v
        sheets[f.stem[len(xlsx.stem) + 1:]] = cells
    pdf = tmp / f"{xlsx.stem}.pdf"
    return sheets, pdf if pdf.exists() else None


def shown_cells(xlsx: Path) -> dict[str, dict[tuple[int, int], str]]:
    """Every sheet's cells as shown, without the PDF (what ingest.pdf_excel.map_pages and pdf_store take)."""
    with tempfile.TemporaryDirectory() as t:
        return shown(xlsx, Path(t))[0]
