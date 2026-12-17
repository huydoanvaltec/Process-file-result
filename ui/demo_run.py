"""One file of the demo screen (ui.demo_server), read the way the research days chose, in one process. The
type comes from the file's bytes (ui.demo_server.sniff), not its name:

  Excel (.xlsx .xlsm)       the D8 Excel arm (bench.d8_arms.excel): python-calamine values, openpyxl formulas /
                            merges, ks-xlsx-parser blocks, the store of store.load (nothing recalculated)
  PDF                       each page's kind first (ingest.pdf_classify); native pages from the text layer
                            (ingest.pdf_store: Camelot + pdfplumber), scan / mixed pages by LocalAI's own RAG
                            reading code with OvisOCR3 (ui/localai_ocr.py in its container), the text it keeps
                            shaped by ingest.scan_store; blank pages skipped.
                            ocr=1 in meta.json reads every page that is not blank by OCR
  image (png jpg tif bmp    a scanned page, each page of a multi-page TIFF, as a scanned PDF page
  webp)

Writes into the job folder: progress.json while it runs, pages/p<N>.png (the page images the screen shows),
original/s<N>.html (each sheet of a workbook as it looks, drawn from openpyxl),
result.json = {"meta", "output": what the pipelines return, untouched, "view": the order of texts and tables on
each page, for the screen only}. Nothing is corrected.

    .venv/bin/python -m ui.demo_run <job folder>
"""

from __future__ import annotations

import html
import json
import os
import subprocess
import sys
import tempfile
import time
import traceback
import urllib.request
from pathlib import Path

DOMAIN = "sales"  # the pipelines' default domain, as in D8
# OvisOCR3 as LocalAI serves it on this machine (its vLLM); OVIS_URL / OVIS_MODEL point elsewhere
os.environ.setdefault("OVIS_URL", "http://127.0.0.1:8030/v1")
os.environ.setdefault("OVIS_MODEL", "/workspace/OvisOCR3")
VIEW_DPI = 110  # page images for the screen
LOCALAI_CONTAINER = os.environ.get("LOCALAI_OCR_CONTAINER", "localai-embedding")  # where LocalAI's RAG reading code runs
LOCALAI_DPI = 200  # the resolution LocalAI's RAG renders PDF pages at (ai.vision_toc)
MAX_PAGES = 60  # a PDF longer than this is refused: one job holds the queue for everyone


class UserError(Exception):
    """A file the demo cannot read, said in the screen's words."""


def version(dist: str) -> str | None:
    """A library's installed version; python-calamine and ks-xlsx-parser may be unpacked under out/xlsx_tools_pkgs."""
    from importlib.metadata import PackageNotFoundError, distributions
    from importlib.metadata import version as installed

    try:
        return installed(dist)
    except PackageNotFoundError:
        pkgs = Path(__file__).resolve().parent.parent / "out" / "xlsx_tools_pkgs"
        found = next(distributions(name=dist, path=[str(d) for d in pkgs.iterdir() if d.is_dir()]), None)
        return found.version if found else None


def tool(role: str, name: str, ver: str | None = None, pages: list[int] | None = None) -> dict:
    """One tool that worked on the file, for the screen: what it did (role), its name and version, on which pages."""
    return {"role": role, "name": name, **({"version": ver} if ver else {}), **({"pages": pages} if pages else {})}


def progress(job: Path, stage: str, done: int = 0, total: int = 0) -> None:
    (job / "progress.json").write_text(json.dumps({"stage": stage, "done": done, "total": total}), encoding="utf-8")


def _json(o):
    return str(o)


# ---------- Excel ----------
def read_excel(src: Path, job: Path) -> tuple[dict, dict]:
    from bench.d8_arms import excel

    progress(job, "excel")
    with tempfile.TemporaryDirectory() as t:
        dst = Path(t) / "out.json"
        excel(src, dst)
        output = json.loads(dst.read_text(encoding="utf-8"))
    try:
        original = sheet_pages(src, job / "original")
    except Exception:  # the file as it looks is only shown beside the tables: without it the tables still stand
        traceback.print_exc()
        original = {}
    tools = [
        tool("values", "python-calamine", version("python-calamine")),
        tool("formulas", "openpyxl", version("openpyxl")),
        tool("blocks", "ks-xlsx-parser", version("ks-xlsx-parser")),
        tool("tables", "store.load")]
    return output, {"original": original, "tools": tools}


MAX_SHEET_MB = 15  # a sheet's page larger than this is not shown (a browser chokes on it); its tables still are
PX_PER_CHAR = 7  # an Excel column width is in characters of the default font; about 7 px each at 11 pt
ROW_PX = 20  # Excel's default row height (15 pt)


def _style(c) -> str:
    """The look of one cell openpyxl gives: bold, fill, borders, alignment."""
    css = []
    if c.font is not None and c.font.b:
        css.append("font-weight:bold")
    fill = c.fill
    if fill is not None and fill.fill_type == "solid" and isinstance(fill.fgColor.rgb, str) and len(fill.fgColor.rgb) == 8:
        css.append(f"background:#{fill.fgColor.rgb[2:]}")
    for side in ("top", "right", "bottom", "left"):
        b = getattr(c.border, side, None)
        if b is not None and b.style:
            css.append(f"border-{side}:1px solid #555")
    if c.alignment is not None and c.alignment.horizontal in ("center", "right", "left"):
        css.append(f"text-align:{c.alignment.horizontal}")
    elif isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
        css.append("text-align:right")
    return ";".join(css)


def _text(v) -> str:
    if v is None:
        return ""
    if hasattr(v, "isoformat"):
        return v.isoformat()[:10] if getattr(v, "hour", 0) == 0 and getattr(v, "minute", 0) == 0 else v.isoformat()
    return str(v)


def sheet_pages(src: Path, out: Path) -> dict[str, str]:
    """The workbook as it looks, one HTML page per sheet, drawn from openpyxl: the values the file saved, merges,
    column widths, bold, fills, borders; hidden rows and columns left out. Sheet name -> page file in `out`."""
    import openpyxl
    from openpyxl.utils import get_column_letter

    wb = openpyxl.load_workbook(src, data_only=True)
    out.mkdir(exist_ok=True)
    pages = {}
    for i, ws in enumerate(wb.worksheets):
        if not ws.max_row or not ws.max_column:
            continue
        cols = [c for c in range(1, ws.max_column + 1)
                if not ws.column_dimensions[get_column_letter(c)].hidden]
        rows = [r for r in range(1, ws.max_row + 1) if not ws.row_dimensions[r].hidden]
        span, covered = {}, set()
        for m in ws.merged_cells.ranges:
            span[(m.min_row, m.min_col)] = (m.max_row, m.max_col)
            covered |= {(r, c) for r in range(m.min_row, m.max_row + 1) for c in range(m.min_col, m.max_col + 1)}
        widths = [round((ws.column_dimensions[get_column_letter(c)].width or 8.43) * PX_PER_CHAR) for c in cols]
        body = [f'<table style="width:{sum(widths)}px"><colgroup>'
                + "".join(f'<col style="width:{w}px">' for w in widths) + "</colgroup>"]
        shown_rows, shown_cols = set(rows), set(cols)
        for r in rows:
            h = ws.row_dimensions[r].height
            body.append(f'<tr style="height:{round(h * 4 / 3) if h else ROW_PX}px">')
            for c in cols:
                if (r, c) in covered and (r, c) not in span:
                    continue
                cell = ws.cell(row=r, column=c)
                attr = ""
                if (r, c) in span:
                    r2, c2 = span[(r, c)]
                    nr = sum(1 for x in range(r, r2 + 1) if x in shown_rows)
                    nc = sum(1 for x in range(c, c2 + 1) if x in shown_cols)
                    attr = (f' rowspan="{nr}"' if nr > 1 else "") + (f' colspan="{nc}"' if nc > 1 else "")
                style = _style(cell)
                if style:
                    attr += f' style="{style}"'
                body.append(f"<td{attr}>{html.escape(_text(cell.value))}</td>")
            body.append("</tr>")
        body.append("</table>")
        page = ("<!doctype html><html><head><meta charset=\"utf-8\"><style>body{margin:8px;background:#fff;color:#000;"
                "font:11pt sans-serif}table{border-collapse:collapse;table-layout:fixed}"
                "td{white-space:nowrap;overflow:visible;padding:0 3px;vertical-align:bottom}</style></head><body>"
                + "".join(body) + "</body></html>")
        if len(page) > MAX_SHEET_MB * 1024 * 1024:
            continue
        (out / f"s{i + 1}.html").write_text(page, encoding="utf-8")
        pages[ws.title] = f"s{i + 1}.html"
    return pages


# ---------- PDF / image ----------
def check_ocr_server() -> None:
    """The OCR server answers and serves the model named (the port may belong to another server)."""
    url, model = os.environ["OVIS_URL"], os.environ["OVIS_MODEL"]
    try:
        with urllib.request.urlopen(f"{url}/models", timeout=10) as r:
            ids = [m["id"] for m in json.load(r)["data"]]
    except OSError as e:
        raise UserError("ocr_down") from e
    if model not in ids:
        raise UserError("ocr_down")


def localai_ocr(page_pdf, pages: list[int], job: Path) -> dict[int, str]:
    """The text LocalAI keeps for each page, read by its own RAG reading code inside its container (ui/localai_ocr.py),
    as D7 and D8 measured it: one one-page PDF per page, so that the screen can count pages as they end."""
    tmp = f"/tmp/demo_{job.name}"
    docker = lambda *a: subprocess.run(["docker", *a], capture_output=True, text=True, timeout=600)
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        (t / "in").mkdir()
        for p in pages:
            page_pdf(p, t / "in" / f"p{p:04d}.pdf")
        if docker("exec", LOCALAI_CONTAINER, "mkdir", "-p", tmp).returncode:
            raise UserError("ocr_down")
        try:
            docker("cp", f"{t / 'in'}/.", f"{LOCALAI_CONTAINER}:{tmp}/in")
            progress(job, "ocr", 0, len(pages))
            with open(Path(__file__).with_name("localai_ocr.py"), "rb") as script:
                run = subprocess.Popen(["docker", "exec", "-i", "-w", "/workspace", LOCALAI_CONTAINER, "python", "-",
                                        f"{tmp}/in", f"{tmp}/out"], stdin=script, stdout=subprocess.PIPE,
                                       stderr=subprocess.STDOUT, text=True, errors="replace")
                done, tail = 0, []
                for line in run.stdout:
                    tail = (tail + [line])[-20:]
                    if line.startswith("done "):
                        done += 1
                        progress(job, "ocr", done, len(pages))
                if run.wait():
                    raise RuntimeError("LocalAI OCR: " + "".join(tail)[-400:])
            docker("cp", f"{LOCALAI_CONTAINER}:{tmp}/out/.", str(t / "out"))
        finally:
            docker("exec", LOCALAI_CONTAINER, "rm", "-rf", tmp)
        return {p: (t / "out" / f"p{p:04d}.txt").read_text(encoding="utf-8") for p in pages}


def _rename_flags(data: dict, prefix: str) -> None:
    """Flag ids of the scan store (F1, F2...) as S1, S2... so they do not clash with the text-layer store's."""
    new = {f["id"]: prefix + f["id"][1:] for f in data["flags"]}
    for f in data["flags"]:
        f["id"] = new[f["id"]]
    for pg in data["pages"]:
        for b in pg["blocks"]:
            for r in b["records"]:
                for v in r["values"].values():
                    if v.get("flags"):
                        v["flags"] = [new.get(x, x) for x in v["flags"]]
            if b.get("header_flags"):
                b["header_flags"] = [new.get(x, x) for x in b["header_flags"]]


def _top(pg: dict, table: str) -> float:
    """Where a text-layer table starts on its page: the highest box of its values, header cells and the texts
    the store keeps apart from its blocks (a one-row table has only these)."""
    tops = [v["source"]["bbox"][1] for b in pg["blocks"] if b.get("table") == table for r in b["records"]
            for v in r["values"].values() if (v.get("source") or {}).get("bbox")]
    tops += [s["bbox"][1] for b in pg["blocks"] if b.get("table") == table for c in b["columns"]
             for s in c.get("header_source") or [] if s.get("bbox")]
    tops += [t["source"]["bbox"][1] for t in pg["texts"] if t.get("table") == table and (t.get("source") or {}).get("bbox")]
    return min(tops) if tops else float("inf")


def read_pages(src: Path, job: Path, force_ocr: bool) -> tuple[dict, dict]:
    import pdfplumber
    import pypdfium2 as pdfium
    from PIL import Image, ImageSequence

    from ingest.pdf_classify import classify_page
    from ingest.pdf_store import build_pdf
    from ingest.scan_store import build_scan, parts

    pages_dir = job / "pages"
    pages_dir.mkdir(exist_ok=True)
    if src.suffix.lower() == ".pdf":
        progress(job, "classify")
        try:
            doc = pdfium.PdfDocument(str(src))
        except pdfium.PdfiumError as e:
            raise UserError("pdf_password" if "password" in str(e).lower() else "pdf_broken") from e
        n = len(doc)
        if n > MAX_PAGES:
            raise UserError("too_many_pages")
        with pdfplumber.open(src) as pl:
            routes = [classify_page(p, doc[i]) for i, p in enumerate(pl.pages)]
        for i in range(n):
            doc[i].render(scale=VIEW_DPI / 72).to_pil().save(pages_dir / f"p{i + 1}.png")
        def page_pdf(p: int, path: Path) -> None:
            one = pdfium.PdfDocument.new()
            one.import_pages(doc, [p - 1])
            one.save(str(path))
    else:  # an image is a scanned page; a TIFF from a scanner may hold several
        try:
            frames = [f.convert("RGB") for f in ImageSequence.Iterator(Image.open(src))]
        except Exception as e:
            raise UserError("image_broken") from e
        n = len(frames)
        if n > MAX_PAGES:
            raise UserError("too_many_pages")
        routes = [{"kind": "scan", "why": "ảnh"}] * n
        for i, f in enumerate(frames):
            view = f.copy()
            view.thumbnail((1400, 1400))
            view.save(pages_dir / f"p{i + 1}.png")
        def page_pdf(p: int, path: Path) -> None:  # LocalAI renders a PDF at LOCALAI_DPI: the picture keeps its pixels
            frames[p - 1].save(path, "PDF", resolution=float(LOCALAI_DPI))

    ocr = [i + 1 for i, r in enumerate(routes) if r["kind"] in ("scan", "mixed") or (force_ocr and r["kind"] == "native")]
    native = [i + 1 for i, r in enumerate(routes) if r["kind"] == "native" and i + 1 not in ocr]
    t0 = time.time()
    text_store = None
    if native:
        progress(job, "text", 0, len(native))
        text_store = build_pdf(src, None, DOMAIN)
    t_text = time.time() - t0
    texts = {}
    t0 = time.time()
    if ocr:
        check_ocr_server()
        texts = localai_ocr(page_pdf, ocr, job)
    t_ocr = time.time() - t0
    scan_store = build_scan(texts, src.name, DOMAIN) if texts else None
    if scan_store:
        _rename_flags(scan_store, "S")

    by_page = {}
    for store in (text_store, scan_store):
        for pg in (store or {}).get("pages", []):
            by_page[pg["page"]] = pg
    out_pages, layout = [], {}
    for p in range(1, n + 1):
        r = routes[p - 1]
        read_by = "ocr" if p in ocr else "text" if p in native else "none"
        pg = by_page.get(p) or {"page": p, "sheet": None, "blocks": [], "texts": [], "grids": []}
        pg = {"page": p, "kind": r["kind"], "read_by": read_by, **{k: v for k, v in pg.items() if k != "page"}}
        if p in texts:
            pg["ocr_text"] = texts[p]
            items = [{"table": f"p{p}.t{bi + 1}"} if part["type"] == "table" else {"text": part["text"]}
                     for bi, part in enumerate(parts(texts[p]))]
        else:
            items = [(t["source"].get("bbox") or [0, 0])[1:2] + [{"text": t["text"]}] for t in pg["texts"] if not t.get("table")]
            items += [[_top(pg, g["table"]), {"table": g["table"]}] for g in pg["grids"]]
            items = [x[1] for x in sorted(items, key=lambda x: x[0])]
        layout[p] = items
        out_pages.append(pg)
    flags = (text_store or {}).get("flags", []) + (scan_store or {}).get("flags", [])
    output = {"source": src.name, "kind": "pdf" if src.suffix.lower() == ".pdf" else "image", "pages": out_pages, "flags": flags}
    tools = [tool("classify", "pdfplumber + pypdfium2", f"{version('pdfplumber')} / {version('pypdfium2')}")] \
        if src.suffix.lower() == ".pdf" else []
    if native:
        tools.append(tool("text", "Camelot + pdfplumber", f"{version('camelot-py')} / {version('pdfplumber')}", native))
    if ocr:
        tools.append(tool("ocr", f"{os.environ['OVIS_MODEL'].rsplit('/', 1)[-1]} · LocalAI", None, ocr))
    if native or ocr:
        tools.append(tool("tables", "store.load"))
    view = {"tools": tools, "layout": layout, "pages": n, "seconds": {"text": round(t_text, 2), "ocr": round(t_ocr, 2)},
            "ocr_pages": len(ocr), "text_pages": len(native)}
    return output, view


def main(job: Path) -> int:
    meta = json.loads((job / "meta.json").read_text(encoding="utf-8"))
    src = job / meta["stored"]
    t0 = time.time()
    res = {"meta": {"name": meta["name"], "type": meta["type"]}}
    try:
        if meta["type"] == "excel":
            res["output"], res["view"] = read_excel(src, job)
        else:
            res["output"], res["view"] = read_pages(src, job, bool(meta.get("ocr")))
        res["status"] = "done"
    except UserError as e:
        res.update(status="error", error=str(e))
    except Exception as e:  # a reader failed: said as it is, and kept in the log
        traceback.print_exc()
        res.update(status="error", error="failed", detail=f"{type(e).__name__}: {e}"[:400])
    res["meta"]["seconds"] = round(time.time() - t0, 2)
    (job / "result.json").write_text(json.dumps(res, ensure_ascii=False, default=_json), encoding="utf-8")
    (job / "progress.json").unlink(missing_ok=True)
    return 0


if __name__ == "__main__":
    sys.exit(main(Path(sys.argv[1])))
