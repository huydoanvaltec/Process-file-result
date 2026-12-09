"""D10: the whole unopened workbook set (data/holdout_excel: 20 workbooks, their native PDFs, their scans) read once
by the pipeline the research days chose, the way the demo screen (ui.demo_run) reads a file. Nothing here is new
reading code: the arms are bench.d8_arms (Excel; PDF through ingest.pdf_store, which reads only the pages
ingest.pdf_classify routes to the text layer), and the OCR is LocalAI's own RAG reading code with OvisOCR3 in its
container (ui/localai_ocr.py, as the demo calls it).

    .venv/bin/python -m bench.run_d10 [<set dir> <out dir>]   (default data/holdout_excel, out/d10; another set dir
                                                               with the same layout is for trying the runner on dev)
  -> out/d10/three/{excel,pdf,scan}/  the 96 pages that exist as Excel, PDF and scan (scan page N = PDF page N)
     out/d10/three/perf.json          D8's shape, so out/d8h/score_holdout.py scores it unchanged
     out/d10/two/                     the 145 PDF pages beyond the scans (B4 p13-143, C5 p13-26): Excel and PDF only;
                                      excel/ and pdf/ link to three's, scan/ holds empty pages (its column is not read)
     out/d10/classify.json            the kind of every page of the 20 PDFs and 20 scans, with ms per page

Each page is routed by its kind: native -> text layer, scan / mixed -> OCR, blank -> not read. A scan page that is
classified native is not OCR'd (as the pipeline would do); the scores show it.
Time and memory as D8 (bench.run_d8.timed, /usr/bin/time per arm process); OCR seconds per page from the moment
LocalAI's script reports each page done; GPU memory sampled every 0.5 s while it reads.
"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from bench.run_d8 import GpuSampler, gpu_used, timed

ROOT = Path(__file__).resolve().parent.parent
BASE = ROOT / "data" / "holdout_excel"
OUT = ROOT / "out" / "d10"
CONTAINER = "localai-embedding"  # where LocalAI's RAG reading code runs (ui.demo_run LOCALAI_CONTAINER)


def books() -> list[tuple[str, Path]]:
    return [(p.stem, p) for p in sorted(BASE.iterdir()) if p.suffix.lower() in (".xlsx", ".xls")]


def classify_all() -> dict:
    from ingest.pdf_classify import classify

    out = {}
    for pdf in sorted((BASE / "pdf").glob("*.pdf")) + sorted((BASE / "scan").glob("*.pdf")):
        t0 = time.time()
        c = classify(pdf)
        c["ms_per_page"] = round((time.time() - t0) * 1000 / len(c["pages"]), 1)
        out[f"{pdf.parent.name}/{pdf.name}"] = c
        print("classify", pdf.name, c["kind"], c["ms_per_page"], "ms/page", flush=True)
    return out


def ocr(pages: list[tuple[str, int]], log: Path) -> tuple[dict, dict]:
    """[(scan stem, page)] -> ({name: text}, {name: seconds}), one one-page PDF each, read in one call of LocalAI's
    script so that the model stays warm; a page's seconds run from the previous page's end to its own."""
    import pypdfium2 as pdfium

    tmp = "/tmp/d10_ocr"
    docker = lambda *a: subprocess.run(["docker", *a], capture_output=True, text=True, timeout=600)
    texts, secs = {}, {}
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        (t / "in").mkdir()
        docs = {}
        for stem, p in pages:
            doc = docs.setdefault(stem, pdfium.PdfDocument(str(BASE / "scan" / f"{stem}.pdf")))
            one = pdfium.PdfDocument.new()
            one.import_pages(doc, [p - 1])
            one.save(str(t / "in" / f"{stem}__p{p}.pdf"))
        docker("exec", CONTAINER, "rm", "-rf", tmp)
        docker("exec", CONTAINER, "mkdir", "-p", tmp)
        docker("cp", f"{t / 'in'}/.", f"{CONTAINER}:{tmp}/in")
        with open(ROOT / "ui" / "localai_ocr.py", "rb") as script, log.open("a", encoding="utf-8") as lf:
            run = subprocess.Popen(["docker", "exec", "-i", "-w", "/workspace", CONTAINER, "python", "-",
                                    f"{tmp}/in", f"{tmp}/out"], stdin=script, stdout=subprocess.PIPE,
                                   stderr=subprocess.STDOUT, text=True, errors="replace")
            last = time.time()
            for line in run.stdout:
                lf.write(line)
                if line.startswith("done "):
                    now = time.time()
                    secs[line.split(" ", 1)[1].strip()] = round(now - last, 2)
                    last = now
                    print(line.strip(), secs[line.split(" ", 1)[1].strip()], "s", flush=True)
            if run.wait():
                raise RuntimeError("LocalAI OCR failed, see " + str(log))
        docker("cp", f"{CONTAINER}:{tmp}/out/.", str(t / "out"))
        docker("exec", CONTAINER, "rm", "-rf", tmp)
        for f in (t / "out").glob("*.txt"):
            texts[f.stem] = f.read_text(encoding="utf-8")
    return texts, secs


def vllm_mb() -> int | None:
    """GPU memory held by LocalAI's vLLM process (the OCR server stays up between files)."""
    q = subprocess.run(["nvidia-smi", "--query-compute-apps=pid,used_memory", "--format=csv,noheader,nounits"],
                       capture_output=True, text=True).stdout
    used = [int(x.split(",")[1]) for x in q.splitlines() if x.strip()]
    return max(used) if used else None


def main() -> None:
    three, two = OUT / "three", OUT / "two"
    for d in ("excel", "pdf", "scan", "ocr"):
        (three / d).mkdir(parents=True, exist_ok=True)
    (two / "scan").mkdir(parents=True, exist_ok=True)
    for d in ("excel", "pdf"):
        if not (two / d).exists():
            (two / d).symlink_to(three / d)
    log = three / "run.log"
    log.write_text("", encoding="utf-8")

    cls = classify_all()
    (OUT / "classify.json").write_text(json.dumps(cls, ensure_ascii=False, indent=1), encoding="utf-8")

    perf = {"set": "d10_three", "excel": {}, "pdf": {}, "scan": {}, "ocr": {}, "pages": {}}
    perf2 = {"set": "d10_two", "excel": perf["excel"], "pdf": perf["pdf"], "scan": {}, "ocr": {}, "pages": {}}
    want, routes = [], {}
    for book, _ in books():
        stem = f"{book}_scan"
        for p in cls[f"scan/{stem}.pdf"]["pages"]:
            routes[f"{stem}__p{p['page']}"] = p["kind"]
            if p["kind"] in ("scan", "mixed"):
                want.append((stem, p["page"]))

    before, held = gpu_used(), vllm_mb()
    s = GpuSampler()
    s.start()
    t0 = time.time()
    texts, secs = ocr(want, log)
    s.stop.set()
    s.join()
    perf["gpu"] = {"mb_before_reading": before, "mb_vllm_holds": held, "mb_peak_reading": s.peak,
                   "mb_peak_over_before": s.peak - before, "wall_sec_all_pages": round(time.time() - t0, 1),
                   "note": "OvisOCR3 is served by LocalAI's vLLM, up before the run"}
    for name, text in texts.items():
        (three / "ocr" / f"{name}.txt").write_text(text, encoding="utf-8")

    for book, xlsx in books():
        perf["excel"][book] = timed(["excel", str(xlsx), str(three / "excel" / f"{book}.json")], log)
        pdf = BASE / "pdf" / f"{book}.pdf"
        perf["pdf"][book] = timed(["pdf", str(pdf), str(three / "pdf" / f"{book}.json")], log)
        perf["pdf"][book]["pages"] = len(cls[f"pdf/{pdf.name}"]["pages"])
        n_scan = len(cls[f"scan/{book}_scan.pdf"]["pages"])
        for p in range(1, perf["pdf"][book]["pages"] + 1):
            name = f"{book}_scan__p{p}"
            if p > n_scan:
                perf2["pages"][name] = {"book": book, "page": p, "level": "d10"}
                (two / "scan" / f"{name}.json").write_text('{"pages": []}', encoding="utf-8")
                continue
            perf["pages"][name] = {"book": book, "page": p, "level": "d10", "route": routes[name]}
            final = three / "ocr" / f"{name}.txt"
            if not final.exists():
                perf["scan"][name] = {"ok": routes[name] not in ("scan", "mixed"), "error": [f"not OCR'd ({routes[name]})"]}
                (three / "scan" / f"{name}.json").write_text('{"pages": []}', encoding="utf-8")
                continue
            perf["ocr"][name] = {"sec": secs.get(name)}
            perf["scan"][name] = timed(["scan", str(three / "scan" / f"{name}.json"), f"{p}={final}"], log)
        print(book, perf["excel"][book].get("sec"), perf["pdf"][book].get("sec"), flush=True)

    (three / "perf.json").write_text(json.dumps(perf, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    (two / "perf.json").write_text(json.dumps(perf2, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    bad = [f"{a}:{k}" for a in ("excel", "pdf", "scan") for k, v in perf[a].items() if not v.get("ok")]
    print(f"{len(perf['pages'])} + {len(perf2['pages'])} pages; failed: {bad or 'none'}")


if __name__ == "__main__":
    if len(sys.argv) == 3:
        BASE, OUT = Path(sys.argv[1]).resolve(), Path(sys.argv[2]).resolve()
    main()
