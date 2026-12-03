"""D8: read the same pages as xlsx, native PDF and scan (bench/d8_arms.py), with each arm's time and memory.

    .venv/bin/python -m bench.run_d8 dev        the 45 scanned pages of D7's dev set (out/d7/picks.json); the scan
                                                arm uses the OvisOCR3 reads D7 made of them (no GPU)
    .venv/bin/python -m bench.run_d8 holdout    the 30 pages of bench/d8_holdout_pages.txt (data/holdout_excel); the
                                                scan arm runs OvisOCR3 through LocalAI's RAG reading code once
                                                (bench/d8_ocr_holdout.sh), sampling the GPU memory meanwhile
  -> out/d8/<set>/{excel,pdf,scan}/<name>.json, out/d8/<set>/perf.json

Time and peak memory: each arm is one process under /usr/bin/time (wall seconds, maximum resident set). The Excel
and PDF arms read a whole file once; the scan arm's OCR is one model call per page, its time is LocalAI's own
(calls.json → sec), the shaping of the OCR text is timed as a process like the other arms. GPU: nvidia-smi
every 0.5 s while the OCR runs; the memory the OCR server holds is the GPU memory used once it is up minus before.
"""

from __future__ import annotations

import json
import subprocess
import sys
import threading
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PY = str(ROOT / ".venv" / "bin" / "python")


def timed(args: list[str], log: Path) -> dict:
    t = subprocess.run(["/usr/bin/time", "-f", "TIME %e %M", PY, "-m", "bench.d8_arms", *args],
                       cwd=ROOT, capture_output=True, text=True)
    with log.open("a", encoding="utf-8") as f:
        f.write(f"$ {' '.join(args)}\n{t.stderr}\n")
    line = next((l for l in t.stderr.splitlines()[::-1] if l.startswith("TIME ")), None)
    sec, kb = (float(line.split()[1]), int(line.split()[2])) if line else (None, None)
    return {"ok": t.returncode == 0, "sec": sec, "max_rss_mb": round(kb / 1024, 1) if kb else None,
            **({} if t.returncode == 0 else {"error": t.stderr.strip().splitlines()[-1:]})}


def gpu_used() -> int:
    out = subprocess.run(["nvidia-smi", "--query-gpu=memory.used", "--format=csv,noheader,nounits"],
                         capture_output=True, text=True).stdout
    return sum(int(x) for x in out.split())


class GpuSampler(threading.Thread):
    def __init__(self):
        super().__init__(daemon=True)
        self.peak, self.stop = 0, threading.Event()

    def run(self):
        while not self.stop.is_set():
            self.peak = max(self.peak, gpu_used())
            time.sleep(0.5)


def dev_items() -> list[dict]:
    picks = json.loads((ROOT / "out/d7/picks.json").read_text(encoding="utf-8"))["picks"]
    trip = {t["id"]: t for t in json.loads((ROOT / "data/excel_fake/pdf/index.json").read_text(encoding="utf-8"))["triplets"]}
    out = []
    for p in picks:
        t = trip[p["id"]]
        run = ROOT / "out/localai_hy" / f"d7_ovis_{p['level']}" / "rag" / p["name"]
        out.append({"name": f"{p['name']}__{p['level']}", "book": p["id"].replace("/", "__"), "page": p["page"], "level": p["level"],
                    "xlsx": ROOT / t["xlsx"], "pdf": ROOT / t["native_pdf"], "ocr": run})
    return out


def holdout_items() -> list[dict]:
    base = ROOT / "data/holdout_excel"
    out = []
    for line in (ROOT / "bench/d8_holdout_pages.txt").read_text(encoding="utf-8").splitlines():
        if not line.strip() or line.startswith("#"):
            continue
        stem, *pages = line.split()
        book = stem.removesuffix("_scan")
        xlsx = next(p for p in (base / f"{book}.xlsx", base / f"{book}.xls") if p.exists())
        for pg in pages:
            name = f"{stem}__p{pg}"
            out.append({"name": name, "book": book, "page": int(pg), "level": "holdout", "xlsx": xlsx,
                        "pdf": base / "pdf" / f"{book}.pdf",
                        "ocr": ROOT / "out/localai_hy/d8h_ovis/rag" / name})
    return out


def run_ocr_holdout(perf: dict) -> None:
    before = gpu_used()
    subprocess.run(["bash", "bench/d8_ocr_holdout.sh", "serve"], cwd=ROOT, check=True)
    up = gpu_used()
    s = GpuSampler()
    s.start()
    t0 = time.time()
    subprocess.run(["bash", "bench/d8_ocr_holdout.sh", "read"], cwd=ROOT, check=True)
    s.stop.set()
    s.join()
    subprocess.run(["bash", "bench/d8_ocr_holdout.sh", "stop"], cwd=ROOT, check=True)
    perf["gpu"] = {"mb_before_server": before, "mb_server_up": up, "mb_peak_reading": s.peak,
                   "mb_server_holds": up - before, "mb_peak_over_before": s.peak - before,
                   "wall_sec_all_pages": round(time.time() - t0, 1)}


def main(which: str) -> None:
    items = dev_items() if which == "dev" else holdout_items()
    out = ROOT / "out" / "d8" / which
    for d in ("excel", "pdf", "scan"):
        (out / d).mkdir(parents=True, exist_ok=True)
    log = out / "run.log"
    log.write_text("", encoding="utf-8")
    perf = {"set": which, "excel": {}, "pdf": {}, "scan": {}, "ocr": {}, "pages": {}}
    if which == "holdout":
        run_ocr_holdout(perf)
    for it in items:
        perf["pages"][it["name"]] = {"book": it["book"], "page": it["page"], "level": it["level"]}
        if it["book"] not in perf["excel"]:
            perf["excel"][it["book"]] = timed(["excel", str(it["xlsx"]), str(out / "excel" / f"{it['book']}.json")], log)
            perf["pdf"][it["book"]] = timed(["pdf", str(it["pdf"]), str(out / "pdf" / f"{it['book']}.json")], log)
            pages = subprocess.run(["pdfinfo", str(it["pdf"])], capture_output=True, text=True).stdout
            perf["pdf"][it["book"]]["pages"] = int(next(l.split()[1] for l in pages.splitlines() if l.startswith("Pages:")))
        final = it["ocr"] / "final.txt"
        if not final.exists():
            perf["scan"][it["name"]] = {"ok": False, "error": ["no OCR output"]}
            continue
        calls = json.loads((it["ocr"] / "calls.json").read_text(encoding="utf-8"))
        perf["ocr"][it["name"]] = {"sec": calls.get("sec"), "error": calls.get("error"),
                                   "cut": sum(c.get("finish") not in (None, "stop") for c in calls["calls"] if "finish" in c)}
        perf["scan"][it["name"]] = timed(["scan", str(out / "scan" / f"{it['name']}.json"), f"{it['page']}={final}"], log)
        print(it["name"], perf["excel"][it["book"]].get("sec"), perf["pdf"][it["book"]].get("sec"),
              perf["ocr"][it["name"]]["sec"], perf["scan"][it["name"]].get("sec"), flush=True)
    (out / "perf.json").write_text(json.dumps(perf, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    bad = [f"{a}:{k}" for a in ("excel", "pdf", "scan") for k, v in perf[a].items() if not v.get("ok")]
    print(f"{len(items)} pages; failed: {bad or 'none'}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "dev")
