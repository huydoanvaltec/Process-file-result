"""D11 measuring set: the workbooks of the chosen unopened sets (data/_usage.md, 2026-12-09) laid out the way
bench.run_d10 reads a set: the workbooks at the top, their native PDFs in pdf/ (LibreOffice, as
bench.make_excel_fake_pdf exports), their scans in scan/ (that module's simulated scan, severity medium, fixed before
any reading). Nothing here opens a workbook's content; the emails of the sets are not used.

    .venv/bin/python -m bench.make_d11_set <out dir> <set name>...
"""

from __future__ import annotations

import json
import shutil
import sys
import tempfile
from pathlib import Path

from bench.make_excel_fake_pdf import _make_scan, export_pdf, make_profile

ROOT = Path(__file__).resolve().parent.parent
SEVERITY = "medium"


def main(out: Path, sets: list[str]) -> None:
    (out / "pdf").mkdir(parents=True, exist_ok=True)
    (out / "scan").mkdir(parents=True, exist_ok=True)
    log = {}
    with tempfile.TemporaryDirectory() as t:
        prof = make_profile(Path(t))
        for name in sets:
            for x in sorted((ROOT / "data" / "raw" / name).glob("*.xls*")):
                shutil.copy(x, out / x.name)
                pdf = out / "pdf" / f"{x.stem}.pdf"
                err = export_pdf(x, pdf, prof, Path(t))
                scan = None if err else _make_scan((pdf, out / "scan" / f"{x.stem}_scan.pdf", x.stem, SEVERITY))
                log[x.name] = {"set": name, "pdf_error": err, "scan": scan and {k: scan[k] for k in ("severity", "seed")}}
                print(x.name, "pdf ok" if not err else err, flush=True)
    (out / "make.json").write_text(json.dumps(log, ensure_ascii=False, indent=1), encoding="utf-8")


if __name__ == "__main__":
    main(Path(sys.argv[1]), sys.argv[2:])
