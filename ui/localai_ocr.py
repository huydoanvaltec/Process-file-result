"""Run inside LocalAI's embedding container (ui.demo_run sends it on stdin): each PDF of <in dir> is read by LocalAI's
own RAG reading code, unchanged: ai.vision_toc renders the pages, ai.utils_HunyanOCR.ocr_with_hunyanOCR_vllm reads
each page with the OCR engine LocalAI is set to (OvisOCR3: grayscale page, size limit, loop stop and retry,
pictures read again, clean_text). The text LocalAI keeps for a page goes to <out dir>/<pdf stem>.txt, and a line
"done <stem>" is printed as each file ends, for the progress shown on the screen.

    docker exec -i -w /workspace localai-embedding python - <in dir> <out dir> < ui/localai_ocr.py
"""

import sys
import tempfile
from pathlib import Path

from ai.utils_HunyanOCR import ocr_with_hunyanOCR_vllm
from ai.vision_toc import _render_pdf_pages_to_images

src, out = Path(sys.argv[1]), Path(sys.argv[2])
out.mkdir(parents=True, exist_ok=True)
for pdf in sorted(src.glob("*.pdf")):
    with tempfile.TemporaryDirectory() as t:
        text = "\n\n".join(ocr_with_hunyanOCR_vllm(image_path=p) or "" for p in _render_pdf_pages_to_images(str(pdf), t, pdf.stem))
    (out / f"{pdf.stem}.txt").write_text(text, encoding="utf-8")
    print(f"done {pdf.stem}", flush=True)
