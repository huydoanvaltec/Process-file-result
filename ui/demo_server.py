"""Demo screen for people outside the team: upload an Excel, a PDF (text layer or scan) or a scanned image, see
the tables rebuilt from what the pipelines read, and the raw JSON. A server of its own, apart from ui.server,
so that opening its port shows nothing but this screen.

What a file is comes from its bytes (sniff), not its name. Each upload is a job folder out/demo/jobs/<random id>/ (out/ stays out of git); jobs run one at a time, each in
its own process (ui.demo_run) with a time limit. There is no list of jobs: a browser keeps the ids of its own
uploads, and the id is the only way to a job. Jobs older than KEEP_DAYS are deleted.

DEMO_KEY in the environment asks every visitor for that key once (kept in a cookie). Standard library only.

    DEMO_KEY=... .venv/bin/python -m ui.demo_server [--port 8790] [--host 0.0.0.0]
"""

from __future__ import annotations

import hmac
import io
import json
import os
import queue
import re
import secrets
import shutil
import subprocess
import sys
import threading
import time
import urllib.parse
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PY = str(ROOT / ".venv" / "bin" / "python")
PAGE = Path(__file__).with_name("demo.html")
JOBS = ROOT / "out" / "demo" / "jobs"
SUPPORTED = [".xlsx", ".xlsm", ".xls", ".pdf", ".png", ".jpg", ".tif", ".bmp", ".webp"]
MAX_MB = 40
JOB_SECONDS = 30 * 60  # one job may not hold the queue longer than this
KEEP_DAYS = 7
KEY = os.environ.get("DEMO_KEY") or None
JOB_ID = re.compile(r"[A-Za-z0-9_-]{12,40}")
ORIGINAL_FILE = re.compile(r"[\w.-]+\.(html|png|jpg|jpeg|gif)", re.I)
ORIGINAL_KIND = {"html": "text/html; charset=utf-8", "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg", "gif": "image/gif"}
FILE_KIND = {".pdf": "application/pdf", ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".bmp": "image/bmp", ".webp": "image/webp"}

work: queue.Queue[str] = queue.Queue()
waiting: list[str] = []  # job ids in the order they run
lock = threading.Lock()


def ole_entry(name: str) -> bytes:
    """A stream's entry in an OLE directory: its name in UTF-16 padded to 64 bytes, then the name's length with
    its ending null, so the name met in a document's own text is not taken for a stream."""
    raw = name.encode("utf-16-le")
    return raw + b"\x00" * (64 - len(raw)) + (len(raw) + 2).to_bytes(2, "little")


def sniff(body: bytes) -> tuple[str | None, str]:
    """What a file is, from its bytes, not its name: (type, extension the readers expect), or (None, reason).
    type: excel | pdf | image. An xlsx / xlsm is a zip holding xl/workbook.xml; an xls is an OLE file holding a
    Workbook stream (a Word .doc is OLE too, and an Excel file saved with a password is OLE holding
    EncryptedPackage); images by their signature."""
    head = body[:16]
    if b"%PDF-" in body[:1024]:
        return "pdf", ".pdf"
    if head.startswith(b"PK\x03\x04"):
        try:
            names = set(zipfile.ZipFile(io.BytesIO(body)).namelist())
        except zipfile.BadZipFile:
            return None, "type"
        if "xl/workbook.xml" in names:
            return "excel", ".xlsm" if "xl/vbaProject.bin" in names else ".xlsx"
        return None, "type"
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        if ole_entry("EncryptedPackage") in body:
            return None, "encrypted"
        if ole_entry("Workbook") in body:
            return "excel", ".xls"
        return None, "type"
    for sig, ext in ((b"\x89PNG", ".png"), (b"\xff\xd8\xff", ".jpg"), (b"II*\x00", ".tif"), (b"MM\x00*", ".tif"), (b"BM", ".bmp")):
        if head.startswith(sig):
            return "image", ext
    if head[:4] == b"RIFF" and head[8:12] == b"WEBP":
        return "image", ".webp"
    return None, "type"


def job_dir(jid: str) -> Path | None:
    if not JOB_ID.fullmatch(jid):
        return None
    d = JOBS / jid
    return d if (d / "meta.json").exists() else None


def read_json(p: Path):
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def status(d: Path) -> dict:
    meta = read_json(d / "meta.json") or {}
    out = {"id": d.name, "name": meta.get("name"), "type": meta.get("type"), "ocr": meta.get("ocr"),
           "created": meta.get("created"), "size": meta.get("size")}
    res = read_json(d / "result.json")
    if res:
        return {**out, "state": res.get("status"), "error": res.get("error"), "seconds": res.get("meta", {}).get("seconds")}
    with lock:
        ahead = waiting.index(d.name) if d.name in waiting else None
    prog = read_json(d / "progress.json")
    if prog:
        return {**out, "state": "running", "progress": prog}
    if ahead is not None:
        return {**out, "state": "queued", "ahead": ahead}
    return {**out, "state": "error", "error": "lost"}


def worker() -> None:
    while True:
        jid = work.get()
        d = JOBS / jid
        try:
            with (d / "log.txt").open("w", encoding="utf-8") as log:
                p = subprocess.run([PY, "-m", "ui.demo_run", str(d)], cwd=ROOT, stdout=log, stderr=subprocess.STDOUT,
                                   timeout=JOB_SECONDS)
            if p.returncode and not (d / "result.json").exists():
                raise RuntimeError(f"exit {p.returncode}")
        except Exception as e:  # timeout or a crash: the job ends with an error the screen can say
            (d / "result.json").write_text(json.dumps({"status": "error", "error": "timeout" if isinstance(e, subprocess.TimeoutExpired) else "failed",
                                                       "meta": {}}), encoding="utf-8")
            (d / "progress.json").unlink(missing_ok=True)
        finally:
            with lock:
                waiting.remove(jid)


def prune() -> None:
    cut = time.time() - KEEP_DAYS * 86400
    for d in JOBS.glob("*"):
        if d.is_dir() and d.stat().st_mtime < cut:
            shutil.rmtree(d, ignore_errors=True)


def startup() -> None:
    JOBS.mkdir(parents=True, exist_ok=True)
    prune()
    for d in JOBS.glob("*"):  # a job the last server left unfinished
        if (d / "meta.json").exists() and not (d / "result.json").exists():
            (d / "result.json").write_text(json.dumps({"status": "error", "error": "restarted", "meta": {}}), encoding="utf-8")
            (d / "progress.json").unlink(missing_ok=True)


class Handler(BaseHTTPRequestHandler):
    def send(self, code: int, body: bytes, kind: str, extra: dict | None = None) -> None:
        self.send_response(code)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def json(self, obj, code: int = 200, extra: dict | None = None) -> None:
        self.send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8", extra)

    def allowed(self) -> bool:
        if not KEY:
            return True
        cookie = dict(p.strip().split("=", 1) for p in (self.headers.get("Cookie") or "").split(";") if "=" in p)
        return hmac.compare_digest(urllib.parse.unquote(cookie.get("demo_key", "")), KEY)

    def do_GET(self) -> None:
        path = urllib.parse.urlparse(self.path).path
        if path == "/":
            return self.send(200, PAGE.read_bytes(), "text/html; charset=utf-8")
        if path == "/api/me":
            return self.json({"ok": self.allowed(), "key": bool(KEY), "max_mb": MAX_MB, "types": SUPPORTED})
        if not path.startswith("/api/job/"):
            return self.send(404, b"not found", "text/plain")
        if not self.allowed():
            return self.json({"error": "key"}, 401)
        parts = path.split("/")[3:]  # <id> [result | page <n>]
        d = job_dir(parts[0]) if parts else None
        if d is None:
            return self.json({"error": "no_job"}, 404)
        if len(parts) == 1:
            return self.json(status(d))
        if parts[1:] == ["result"] and (d / "result.json").exists():
            return self.send(200, (d / "result.json").read_bytes(), "application/json; charset=utf-8")
        if len(parts) == 3 and parts[1] == "page" and parts[2].isdigit() and (d / "pages" / f"p{parts[2]}.png").exists():
            return self.send(200, (d / "pages" / f"p{parts[2]}.png").read_bytes(), "image/png")
        if len(parts) == 3 and parts[1] == "original" and ORIGINAL_FILE.fullmatch(parts[2]) and (d / "original" / parts[2]).is_file():
            # a sheet as it looks: made from the uploaded file, so shown in a sandboxed frame that runs nothing
            kind = ORIGINAL_KIND[parts[2].rsplit(".", 1)[1].lower()]
            return self.send(200, (d / "original" / parts[2]).read_bytes(), kind,
                             {"Content-Security-Policy": "default-src 'none'; style-src 'unsafe-inline'; img-src 'self'; sandbox"})
        if parts[1:] == ["file"]:
            # the uploaded file itself: a PDF or an image a browser shows opens in the tab, the rest downloads
            meta = read_json(d / "meta.json") or {}
            src = d / meta.get("stored", "")
            if not src.is_file():
                return self.json({"error": "no_job"}, 404)
            kind = FILE_KIND.get(src.suffix.lower())
            how = "inline" if kind else "attachment"
            name = urllib.parse.quote(meta.get("name") or src.name)
            return self.send(200, src.read_bytes(), kind or "application/octet-stream",
                             {"Content-Disposition": f"{how}; filename*=UTF-8''{name}"})
        return self.json({"error": "not_ready"}, 404)

    def do_POST(self) -> None:
        url = urllib.parse.urlparse(self.path)
        n = int(self.headers.get("Content-Length") or 0)
        if url.path == "/api/key":
            body = read_body(self, min(n, 1000))
            key = (json.loads(body or b"{}").get("key") or "") if body else ""
            if KEY and not hmac.compare_digest(key, KEY):
                return self.json({"error": "key"}, 401)
            return self.json({"ok": True}, extra={"Set-Cookie": f"demo_key={urllib.parse.quote(key)}; Path=/; HttpOnly; SameSite=Strict; Max-Age=2592000"})
        if url.path != "/api/upload":
            return self.json({"error": "not_found"}, 404)
        if not self.allowed():
            return self.json({"error": "key"}, 401)
        q = urllib.parse.parse_qs(url.query)
        name = Path((q.get("name") or ["file"])[0]).name[:200] or "file"
        if name in (".", ".."):
            name = "file"
        if n <= 0:
            return self.json({"error": "empty"}, 400)
        if n > MAX_MB * 1024 * 1024:
            return self.json({"error": "too_big"}, 413)
        body = read_body(self, n)
        if len(body) != n:
            return self.json({"error": "empty"}, 400)
        kind, ext = sniff(body)
        if kind is None:
            return self.json({"error": ext}, 400)
        # the readers go by the extension (openpyxl refuses an .xlsx under another name): the right one is added
        stored = name if Path(name).suffix.lower() == ext or (ext == ".jpg" and name.lower().endswith(".jpeg")) \
            or (ext == ".tif" and name.lower().endswith(".tiff")) else name + ext
        jid = secrets.token_urlsafe(12)
        d = JOBS / jid
        d.mkdir(parents=True)
        (d / "src").mkdir()
        (d / "src" / stored).write_bytes(body)  # under its own name: the readers write it into the JSON
        meta = {"name": name, "type": kind, "stored": f"src/{stored}", "size": n, "created": time.time(),
                "ocr": (q.get("ocr") or ["0"])[0] == "1" and kind == "pdf"}
        (d / "meta.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
        with lock:
            waiting.append(jid)
        work.put(jid)
        prune()
        return self.json(status(d))

    def log_message(self, *args) -> None:
        pass


def read_body(h: BaseHTTPRequestHandler, n: int) -> bytes:
    chunks, left = [], n
    while left > 0:
        c = h.rfile.read(min(left, 1 << 20))
        if not c:
            break
        chunks.append(c)
        left -= len(c)
    return b"".join(chunks)


def main(args: list[str]) -> None:
    port = int(args[args.index("--port") + 1]) if "--port" in args else 8790
    host = args[args.index("--host") + 1] if "--host" in args else "0.0.0.0"
    startup()
    threading.Thread(target=worker, daemon=True).start()
    print(f"demo: http://{host}:{port}  (key {'on' if KEY else 'off'})", flush=True)
    ThreadingHTTPServer((host, port), Handler).serve_forever()


if __name__ == "__main__":
    main(sys.argv[1:])
