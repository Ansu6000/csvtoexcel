"""PureSheet web server: streaming CSV upload, MySQL dialect preview, SSE conversion progress, and XLSX download."""

from __future__ import annotations

import argparse
import json
import mimetypes
import os
import re
import shutil
import tempfile
import threading
import time
import urllib.parse
import uuid
from dataclasses import dataclass, field
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Optional

from converter import (
    ConversionOptions,
    ConversionStats,
    convert_csv_to_xlsx,
    detect_csv_profile,
    iter_csv_rows,
)

ROOT_DIR = Path(__file__).resolve().parent
STATIC_DIR = ROOT_DIR / "static"
JOBS_DIR = Path(tempfile.gettempdir()) / "puresheet_jobs"
CHUNK_SIZE = 1024 * 1024  # 1 MB streaming chunks
JOB_TTL_SECONDS = 2 * 60 * 60  # 2 hours

_DATE_LIKE_RE = re.compile(r"^(?:\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}(?:[-/]\d{2,4})?)")


@dataclass
class JobState:
    """Thread-safe state container for a single uploaded/opened CSV conversion job."""

    job_id: str
    filename: str
    csv_path: str
    xlsx_path: str
    is_local_ref: bool
    profile: dict
    status: str = "ready"  # ready | converting | complete | error
    progress: float = 0.0
    stats: dict = field(default_factory=lambda: ConversionStats().to_dict())
    error: Optional[str] = None
    created_at: float = field(default_factory=time.time)
    lock: threading.Lock = field(default_factory=threading.Lock)
    condition: threading.Condition = field(default_factory=threading.Condition)


JOBS: dict[str, JobState] = {}
JOBS_LOCK = threading.Lock()


def _cleanup_old_jobs() -> None:
    """Remove expired temporary job folders and registry entries."""
    now = time.time()
    expired_ids: list[str] = []
    with JOBS_LOCK:
        for jid, job in JOBS.items():
            if now - job.created_at > JOB_TTL_SECONDS and job.status != "converting":
                expired_ids.append(jid)
        for jid in expired_ids:
            job = JOBS.pop(jid)
            job_folder = JOBS_DIR / jid
            if job_folder.exists():
                shutil.rmtree(job_folder, ignore_errors=True)

    # Also sweep orphaned folders from previous runs
    if JOBS_DIR.exists():
        for entry in JOBS_DIR.iterdir():
            if entry.is_dir() and (now - entry.stat().st_mtime > JOB_TTL_SECONDS):
                shutil.rmtree(entry, ignore_errors=True)


def _classify_cell_protection(val: str, value_mode: str) -> list[str]:
    """Identify which Excel data-corruption hazards apply to a cell value."""
    if not val:
        return []
    tags: list[str] = []
    if not val.isascii():
        tags.append("utf8")
    if len(val) > 1 and val[0] == "0" and val.isdigit():
        tags.append("leading_zero")
    elif len(val) >= 16 and (val.isdigit() or (val[0] == "-" and val[1:].isdigit())):
        tags.append("long_id")
    elif val[0] in ("=", "+", "@") or _DATE_LIKE_RE.match(val):
        tags.append("date_formula")
    elif value_mode == "verbatim" and (val != val.strip()):
        tags.append("whitespace")
    return tags


def _build_preview(
    csv_path: str,
    options: ConversionOptions,
    max_rows: int = 25,
) -> dict:
    """Read up to max_rows from the CSV and annotate protected cells for preview."""
    rows: list[list[str]] = []
    cell_tags: list[list[list[str]]] = []
    summary = {
        "utf8": 0,
        "leading_zero": 0,
        "long_id": 0,
        "date_formula": 0,
        "mysql_escapes": 0,
        "nulls": 0,
        "mojibake": 0,
    }

    stream = iter_csv_rows(
        csv_path,
        encoding=options.encoding,
        delimiter=options.delimiter,
        quotechar=options.quotechar,
        mysql_escapes=options.mysql_escapes,
        null_as_empty=options.null_as_empty,
        repair_mojibake=options.repair_mojibake,
    )

    for idx, (row, metrics) in enumerate(stream):
        if idx >= max_rows:
            break
        summary["mysql_escapes"] += metrics["escapes"]
        summary["nulls"] += metrics["nulls"]
        summary["mojibake"] += metrics["mojibake"]

        # Cap preview cell display length to keep JSON snappy
        display_row = [c[:500] + ("…" if len(c) > 500 else "") for c in row[:40]]
        row_tags: list[list[str]] = []
        is_hdr = idx == 0 and options.has_header
        for cell in display_row:
            if is_hdr:
                row_tags.append(["utf8"] if (cell and not cell.isascii()) else [])
            else:
                tags = _classify_cell_protection(cell, options.value_mode)
                for t in tags:
                    if t in summary:
                        summary[t] += 1
                row_tags.append(tags)
        rows.append(display_row)
        cell_tags.append(row_tags)

    return {
        "rows": rows,
        "cell_tags": cell_tags,
        "summary": summary,
    }


def _options_from_payload(payload: dict, profile: dict) -> ConversionOptions:
    """Merge user option overrides with detected CSV profile defaults."""
    delim = payload.get("delimiter", profile.get("delimiter", ","))
    if delim == "\\t" or delim == "tab":
        delim = "\t"
    return ConversionOptions(
        encoding=payload.get("encoding", profile.get("encoding", "utf-8")),
        delimiter=delim,
        quotechar=payload.get("quotechar", profile.get("quotechar", '"')),
        mysql_escapes=bool(payload.get("mysql_escapes", profile.get("mysql_escapes", False))),
        null_as_empty=bool(payload.get("null_as_empty", True)),
        repair_mojibake=bool(payload.get("repair_mojibake", profile.get("mojibake_detected", False))),
        has_header=bool(payload.get("has_header", True)),
        value_mode=payload.get("value_mode", "verbatim"),
        freeze_header=bool(payload.get("freeze_header", True)),
        auto_filter=bool(payload.get("auto_filter", True)),
        sheet_name=str(payload.get("sheet_name", "Data")),
    )


def _run_conversion_worker(job: JobState, options: ConversionOptions) -> None:
    """Background worker that executes conversion and wakes SSE listeners."""

    def on_progress(stats: ConversionStats, pct: float) -> None:
        with job.condition:
            job.stats = stats.to_dict()
            job.progress = round(pct, 4)
            job.condition.notify_all()

    try:
        final_stats = convert_csv_to_xlsx(
            csv_path=job.csv_path,
            xlsx_path=job.xlsx_path,
            options=options,
            progress_callback=on_progress,
        )
        with job.condition:
            job.stats = final_stats.to_dict()
            job.progress = 1.0
            job.status = "complete"
            job.condition.notify_all()
    except Exception as exc:
        with job.condition:
            job.status = "error"
            job.error = str(exc)
            job.condition.notify_all()


class PureSheetHandler(BaseHTTPRequestHandler):
    """HTTP handler serving the UI and streaming conversion APIs."""

    protocol_version = "HTTP/1.1"

    def log_message(self, format: str, *args) -> None:
        # Keep terminal clean unless debugging
        pass

    def _send_json(self, data: dict, status: int = HTTPStatus.OK) -> None:
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _read_json_body(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0 or length > 10 * 1024 * 1024:
            return {}
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def _serve_static_file(self, rel_path: str) -> None:
        clean_rel = rel_path.lstrip("/")
        target = (STATIC_DIR / clean_rel).resolve()
        if not str(target).startswith(str(STATIC_DIR.resolve())) or not target.is_file():
            self.send_error(HTTPStatus.NOT_FOUND, "Not found")
            return
        mime, _ = mimetypes.guess_type(str(target))
        if target.suffix == ".js":
            mime = "application/javascript; charset=utf-8"
        elif target.suffix == ".css":
            mime = "text/css; charset=utf-8"
        elif target.suffix == ".html":
            mime = "text/html; charset=utf-8"
        data = target.read_bytes()
        if clean_rel == "index.html":
            data = data.replace(
                b"</head>",
                b'<meta name="puresheet-local" content="1" />\n</head>',
                1,
            )
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", mime or "application/octet-stream")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-cache")
        self.end_headers()
        self.wfile.write(data)

    def _create_job_and_respond(self, filename: str, csv_path: str, xlsx_path: str, is_local_ref: bool, job_id: str) -> None:
        profile = detect_csv_profile(csv_path).to_dict()
        options = _options_from_payload({}, profile)
        preview = _build_preview(csv_path, options)

        job = JobState(
            job_id=job_id,
            filename=filename,
            csv_path=csv_path,
            xlsx_path=xlsx_path,
            is_local_ref=is_local_ref,
            profile=profile,
        )
        with JOBS_LOCK:
            JOBS[job_id] = job

        self._send_json(
            {
                "job_id": job_id,
                "filename": filename,
                "profile": profile,
                "preview": preview,
            }
        )

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        query = urllib.parse.parse_qs(parsed.query)

        if path == "/":
            self._serve_static_file("index.html")
            return

        if path in ("/styles.css", "/app.js", "/worker.js"):
            self._serve_static_file(path.lstrip("/"))
            return

        if path.startswith("/static/"):
            self._serve_static_file(path[len("/static/"):])
            return

        if path == "/api/health":
            self._send_json({"ok": True, "service": "PureSheet"})
            return

        if path == "/api/progress":
            job_id = query.get("job_id", [""])[0]
            with JOBS_LOCK:
                job = JOBS.get(job_id)
            if not job:
                self._send_json({"error": "Job not found"}, HTTPStatus.NOT_FOUND)
                return

            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "text/event-stream; charset=utf-8")
            self.send_header("Cache-Control", "no-cache")
            self.send_header("Connection", "keep-alive")
            self.send_header("X-Accel-Buffering", "no")
            self.end_headers()

            try:
                last_sent_key = None
                while True:
                    with job.condition:
                        snapshot = {
                            "status": job.status,
                            "progress": job.progress,
                            "stats": dict(job.stats),
                            "error": job.error,
                        }
                        sent_key = (
                            snapshot["status"],
                            snapshot["progress"],
                            snapshot["stats"].get("total_rows", 0),
                        )
                        if sent_key == last_sent_key and job.status == "converting":
                            job.condition.wait(timeout=0.35)
                            snapshot = {
                                "status": job.status,
                                "progress": job.progress,
                                "stats": dict(job.stats),
                                "error": job.error,
                            }
                            sent_key = (
                                snapshot["status"],
                                snapshot["progress"],
                                snapshot["stats"].get("total_rows", 0),
                            )

                    last_sent_key = sent_key
                    event_name = (
                        "complete"
                        if snapshot["status"] == "complete"
                        else "error"
                        if snapshot["status"] == "error"
                        else "progress"
                    )
                    payload = f"event: {event_name}\ndata: {json.dumps(snapshot)}\n\n".encode("utf-8")
                    self.wfile.write(payload)
                    self.wfile.flush()

                    if snapshot["status"] in ("complete", "error"):
                        break
                    time.sleep(0.08)
            except (BrokenPipeError, ConnectionResetError):
                pass
            return

        if path == "/api/download":
            job_id = query.get("job_id", [""])[0]
            with JOBS_LOCK:
                job = JOBS.get(job_id)
            if not job or job.status != "complete" or not os.path.isfile(job.xlsx_path):
                self._send_json({"error": "Converted workbook not ready"}, HTTPStatus.NOT_FOUND)
                return

            stem = Path(job.filename).stem or "export"
            safe_stem = re.sub(r'["\\\r\n]', "_", stem)
            out_name = f"{safe_stem}_lossless.xlsx"
            encoded_name = urllib.parse.quote(out_name)
            file_size = os.path.getsize(job.xlsx_path)

            self.send_response(HTTPStatus.OK)
            self.send_header(
                "Content-Type",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            self.send_header(
                "Content-Disposition",
                f"attachment; filename=\"{safe_stem}_lossless.xlsx\"; filename*=UTF-8''{encoded_name}",
            )
            self.send_header("Content-Length", str(file_size))
            self.end_headers()

            try:
                with open(job.xlsx_path, "rb") as f:
                    while True:
                        buf = f.read(CHUNK_SIZE)
                        if not buf:
                            break
                        self.wfile.write(buf)
                self.wfile.flush()
            except (BrokenPipeError, ConnectionResetError):
                pass
            return

        self.send_error(HTTPStatus.NOT_FOUND, "Not found")

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/api/upload":
            _cleanup_old_jobs()
            content_length = int(self.headers.get("Content-Length", "-1"))
            if content_length <= 0:
                self._send_json({"error": "Empty upload body"}, HTTPStatus.BAD_REQUEST)
                return

            raw_name = self.headers.get("X-Filename", "mysql_export.csv")
            filename = Path(urllib.parse.unquote(raw_name)).name or "mysql_export.csv"
            job_id = uuid.uuid4().hex[:12]
            job_dir = JOBS_DIR / job_id
            job_dir.mkdir(parents=True, exist_ok=True)
            csv_path = str(job_dir / "input.csv")
            xlsx_path = str(job_dir / "output.xlsx")

            # Stream raw body in 1MB chunks directly to disk (constant memory)
            remaining = content_length
            try:
                with open(csv_path, "wb") as out_f:
                    while remaining > 0:
                        to_read = min(CHUNK_SIZE, remaining)
                        chunk = self.rfile.read(to_read)
                        if not chunk:
                            break
                        out_f.write(chunk)
                        remaining -= len(chunk)
            except Exception as exc:
                shutil.rmtree(job_dir, ignore_errors=True)
                self._send_json({"error": f"Upload failed: {exc}"}, HTTPStatus.INTERNAL_SERVER_ERROR)
                return

            self._create_job_and_respond(filename, csv_path, xlsx_path, is_local_ref=False, job_id=job_id)
            return

        if path == "/api/open-local":
            _cleanup_old_jobs()
            body = self._read_json_body()
            local_path = str(body.get("path", "")).strip().strip('"').strip("'")
            if not local_path or not os.path.isfile(local_path):
                self._send_json({"error": "File does not exist at the specified local path."}, HTTPStatus.BAD_REQUEST)
                return

            job_id = uuid.uuid4().hex[:12]
            job_dir = JOBS_DIR / job_id
            job_dir.mkdir(parents=True, exist_ok=True)
            xlsx_path = str(job_dir / "output.xlsx")
            filename = Path(local_path).name

            self._create_job_and_respond(filename, local_path, xlsx_path, is_local_ref=True, job_id=job_id)
            return

        if path == "/api/generate-demo":
            _cleanup_old_jobs()
            body = self._read_json_body()
            rows_count = min(max(int(body.get("rows", 25000)), 50), 1000000)

            job_id = uuid.uuid4().hex[:12]
            job_dir = JOBS_DIR / job_id
            job_dir.mkdir(parents=True, exist_ok=True)
            csv_path = str(job_dir / "mysql_tricky_extract.csv")
            xlsx_path = str(job_dir / "output.xlsx")

            sample_records = [
                '10001,"00421","987654321098765432","2026-11-29 09:51:00","03-04","Café Crème — ₹1,299.50","=SUM(A1:A2) & +91-9876543210","Quoted \\"MySQL\\"\\\\path\\nLine2",\\N,"Tokyo 東京 🇯🇵"',
                '10002,"00009","1122334455667788990","2026-11-28 18:04:11","1/2","Naïve Résumé €450","@admin_handle","  leading & trailing spaces  ","active","München ✨"',
                '10003,"07001","445566778899001122","2026-10-12 07:15:33","10-12","Srinagar — शिमला","12.50","Line with \\t tab escape",\\N,"São Paulo 🚀"',
            ]
            header = "order_id,postal_zip,snowflake_txn_id,created_at,batch_code,description_utf8,raw_amount_or_tag,notes_mysql_escaped,deleted_at,city_locale\n"

            with open(csv_path, "w", encoding="utf-8", newline="") as f:
                f.write(header)
                batch: list[str] = []
                for idx in range(rows_count):
                    base = sample_records[idx % len(sample_records)]
                    if idx >= 3:
                        # Vary leading ID quickly
                        base = f"{10001 + idx}," + base.split(",", 1)[1]
                    batch.append(base + "\n")
                    if len(batch) >= 5000:
                        f.writelines(batch)
                        batch.clear()
                if batch:
                    f.writelines(batch)

            self._create_job_and_respond(
                f"mysql_extract_{rows_count}_rows.csv",
                csv_path,
                xlsx_path,
                is_local_ref=False,
                job_id=job_id,
            )
            return

        if path == "/api/preview":
            body = self._read_json_body()
            job_id = body.get("job_id", "")
            with JOBS_LOCK:
                job = JOBS.get(job_id)
            if not job:
                self._send_json({"error": "Job not found"}, HTTPStatus.NOT_FOUND)
                return

            options = _options_from_payload(body.get("options", {}), job.profile)
            preview = _build_preview(job.csv_path, options)
            self._send_json({"preview": preview})
            return

        if path == "/api/convert":
            body = self._read_json_body()
            job_id = body.get("job_id", "")
            with JOBS_LOCK:
                job = JOBS.get(job_id)
            if not job:
                self._send_json({"error": "Job not found"}, HTTPStatus.NOT_FOUND)
                return

            with job.condition:
                if job.status == "converting":
                    self._send_json({"error": "Conversion already in progress"}, HTTPStatus.CONFLICT)
                    return
                job.status = "converting"
                job.progress = 0.0
                job.error = None
                job.stats = ConversionStats().to_dict()

            options = _options_from_payload(body.get("options", {}), job.profile)
            worker = threading.Thread(
                target=_run_conversion_worker,
                args=(job, options),
                daemon=True,
            )
            worker.start()
            self._send_json({"job_id": job_id, "status": "converting"})
            return

        self.send_error(HTTPStatus.NOT_FOUND, "Not found")


class ReuseThreadingHTTPServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def main() -> None:
    parser = argparse.ArgumentParser(description="PureSheet — Lossless MySQL CSV to Excel Studio")
    parser.add_argument("--host", default="127.0.0.1", help="Bind address (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=int(os.environ.get("PORT", "8765")), help="Port (default: 8765)")
    args = parser.parse_args()

    JOBS_DIR.mkdir(parents=True, exist_ok=True)
    server = ReuseThreadingHTTPServer((args.host, args.port), PureSheetHandler)
    print(f"PureSheet running at http://{args.host}:{args.port}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down PureSheet...")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
