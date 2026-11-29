"""PureSheet web server: zero-disk in-memory CSV preview, SSE conversion progress, and XLSX download."""

from __future__ import annotations

import argparse
import io
import json
import mimetypes
import os
import re
import threading
import time
import urllib.parse
import uuid
from dataclasses import dataclass, field
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Optional, Union

from converter import (
    ConversionOptions,
    ConversionStats,
    convert_csv_to_xlsx,
    detect_csv_profile,
    iter_csv_rows,
)

ROOT_DIR = Path(__file__).resolve().parent
STATIC_DIR = ROOT_DIR / "static"
CHUNK_SIZE = 1024 * 1024  # 1 MB streaming chunks
JOB_TTL_SECONDS = 30 * 60  # 30 minutes in-memory retention


@dataclass
class JobState:
    """Thread-safe in-memory state container for an active conversion session."""

    job_id: str
    filename: str
    csv_source: Union[str, bytes]
    is_local_ref: bool
    profile: dict
    xlsx_buffer: Optional[io.BytesIO] = None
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
    """Evict expired in-memory job buffers."""
    now = time.time()
    with JOBS_LOCK:
        expired_ids = [
            jid
            for jid, job in JOBS.items()
            if (now - job.created_at > JOB_TTL_SECONDS) and job.status != "converting"
        ]
        for jid in expired_ids:
            job = JOBS.pop(jid)
            job.xlsx_buffer = None
            if isinstance(job.csv_source, bytes):
                job.csv_source = b""


def _build_preview(
    csv_source: Union[str, bytes],
    options: ConversionOptions,
    max_rows: int = 26,
) -> dict:
    """Read up to max_rows (header + 25 data rows) from CSV without writing to disk."""
    rows: list[list[str]] = []
    stream = iter_csv_rows(
        csv_source,
        encoding=options.encoding,
        delimiter=options.delimiter,
        quotechar=options.quotechar,
        mysql_escapes=options.mysql_escapes,
        null_as_empty=options.null_as_empty,
        repair_mojibake=options.repair_mojibake,
    )

    for idx, (row, _) in enumerate(stream):
        if idx >= max_rows:
            break
        display_row = [c[:500] + ("…" if len(c) > 500 else "") for c in row[:40]]
        rows.append(display_row)

    return {"rows": rows}


def _options_from_payload(payload: dict, profile: dict) -> ConversionOptions:
    """Merge option overrides with detected CSV profile defaults."""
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
    """Background worker that converts purely in-memory and wakes SSE listeners."""

    def on_progress(stats: ConversionStats, pct: float) -> None:
        with job.condition:
            job.stats = stats.to_dict()
            job.progress = round(pct, 4)
            job.condition.notify_all()

    try:
        out_buf = io.BytesIO()
        final_stats = convert_csv_to_xlsx(
            csv_source=job.csv_source,
            xlsx_target=out_buf,
            options=options,
            progress_callback=on_progress,
        )
        out_buf.seek(0)
        with job.condition:
            job.xlsx_buffer = out_buf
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
    """HTTP handler serving the UI and zero-disk in-memory conversion APIs."""

    protocol_version = "HTTP/1.1"

    def log_message(self, format: str, *args) -> None:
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

    def _create_job_and_respond(
        self,
        filename: str,
        csv_source: Union[str, bytes],
        is_local_ref: bool,
        job_id: str,
    ) -> None:
        profile = detect_csv_profile(csv_source).to_dict()
        options = _options_from_payload({}, profile)
        preview = _build_preview(csv_source, options)

        job = JobState(
            job_id=job_id,
            filename=filename,
            csv_source=csv_source,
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
            if not job or job.status != "complete" or job.xlsx_buffer is None:
                self._send_json({"error": "Converted workbook not ready"}, HTTPStatus.NOT_FOUND)
                return

            stem = Path(job.filename).stem or "export"
            safe_stem = re.sub(r'["\\\r\n]', "_", stem)
            out_name = f"{safe_stem}_lossless.xlsx"
            encoded_name = urllib.parse.quote(out_name)

            raw_view = job.xlsx_buffer.getbuffer()
            file_size = raw_view.nbytes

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
                job.xlsx_buffer.seek(0)
                while True:
                    buf = job.xlsx_buffer.read(CHUNK_SIZE)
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

            # Read directly into memory without writing any file to disk
            buf = io.BytesIO()
            remaining = content_length
            while remaining > 0:
                to_read = min(CHUNK_SIZE, remaining)
                chunk = self.rfile.read(to_read)
                if not chunk:
                    break
                buf.write(chunk)
                remaining -= len(chunk)

            self._create_job_and_respond(filename, buf.getvalue(), is_local_ref=False, job_id=job_id)
            return

        if path == "/api/open-local":
            _cleanup_old_jobs()
            body = self._read_json_body()
            local_path = str(body.get("path", "")).strip().strip('"').strip("'")
            if not local_path or not os.path.isfile(local_path):
                self._send_json({"error": "File does not exist at the specified local path."}, HTTPStatus.BAD_REQUEST)
                return

            job_id = uuid.uuid4().hex[:12]
            filename = Path(local_path).name
            self._create_job_and_respond(filename, local_path, is_local_ref=True, job_id=job_id)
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
            preview = _build_preview(job.csv_source, options)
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
                job.xlsx_buffer = None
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

        if path == "/api/clear":
            body = self._read_json_body()
            job_id = body.get("job_id", "")
            with JOBS_LOCK:
                job = JOBS.pop(job_id, None)
            if job:
                job.xlsx_buffer = None
                if isinstance(job.csv_source, bytes):
                    job.csv_source = b""
            self._send_json({"ok": True})
            return

        self.send_error(HTTPStatus.NOT_FOUND, "Not found")


class ReuseThreadingHTTPServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def main() -> None:
    parser = argparse.ArgumentParser(description="PureSheet — Exact SQL CSV to Excel Studio")
    parser.add_argument("--host", default="127.0.0.1", help="Bind address (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=int(os.environ.get("PORT", "8765")), help="Port (default: 8765)")
    args = parser.parse_args()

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
