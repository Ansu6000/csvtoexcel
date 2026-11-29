"""End-to-end HTTP API tests: streaming upload, preview, SSE conversion, and XLSX download."""

from __future__ import annotations

import io
import json
import threading
import unittest
import urllib.request

import openpyxl

from app import PureSheetHandler, ReuseThreadingHTTPServer


class PureSheetHttpTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.server = ReuseThreadingHTTPServer(("127.0.0.1", 0), PureSheetHandler)
        cls.port = cls.server.server_address[1]
        cls.base_url = f"http://127.0.0.1:{cls.port}"
        cls.thread = threading.Thread(target=cls.server.serve_forever, daemon=True)
        cls.thread.start()

    @classmethod
    def tearDownClass(cls) -> None:
        cls.server.shutdown()
        cls.server.server_close()

    def test_upload_preview_convert_sse_and_download(self) -> None:
        csv_bytes = (
            'id,zip,snowflake,label\n'
            '1,"00421","987654321098765432","Café ₹199 🎉"\n'
            '2,"00008","112233445566778899","=SUM(A1:A2)"\n'
        ).encode("utf-8")

        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))

        # 1. Stream upload
        req = urllib.request.Request(
            f"{self.base_url}/api/upload",
            data=csv_bytes,
            method="POST",
            headers={"X-Filename": "orders_test.csv", "Content-Type": "application/octet-stream"},
        )
        with opener.open(req, timeout=10) as resp:
            self.assertEqual(resp.status, 200)
            upload_data = json.loads(resp.read().decode("utf-8"))

        job_id = upload_data["job_id"]
        self.assertEqual(upload_data["profile"]["encoding"], "utf-8")
        self.assertEqual(len(upload_data["preview"]["rows"]), 3)

        # 2. Start conversion
        conv_req = urllib.request.Request(
            f"{self.base_url}/api/convert",
            data=json.dumps({"job_id": job_id, "options": {"value_mode": "verbatim"}}).encode("utf-8"),
            method="POST",
            headers={"Content-Type": "application/json"},
        )
        with opener.open(conv_req, timeout=10) as resp:
            self.assertEqual(resp.status, 200)

        # 3. Listen to SSE until complete
        sse_req = urllib.request.Request(f"{self.base_url}/api/progress?job_id={job_id}")
        got_complete = False
        with opener.open(sse_req, timeout=15) as resp:
            for raw_line in resp:
                line = raw_line.decode("utf-8").strip()
                if line.startswith("event: complete"):
                    got_complete = True
                    break
        self.assertTrue(got_complete)

        # 4. Download XLSX and verify exact contents via openpyxl
        dl_req = urllib.request.Request(f"{self.base_url}/api/download?job_id={job_id}")
        with opener.open(dl_req, timeout=10) as resp:
            self.assertEqual(resp.status, 200)
            xlsx_bytes = resp.read()

        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), read_only=True)
        ws = wb.active
        rows = [[c.value for c in r] for r in ws.iter_rows()]
        wb.close()

        self.assertEqual(
            rows,
            [
                ["id", "zip", "snowflake", "label"],
                ["1", "00421", "987654321098765432", "Café ₹199 🎉"],
                ["2", "00008", "112233445566778899", "=SUM(A1:A2)"],
            ],
        )


if __name__ == "__main__":
    unittest.main()
