"""Exercise the actual local HTTP server on an ephemeral loopback port."""

import base64
from collections import Counter
import csv
from http.client import HTTPConnection
import io
import json
import re
from threading import Thread
from unittest import TestCase

from openpyxl import load_workbook

from app import LocalServer, ROOT, SAMPLES


def upload(path, name=None):
    return {"name": name or path.name, "data": base64.b64encode(path.read_bytes()).decode("ascii")}


def csv_rows(body):
    return list(csv.DictReader(io.StringIO(body.decode("utf-8-sig"), newline="")))


class LocalAppTests(TestCase):
    def setUp(self):
        self.server = LocalServer()
        worker = Thread(target=self.server.serve_forever, kwargs={"poll_interval": 0.02}, daemon=True)
        worker.start()
        self.addCleanup(self.server.server_close)
        self.addCleanup(worker.join, 2)
        self.addCleanup(self.server.shutdown)
        _, html = self.request("/")
        token = re.search(rb'<meta name="desk" content="([^"]+)">', html).group(1).decode()
        self.headers = {"Origin": self.server.origin, "X-Desk": token, "Content-Type": "application/json"}

    def request(self, path, payload=None, status=200, headers=None):
        client = HTTPConnection("127.0.0.1", self.server.server_port, timeout=10)
        try:
            if payload is None:
                client.request("GET", path, headers=headers or {})
            else:
                client.request("POST", path, json.dumps(payload),
                               headers=self.headers if headers is None else headers)
            response = client.getresponse()
            body = response.read()
            self.assertEqual(response.status, status, path)
            self.assertEqual(response.getheader("Cache-Control"), "no-store")
            return response.headers, body
        finally:
            client.close()

    def post(self, path, payload):
        return json.loads(self.request("/api/" + path, payload)[1])

    def export(self, batch, fmt, decisions):
        headers, body = self.request("/api/export", {"batch": batch, "format": fmt, "decisions": decisions})
        expected = {"csv": "contacts.csv", "xlsx": "contacts.xlsx", "log": "decision-log.csv"}
        self.assertEqual(headers.get_filename(), expected[fmt])
        return body

    def test_local_homepage_without_a_login(self):
        self.assertEqual(self.server.server_address[0], "127.0.0.1")
        headers, html = self.request("/")
        self.assertIn(b"Smart Contact Extractor", html)
        self.assertNotIn(b"LOCAL_TOKEN", html)
        self.assertIn("frame-ancestors 'none'", headers["Content-Security-Policy"])
        self.assertIn(b"X-Desk", self.request("/local.js")[1])
        self.request("/unlisted", status=404)

    def test_only_local_json_requests_from_the_app_may_create_batches(self):
        for key, value in [("Origin", "https://example.org"), ("Origin", None),
                           ("Host", "example.org"), ("X-Desk", None),
                           ("Content-Type", "text/plain")]:
            with self.subTest(header=key, value=value):
                headers = self.headers.copy()
                if value is None:
                    headers.pop(key)
                else:
                    headers[key] = value
                self.request("/api/sample", {}, status=403, headers=headers)
        self.assertFalse(self.server.batches)

    def test_upload_and_clear_affect_only_the_selected_batch(self):
        first = self.post("read", {"files": [upload(ROOT / "examples/contact.pdf")]})
        second = self.post("read", {"files": [upload(ROOT / "examples/contact.docx")]})
        self.assertNotEqual(first["batch"], second["batch"])
        self.assertEqual(first["files"], 1)
        self.assertEqual(first["rows"], 1)
        self.assertEqual(self.post("clear", {"batch": first["batch"]}), {})
        self.request("/api/export", {"batch": first["batch"], "format": "csv", "decisions": {}}, 410)
        row, = csv_rows(self.export(second["batch"], "csv", {}))
        self.assertEqual(row, {"Full Name": "Ada Reed", "Job Title": "Editor",
                               "Company": "Bay Letter", "Email": "ada@example.org"})

    def test_expired_batches_are_no_longer_downloadable(self):
        key = self.post("read", {"files": [upload(ROOT / "examples/contact.pdf")]})["batch"]
        with self.server.lock:
            timestamp, saved = self.server.batches[key]
            self.server.batches[key] = (timestamp - 3601, saved)
        self.server.expire()
        self.request("/api/export", {"batch": key, "format": "log", "decisions": {}}, 410)

    def test_bad_files_are_reported_without_losing_other_rows(self):
        valid = upload(ROOT / "examples/contact.docx", "folder/contact.docx")
        bad = {"name": "unreadable.pdf", "data": base64.b64encode(b"Not a PDF").decode()}
        result = self.post("read", {"files": [valid, bad, valid]})
        self.assertEqual((result["files"], result["rows"]), (3, 2))
        self.assertIn("unreadable.pdf", result["warnings"][0])
        repeated, = result["items"]
        self.assertEqual(repeated["status"], "duplicate")
        names = {source["file"] for source in repeated["sources"]}
        self.assertEqual(len(names), 2)
        self.assertIn("contact.docx", names)
        self.assertFalse(any("folder" in name for name in names))

    def test_reject_invalid_or_oversized_file_lists(self):
        for files in [[], [{}] * 21, [{"name": "file.txt", "data": ""}],
                      [{"name": "file.pdf", "data": "invalid base64"}]]:
            with self.subTest(files=files):
                self.request("/api/read", {"files": files}, 400)
        self.assertFalse(self.server.batches)

    def test_ten_uploaded_files_match_the_embedded_sample(self):
        files = [upload(path) for path in sorted(SAMPLES.iterdir()) if path.suffix in {".docx", ".pdf"}]
        loaded = self.post("read", {"files": files})
        sample = self.post("sample", {})
        self.assertNotEqual(loaded.pop("batch"), sample.pop("batch"))
        self.assertEqual(loaded, sample)
        self.assertEqual((sample["files"], sample["rows"], sample["warnings"]), (10, 20, []))
        items = sample["items"]
        self.assertEqual(Counter(item["status"] for item in items),
                         {"ready": 11, "duplicate": 3, "missing": 1, "conflict": 2})
        self.assertEqual({item["fields"]["Email"] for item in items if item["status"] == "conflict"},
                         {"mira@example.org", "chen@example.org"})
        for item in items:
            for src in item["sources"]:
                self.assertIn(item["fields"]["Full Name"], src["source"])
                self.assertTrue(src["location"])

    def test_sample_exports_match_review_and_account_for_every_source(self):
        review = self.post("sample", {})
        key = review["batch"]
        self.assertEqual(len(csv_rows(self.export(key, "csv", {}))), 11)
        decisions = {item["id"]: "approve" if item["status"] == "duplicate" else "hold"
                     for item in review["items"] if item["status"] != "ready"}
        rows = csv_rows(self.export(key, "csv", decisions))
        self.assertEqual([row["Full Name"] for row in rows], [
            "Ada Reed", "Sal Lane", "Bea Page", "Cam West", "Tali Wren", "Leo Pike", "Elif Demir",
            "Liam Bell", "Inés Díaz", "Jonas Holt", "Olivia Sato", "Sam Lin", "Rena Ward", "Anna Klein",
        ])
        workbook = load_workbook(io.BytesIO(self.export(key, "xlsx", decisions)), read_only=True)
        try:
            self.assertEqual(list(workbook["Contacts"].values),
                             [tuple(rows[0]), *(tuple(row.values()) for row in rows)])
        finally:
            workbook.close()
        log = csv_rows(self.export(key, "log", decisions))
        self.assertEqual(Counter(row["Decision"] for row in log),
                         {"Included": 14, "Repeat removed": 3, "Held": 3})
        self.assertEqual(Counter(row["File"] for row in log),
                         {p.name: 2 for p in SAMPLES.iterdir() if p.suffix in {".docx", ".pdf"}})
        self.assertEqual([row["Full Name"] for row in log if row["Decision"] == "Held"],
                         ["Mira Chen", "Ivo Moss", "Mira Chen"])
        self.assertEqual(len({(row["File"], row["Location"]) for row in log}), 20)
