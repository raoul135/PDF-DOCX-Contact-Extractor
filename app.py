"""Local UI for the contact reader. Run python app.py, then Ctrl+C to stop."""
import argparse
import base64
import binascii
import io
import json
import secrets
import tempfile
import threading
import time
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from readers import read_document
from review import build_review, export_bytes

ROOT = Path(__file__).resolve().parent
SAMPLES = ROOT / "examples" / "suppliers"
LIMIT = 20 * 1024 * 1024
STATIC = {"/": ("index.html", "text/html; charset=utf-8"),
          "/desk.css": ("desk.css", "text/css"), "/desk.js": ("desk.js", "text/javascript"),
          "/local.js": ("local.js", "text/javascript")}
DOWNLOADS = {"csv": ("contacts.csv", "text/csv; charset=utf-8"),
             "log": ("decision-log.csv", "text/csv; charset=utf-8"),
             "xlsx": ("contacts.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}


def check_upload(data, suffix):
    if suffix == ".pdf" and data.startswith(b"%PDF-"):
        return
    if suffix == ".docx":
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as archive:
                if ("word/document.xml" in archive.namelist() and len(archive.filelist) <= 2000
                        and sum(z.file_size for z in archive.filelist) <= 50 * 1024 * 1024):
                    return
        except zipfile.BadZipFile:
            pass
    raise ValueError("Check file type, size or protection.")


def uploaded_documents(files):
    """Treat names as labels only. Files on disk get generated numeric names."""
    if not isinstance(files, list) or not 1 <= len(files) <= 20:
        raise ValueError("Choose 1 to 20 PDF or DOCX files.")
    total = 0
    docs = []
    with tempfile.TemporaryDirectory() as work:
        for index, file in enumerate(files):
            if not isinstance(file, dict) or not all(isinstance(file.get(k), str) for k in ("name", "data")):
                raise ValueError("Choose the documents again.")
            name = file["name"].replace("\\", "/").split("/")[-1][:240]
            suffix = Path(name).suffix.lower()
            if suffix not in {".pdf", ".docx"}:
                raise ValueError("Only .pdf and .docx files are supported.")
            try:
                raw = base64.b64decode(file["data"], validate=True)
            except (ValueError, binascii.Error):
                raise ValueError("One of the documents could not be transferred.") from None
            total += len(raw)
            if total > LIMIT:
                raise ValueError("Choose a smaller batch. The total limit is 20 MB.")
            path = Path(work) / f"{index}{suffix}"
            if any(d["name"] == name for d in docs):
                name = f"File {index + 1} · {name}"
            try:
                check_upload(raw, suffix)
                path.write_bytes(raw)
                doc = read_document(path)
                if not doc["records"] and not doc["warnings"]:
                    doc["warnings"].append("No labelled contacts found.")
            except Exception:
                doc = {"records": [], "warnings": ["Skipped. Check file format, protection and size."]}
            docs.append(dict(doc, name=name))
    return docs


def sample_documents():
    return [dict(read_document(p), name=p.name) for p in sorted(SAMPLES.iterdir())
            if p.suffix.lower() in {".docx", ".pdf"}]


def analyse(documents):
    return dict(build_review(documents), files=len(documents),
                rows=sum(len(d["records"]) for d in documents))


class LocalServer(ThreadingHTTPServer):
    def __init__(self, port=0):
        super().__init__(("127.0.0.1", port), Handler)
        self.origin = f"http://127.0.0.1:{self.server_port}"
        self.token = secrets.token_urlsafe(32)
        self.batches = {}
        self.lock = threading.Lock()

    def expire(self):
        with self.lock:
            for key, (saved, _) in list(self.batches.items()):
                if time.monotonic() - saved > 3600:
                    self.batches.pop(key)

    def service_actions(self):
        self.expire()


class Handler(BaseHTTPRequestHandler):
    timeout = 45

    def log_message(self, *args):
        pass  # Keep document names and requests out of terminal logs.

    def reply(self, body, mime="application/json", status=200, name=None):
        if not isinstance(body, bytes):
            body = json.dumps(body).encode()
        self.send_response(status)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Content-Security-Policy", "default-src 'self'; frame-ancestors 'none'; "
                         "object-src 'none'; base-uri 'none'; form-action 'none'")
        if name:
            self.send_header("Content-Disposition", f'attachment; filename="{name}"')
        self.end_headers()
        self.wfile.write(body)

    def valid_host(self):
        return self.headers.get("Host") == self.server.origin[7:]

    def do_GET(self):
        if not self.valid_host() or self.path not in STATIC:
            return self.reply({}, status=404)
        file, mime = STATIC[self.path]
        body = (ROOT / "web" / file).read_bytes()
        if self.path == "/":
            body = body.replace(b"LOCAL_TOKEN", self.server.token.encode())
        self.reply(body, mime)

    def do_POST(self):
        if (not self.valid_host() or self.headers.get("Origin") != self.server.origin
                or self.headers.get("X-Desk") != self.server.token
                or self.headers.get_content_type() != "application/json"):
            return self.reply({}, status=403)
        try:
            size = int(self.headers.get("Content-Length", "0"))
            if not 0 < size <= 29 * 1024 * 1024:
                return self.reply({"error": "Choose a smaller batch."}, status=413)
            data = json.loads(self.rfile.read(size))
            if not isinstance(data, dict):
                raise ValueError
            if self.path in {"/api/sample", "/api/read"}:
                docs = sample_documents() if self.path == "/api/sample" else uploaded_documents(data.get("files"))
                result = analyse(docs)
                key = secrets.token_urlsafe(24)
                with self.server.lock:
                    if len(self.server.batches) >= 8:
                        self.server.batches.pop(next(iter(self.server.batches)))
                    self.server.batches[key] = (time.monotonic(), result)
                return self.reply(dict(result, batch=key))
            with self.server.lock:
                key = data.get("batch")
                if self.path == "/api/clear":
                    self.server.batches.pop(key, None)
                    return self.reply({})
                saved = self.server.batches.get(key)
            if not saved:
                return self.reply({"error": "This batch expired. Read the files again."}, status=410)
            fmt = data.get("format")
            if self.path == "/api/export" and fmt in DOWNLOADS:
                name, mime = DOWNLOADS[fmt]
                return self.reply(export_bytes(saved[1], data.get("decisions"), fmt), mime, name=name)
            self.reply({}, status=404)
        except (ValueError, TypeError, RecursionError):
            self.reply({"error": "Check the document types, batch size and review choices."}, status=400)
        except Exception:
            self.reply({"error": "The operation failed. Check dependencies or try one file at a time."}, status=500)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--no-browser", action="store_true")
    parser.add_argument("--port", type=int, default=0)
    args = parser.parse_args()
    with LocalServer(args.port) as httpd:
        print(f"Smart Contact Extractor   {httpd.origin}/\nPress Ctrl+C to close.", flush=True)
        if not args.no_browser:
            webbrowser.open(httpd.origin + "/")
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()
