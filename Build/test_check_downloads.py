"""Downloads for checks wait for an unavailable server, and fail at once for anything else."""
from email.utils import formatdate
import hashlib
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import os
from pathlib import Path
import subprocess
import tempfile
import threading
import time
import unittest

SCRIPT = Path(__file__).with_name("Ci") / "Save-CheckDownload.ps1"
BODY = b"evidence" * 100


class CheckDownloadTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.target = self.root / "file.bin"
        self.cache = self.root / "cache"

    def save(self, *responses, sha256=hashlib.sha256(BODY).hexdigest(), maximum=len(BODY), delays="0,0", retry_after=None):
        """Serve the responses in order, repeating the last, and count the requests."""
        requests = []

        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):
                response = responses[min(len(requests), len(responses) - 1)]
                requests.append(self.path)
                if response == "drop":
                    self.close_connection = True
                    return
                self.send_response(200 if response == "cut" else response)
                if retry_after and response != 200:
                    self.send_header("Retry-After", retry_after)
                body = BODY if response in (200, "cut") else b""
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body[:10] if response == "cut" else body)

            def log_message(self, *args):
                pass

        server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        try:
            command = (f"& '{SCRIPT}' -Uri 'http://127.0.0.1:{server.server_port}/file' -DestinationPath '{self.target}' "
                       f"-Sha256 '{sha256}' -MaximumBytes {maximum} -RetryDelaySeconds {delays}")
            result = subprocess.run(["pwsh", "-NoProfile", "-Command", command], stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                    env={**os.environ, "OFFICEIMO_DOWNLOAD_CACHE": str(self.cache), "GITHUB_TOKEN": ""})
        finally:
            server.shutdown()
            server.server_close()
        return result.returncode, len(requests), result.stdout.decode()

    def test_temporary_failures_are_retried(self):
        for first in (503, 429, "drop", "cut"):
            with self.subTest(first=first):
                self.cache = self.root / f"cache-{first}"
                self.assertEqual((0, 2), self.save(first, 200)[:2])
                self.assertEqual(BODY, self.target.read_bytes())

    def test_server_can_ask_for_a_longer_pause(self):
        # A date is relative to now, so only its presence is checked: the default pause here is none.
        for retry_after in ("2", formatdate(time.time() + 6, usegmt=True)):
            with self.subTest(retry_after):
                self.cache = self.root / hashlib.sha256(retry_after.encode()).hexdigest()
                code, _, output = self.save(503, 200, retry_after=retry_after)
                self.assertEqual(0, code)
                self.assertRegex(output, r"Retrying in\s+[1-9]")

    def test_server_that_stays_unavailable_fails_the_check(self):
        code, requests, output = self.save(503)
        self.assertNotEqual(0, code)
        self.assertEqual(3, requests)
        self.assertIn("HTTP 503", output)
        self.assertFalse(self.target.exists())

    def test_missing_wrong_and_oversized_files_fail_at_once(self):
        for name, response, options in (("missing", 404, {}), ("wrong hash", 200, {"sha256": "0" * 64}),
                                        ("oversized", 200, {"maximum": len(BODY) - 1})):
            with self.subTest(name):
                code, requests, _ = self.save(response, **options)
                self.assertNotEqual(0, code)
                self.assertEqual(1, requests)
                self.assertFalse(self.target.exists())

    def test_cached_file_is_used_only_with_the_right_content(self):
        self.save(200)
        self.assertEqual((0, 0), self.save(404)[:2])
        self.assertNotEqual(0, self.save(404, maximum=len(BODY) - 1)[0])
        next(self.cache.iterdir()).write_bytes(b"damaged")
        self.assertEqual((0, 1), self.save(200)[:2])
        self.assertEqual(BODY, self.target.read_bytes())


if __name__ == "__main__":
    unittest.main()
