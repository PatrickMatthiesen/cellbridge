"""Run after Debug builds of the CLI, four operator tools and OfficeReviewHost.

Only temporary files, in-memory documents and loopback HTTP are used.
"""

from http.server import BaseHTTPRequestHandler, HTTPServer
import json
import os
import socket
from pathlib import Path
import subprocess
import tempfile
from threading import Thread
import time
import unittest
from urllib.request import build_opener, ProxyHandler


ROOT = Path(__file__).resolve().parents[2]
TOOLS = ("Admin", "Lists.Setup", "Storage.Setup", "Storage.Portability")
ENV = {key: os.environ[key] for key in ("PATH", "SystemRoot", "DOTNET_ROOT", "TEMP", "TMP") if key in os.environ}
ENV.update({"NO_PROXY": "127.0.0.1", "no_proxy": "127.0.0.1"})
PRIVATE = "synthetic-private-value"


def executable(project):
    return project / "bin" / "Debug" / "net11.0" / (project.name + (".exe" if os.name == "nt" else ""))


class ToolCommands(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.cwd = Path(directory.name)

    def invoke(self, tool, args, expected, message, *, env=None, stdin=""):
        binary = executable(ROOT / "tools" / ("CellBridge." + tool))
        result = subprocess.run([binary, *args], env=ENV | (env or {}), cwd=self.cwd, input=stdin,
                                capture_output=True, text=True, timeout=20)
        output = result.stdout + result.stderr
        self.assertEqual(expected, result.returncode, (args, output))
        self.assertIn(message, output)
        self.assertNotIn(PRIVATE, output)
        self.assertNotIn("Unhandled exception", output)
        self.assertNotIn("   at ", output)
        if expected == 0:
            self.assertEqual("", result.stderr)
        else:
            self.assertTrue(result.stderr)
        return result

    def test_operator_help_and_invalid_arguments_skip_host(self):
        (self.cwd / "appsettings.json").write_text("{invalid", encoding="utf-8")
        for tool in TOOLS:
            self.invoke(tool, ["--help"], 0, "Usage: CellBridge." + tool)
            self.invoke(tool, ["--typo"], 2, "Usage: CellBridge." + tool)
        for args, message in (
            (["set-user", "--subject", "local:id", "--enabld", "false"], "Unknown option"),
            (["set-user", "--subject", "local:id"], "at least one"),
            (["set-user", "--subject", "local:", "--enabled", "true"], "local:ID"),
            (["set-user", "--subject", "local:id", "--enabled", "yes"], "true or false"),
            (["set-user", "--subject", "local:id", "--enabled", "true", "--enabled", "false"], "Duplicate"),
            (["create-user", "--login", "--display-name", "Name"], "Missing value"),
            (["create-user", "--login", "user", "--display-name", " "], "Missing value"),
            (["create-user", "--login", "user", "--display-name", "Name", "--password", PRIVATE], "Unknown option"),
            (["link-entra-user", "--subject", "local:id", "--tenant-id", "invalid", "--object-id", "bad"], "GUID"),
            (["import-directory", "--directory", "missing"], "Missing --owner"),
            (["seed-test-user", "--id", "x"], "Unknown option"),
            (["grant", "--subject", "local:id", "--resource-id", "29074262-1501-46cf-bd03-04d04ffabe72",
              "--access", "typo"], "none, read or write"),
        ):
            with self.subTest(args=args):
                self.invoke("Admin", args, 2, message)
        self.invoke("Admin", ["set-user", "--help"], 0, "--enabled")
        self.invoke("Storage.Setup", ["--collect-orphans", "--apply"], 2, "--quiescent")
        self.invoke("Storage.Setup", ["--collect-orphans", "--collect-orphans"], 2, "Duplicate")
        self.invoke("Storage.Setup", ["--initialize-lists", "--apply"], 2, "cannot be combined")
        self.invoke("Lists.Setup", ["--Lists:Provider", "--Lists:RuntimeRole", "x"], 2, "Supply a value")
        self.invoke("Storage.Portability", ["export", "--context", "missing"], 2, "Missing --archive")
        self.invoke("Storage.Portability", ["restore-version", "--subject", "test"], 2, "Missing --resource-id")

    def test_configuration_and_input_failures(self):
        self.invoke("Admin", ["set-user", "--subject", "local:id", "--enabled", "false"], 1, "ConnectionStrings__cellbridge")
        self.invoke("Storage.Setup", [], 1, "ConnectionStrings__cellbridge")
        self.invoke("Storage.Setup", ["--help"], 0, "(schema version 1) for PostgreSQL or SQL Server")
        self.invoke("Storage.Setup", [], 2, "Storage:Provider", env={"Storage__Provider": "typo"})
        for tool, args in (("Lists.Setup", []), ("Storage.Setup", ["--initialize-lists"])):
            self.invoke(tool, args, 2, "Lists:Provider", env={"Lists__Provider": "typo"})
            self.invoke(tool, args, 1, "ConnectionStrings__lists")
            for key in ("ConnectionStrings__lists", "ConnectionStrings__lists-admin"):
                self.invoke(tool, args, 1, "Lists__RuntimePassword",
                            env={key: PRIVATE, "Lists__Provider": "SqlServer", "Lists__RuntimeRole": "runtime"})
        (self.cwd / "bad.json").write_text("{" + PRIVATE, encoding="utf-8")
        self.invoke("Storage.Portability", ["validate", "--context", "bad.json", "--archive", "missing"], 1, "JSON")

    def test_help_and_usage(self):
        for command, message in (
            ("word --help", "append"), ("word revisions --help", "--source"),
            ("word revisions accept -h", "--version"), ("--backend native word revisions -h", "--prefix"),
            ("excel --help", "listSheets"), ("powerpoint -h", "set-notes"),
            ("execute --help", "listSlides"), ("excel execute --help", "readRange"),
            ("powerpoint execute -h", "readSlide"), ("diagnostics watch --help", "--editor"),
            ("interactive --help", "sheets"), ("save --help", "json-value"), ("simulate --help", "coauthor"),
        ):
            with self.subTest(command=command):
                self.invoke("Cli", command.split(), 0, message)
        url = "http://127.0.0.1:1/" + PRIVATE
        for command, message in (
            ("--bad", "Unknown option"), ("nonsense", "Unknown command"), ("diagnostics typo", "diagnostics watch"),
            (f"word {url} --script --editor", "--script"), (f"word {url} --editor --editor", "repeated"),
            (f"powerpoint {url} --bad", "option"), (f"save {url} 1 B2 {PRIVATE}", "JSON"),
            (f"save {url} 1 --bad 1", "cell address"), (f"save {url} 1 A1 --bad", "JSON"),
        ):
            with self.subTest(command=command):
                self.invoke("Cli", command.split(), 2, message)
        execute = ["--backend", "office", "excel", "execute", url, "--json"]
        invalid = self.invoke("Cli", execute, 2, "JSON", stdin="{" + PRIVATE)
        self.assertEqual("invalidCommand", json.loads(invalid.stdout)["status"])
        self.invoke("Cli", ["word", url, "--wam"], 1, "--wam requires")
        self.invoke("Cli", ["word", url], 1, "CELLBRIDGE_LOGIN", env={"CELLBRIDGE_PASSWORD": PRIVATE})
        self.invoke("Cli", ["word", url], 1, "CELLBRIDGE_BEARER_TOKEN", env={"CELLBRIDGE_BEARER_TOKEN": PRIVATE + "\n"})
        self.invoke("Cli", ["word", "http://example.invalid/" + PRIVATE], 1, "HTTPS")
        if os.name != "nt":
            review = ["--backend", "office", "word", "revisions", "list", "https://d.docs.live.net/test.docx", "--wam", "--json"]
            failure = self.invoke("Cli", review, 1, "Windows 10 version 2004")
            self.assertEqual("requestFailed", json.loads(failure.stdout)["status"])

    def test_network_failure_does_not_disclose_request_details(self):
        with socket.socket() as reserved:
            reserved.bind(("127.0.0.1", 0))
            url = f"http://127.0.0.1:{reserved.getsockname()[1]}/{PRIVATE}"
            self.invoke("Cli", ["word", url], 1, "network connection")
            result = self.invoke("Cli", ["--backend", "office", "excel", "execute", url, "--json"],
                                 1, "network connection", stdin='{"operation":"listSheets"}')
            self.assertEqual("requestFailed", json.loads(result.stdout)["status"])

    def test_login_cookies_redirects_and_private_errors(self):
        requests = []

        class Server(BaseHTTPRequestHandler):
            def log_message(self, *_):
                pass

            def do_GET(self):
                requests.append((self.path, self.headers.get("Cookie")))
                self.send_response(200)
                if self.path == "/auth/login":
                    self.send_header("Set-Cookie", "session=one; Path=/")
                self.end_headers()
                self.wfile.write(b'<input name="__RequestVerificationToken" value="token">')

            def do_POST(self):
                requests.append((self.path, self.headers.get("Cookie")))
                self.rfile.read(int(self.headers.get("Content-Length", 0)))
                if self.path == "/auth/login":
                    self.send_response(302)
                    self.send_header("Location", "/auth/complete")
                elif self.headers.get("Cookie") is None:
                    self.send_response(302)
                    self.send_header("Location", "/" + PRIVATE)
                else:
                    self.send_response(403, PRIVATE)
                self.end_headers()

        with HTTPServer(("127.0.0.1", 0), Server) as server:
            worker = Thread(target=server.serve_forever)
            worker.start()
            try:
                url = f"http://127.0.0.1:{server.server_port}/{PRIVATE}"
                self.invoke("Cli", ["word", url], 1, "HTTP 403",
                            env={"CELLBRIDGE_LOGIN": "operator", "CELLBRIDGE_PASSWORD": PRIVATE})
                self.assertEqual([("/auth/login", None), ("/auth/login", "session=one"),
                                  ("/auth/complete", "session=one"), ("/_vti_bin/cellstorage.svc", "session=one")], requests)
                requests.clear()
                self.invoke("Cli", ["word", url], 1, "HTTP 302")
                self.assertEqual([("/_vti_bin/cellstorage.svc", None)], requests)
            finally:
                server.shutdown()
                worker.join()

    def test_editors_queries_server_each_time(self):
        host = executable(Path(__file__).with_name("OfficeReviewHost"))
        address = self.cwd / "origin"
        with subprocess.Popen([host, address, "success"], env=ENV, cwd=self.cwd) as server:
            try:
                deadline = time.monotonic() + 15
                while not address.exists():
                    self.assertIsNone(server.poll())
                    self.assertLess(time.monotonic(), deadline)
                    time.sleep(0.05)
                origin = address.read_text(encoding="utf-8")
                for index, (command, name) in enumerate((
                        ("word", "review.docx"), ("powerpoint", "editors.pptx"), ("interactive", "editors.xlsx")), start=1):
                    args = [command, origin + "/shared/" + name]
                    if command != "interactive":
                        args.extend(["--script", "-"])
                    result = self.invoke("Cli", args, 0, "EditorsTable", stdin="editors\neditors\nquit\n")
                    self.assertEqual(2 if command == "interactive" else 3, result.stdout.count("EditorsTable"))
                    with build_opener(ProxyHandler({})).open(origin + "/editor-queries", timeout=5) as response:
                        self.assertEqual(3 * index, json.load(response))
            finally:
                server.terminate()


if __name__ == "__main__":
    unittest.main()
