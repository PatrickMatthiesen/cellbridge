"""Install and test a local CellBridge.Cli package without asking WAM for a ticket."""

import argparse
from http.server import BaseHTTPRequestHandler, HTTPServer
import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
from threading import Thread
import time
from urllib.request import build_opener, ProxyHandler
import zipfile


def run(command, environment, code=0, message=None):
    result = subprocess.run(
        command, env=environment, stdin=subprocess.DEVNULL, capture_output=True, text=True, timeout=60
    )
    output = result.stdout + result.stderr
    if result.returncode != code or message is not None and message not in output:
        raise RuntimeError(f"{command} returned {result.returncode}, expected {code} and {message!r}\n{output}")
    return result


def check_office_transport(cli, env):
    requests = []

    class DenyAccess(BaseHTTPRequestHandler):
        def do_POST(self):
            requests.append(self.path)
            self.send_response_only(403)
            self.end_headers()

    with HTTPServer(("127.0.0.1", 0), DenyAccess) as server:
        worker = Thread(target=server.serve_forever)
        worker.start()
        try:
            url = f"http://127.0.0.1:{server.server_port}/synthetic.docx"
            run([cli, "word", url, "--script", "-"], env | {"NO_PROXY": "127.0.0.1", "no_proxy": "127.0.0.1"}, code=1)
        finally:
            server.shutdown()
            worker.join()
    assert requests == ["/_vti_bin/cellstorage.svc"], requests


def check_office_review_cleanup(cli, dotnet, host, env, directory):
    cases = (
        ("accessDenied", "The server denied write access to the Word document.", ["PutChanges 403"], 0),
        ("outcomeUnknown", "The review outcome is unknown. Reopen the document and list revisions before attempting another review.",
         ["PutChanges lost 200", "PutChanges 403"], 1),
        ("success", None, ["PutChanges 200"], 1),
    )
    warning = "Warning: Office session cleanup failed. Membership may remain until expiry."
    opener = build_opener(ProxyHandler({}))
    for status, message, uploads, commits in cases:
        address = directory / status
        with subprocess.Popen([dotnet, host, address, status], env=env, stdin=subprocess.DEVNULL) as server:
            try:
                deadline = time.monotonic() + 15
                while not address.exists():
                    if server.poll() is not None or time.monotonic() >= deadline:
                        raise RuntimeError(f"The Office review host failed to start for {status}.")
                    time.sleep(0.05)
                origin = address.read_text(encoding="utf-8")
                assert origin.startswith("http://127.0.0.1:"), origin
                document = origin + "/shared/review.docx"
                review = [cli, "--backend", "office", "word", "revisions"]
                listed = run([*review, "list", document, "--json"], env)
                assert listed.stderr == "", listed.stderr
                snapshot = json.loads(listed.stdout)
                assert snapshot["status"] == "success", snapshot
                revision, = snapshot["revisions"]

                code = 0 if status == "success" else 1
                decision = run([*review, "accept", document, "--json", "--version", snapshot["version"],
                                "--source", str(revision["source"]), "--id", revision["id"]], env, code=code)
                result = json.loads(decision.stdout)
                assert (result["status"], result["message"]) == (status, message), result
                expected_stderr = [warning] if message is None else [warning, message]
                assert decision.stderr.splitlines() == expected_stderr, decision.stderr
                with opener.open(origin + "/evidence", timeout=5) as response:
                    evidence = json.load(response)
                assert evidence == {
                    "events": [*uploads, "ExitCoauthoring 403", "LeaveEditingSession 403"], "commits": commits,
                }, evidence
                print(f"Passed Office review {status}, exit {code}, {commits} commit(s): {', '.join(evidence['events'])}.")
            finally:
                server.terminate()


def smoke(package, dotnet):
    version = package.stem.removeprefix("CellBridge.Cli.")
    root = "tools/net11.0/any/"
    broker = root + "WindowsBroker/"
    with zipfile.ZipFile(package) as archive:
        entries = set(archive.namelist())
        expected = {
            broker + name for name in (
                "CellBridge.Cli.Windows.dll", "CellBridge.Cli.Windows.deps.json",
                "Microsoft.Windows.SDK.NET.dll", "WinRT.Runtime.dll",
            )
        }
        assert expected <= entries, expected - entries
        assert all(entry.startswith(broker) for entry in entries if Path(entry).name in {
            "CellBridge.Cli.Windows.dll", "Microsoft.Windows.SDK.NET.dll", "WinRT.Runtime.dll"
        })
        deps = json.loads(archive.read(root + "CellBridge.Cli.deps.json"))
        for dependency in deps["libraries"]:
            assert dependency.split("/")[0] not in {"CellBridge.Cli.Windows", "runtimepack.Microsoft.Windows.SDK.NET.Ref"}

    env = {key: value for key, value in os.environ.items()
           if not key.upper().startswith(("CELLBRIDGE_", "DOTNET_ROOT_", "DOTNET_STARTUP_HOOKS"))}
    env["DOTNET_ROOT"] = str(dotnet.parent)
    env["DOTNET_CLI_TELEMETRY_OPTOUT"] = "1"
    with tempfile.TemporaryDirectory() as temp:
        directory = Path(temp)
        host_project = Path(__file__).with_name("OfficeReviewHost") / "OfficeReviewHost.csproj"
        host_build = directory / "review-host"
        run([dotnet, "build", host_project, "--artifacts-path", host_build], env)
        host, = host_build.rglob("bin/**/OfficeReviewHost.dll")
        config = directory / "NuGet.Config"
        config.write_text("<configuration><packageSources><clear /></packageSources></configuration>", encoding="utf-8")
        installed = directory / "tools"
        env["NUGET_PACKAGES"] = str(directory / "packages")
        run([dotnet, "tool", "install", "CellBridge.Cli", "--version", version, "--source", package.parent,
             "--tool-path", installed, "--configfile", config], env)
        cli = installed / ("cellbridge.exe" if os.name == "nt" else "cellbridge")
        run([cli, "--help"], env, message="Windows 10 version 2004")
        check_office_transport(cli, env)
        loopback_env = env | {"NO_PROXY": "127.0.0.1", "no_proxy": "127.0.0.1"}
        check_office_review_cleanup(cli, dotnet, host, loopback_env, directory)
        if os.name == "nt":
            project = Path(__file__).with_name("BrokerProbe.csproj").resolve()
            build = directory / "build"
            run([dotnet, "build", project, "--artifacts-path", build, f"-p:RestoreConfigFile={config}"], env)
            hook, = build.rglob("bin/**/BrokerProbe.dll")
            run([cli, "--help"], env | {"DOTNET_STARTUP_HOOKS": str(hook)},
                message="Resolved the installed Windows broker and activated the WAM factory.")
            print("Passed Windows activation factory check without requesting a ticket.")

            # A guard regression must fail before it can request a ticket from a real account.
            broker_directory, = installed.rglob("WindowsBroker")
            broker_directory.rename(directory / "disabled-windows-broker")

        # Send any unexpected HTTP requests from these checks to loopback.
        blocked_proxy = "http://127.0.0.1:1"
        env.update({"HTTP_PROXY": blocked_proxy, "HTTPS_PROXY": blocked_proxy, "NO_PROXY": ""})
        env.update({"http_proxy": blocked_proxy, "https_proxy": blocked_proxy, "no_proxy": ""})
        url = "https://d.docs.live.net/0000000000000000/synthetic.docx"
        wam = [cli, "word", url, "--wam", "--script", "-"]
        for invalid in ("http://d.docs.live.net/a.docx", "https://d.docs.live.net:444/a.docx",
                        "https://d.docs.live.net.example.invalid/a.docx"):
            run([cli, "word", invalid, "--wam"], env, code=1, message="--wam requires an https://d.docs.live.net")
        for name in ("LOGIN", "PASSWORD", "PASSWORD_STDIN", "USE_DEFAULT_CREDENTIALS", "BEARER_TOKEN", "WLID_TICKET"):
            run(wam, env | {"CELLBRIDGE_" + name: "1"}, code=1, message="--wam cannot be combined")
        run(wam, env | {"CELLBRIDGE_CELLSTORAGE_ENDPOINT": "https://example.invalid/service"},
            code=1, message="must be on the OneDrive document origin")
        run([cli, "word", url, "--wam", "--account", "1"], env, code=1, message="cannot be combined with --account")
        if os.name != "nt":
            run(wam, env, code=1, message="requires Windows 10 version 2004 or later")
            print("Passed the non-Windows platform check.")
    print("Passed installed CLI help, package layout, loopback Office request, and 11 WAM guard checks.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("package", type=Path)
    parser.add_argument("--dotnet", default=shutil.which("dotnet"), required=shutil.which("dotnet") is None)
    args = parser.parse_args()
    smoke(args.package.resolve(strict=True), Path(args.dotnet).resolve(strict=True))
