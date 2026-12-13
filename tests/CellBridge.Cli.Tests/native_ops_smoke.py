"""Exercise the installed CellBridge Excel and PowerPoint commands over loopback HTTPS on Linux."""

import argparse
from contextlib import contextmanager
from http.cookiejar import CookieJar
import html
from io import BytesIO
import json
import os
from pathlib import Path
import posixpath
import re
import secrets
import select
import shutil
import ssl
import subprocess
import sys
import tempfile
from urllib.parse import urlencode, urlsplit
from urllib.request import (
    HTTPCookieProcessor, HTTPRedirectHandler, HTTPSHandler, ProxyHandler, Request, build_opener,
)
from xml.etree import ElementTree as ET
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[2]
WORK = ROOT / "artifacts/tmp/native-ops-smoke"
SDK = ROOT / "artifacts/tmp/dotnet/dotnet"
HOST_PROJECT = Path(__file__).with_name("NativeOpsSmokeHost") / "NativeOpsSmokeHost.csproj"
CLI_PROJECT = ROOT / "tools/CellBridge.Cli/CellBridge.Cli.csproj"
EDITOR_PREFIX = "/smoke-editor"
SPREADSHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
PRESENTATION = "http://schemas.openxmlformats.org/presentationml/2006/main"
DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main"
RELATIONSHIP_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
TOKEN = re.compile(r'name="__RequestVerificationToken"[^>]*value="([^"]+)"')


def expect(actual, expected, description):
    if actual != expected:
        raise RuntimeError(f"{description}. Expected {expected!r}, received {actual!r}.")


def run(command, environment, *, input_text="", timeout=60):
    result = subprocess.run(command, env=environment, input=input_text, text=True,
                            capture_output=True, timeout=timeout, cwd=ROOT)
    if result.returncode:
        raise RuntimeError(f"{command} exited {result.returncode}\n{result.stdout}{result.stderr}")
    return result.stdout


def loopback_environment(dotnet):
    env = {key: value for key, value in os.environ.items()
           if not key.upper().startswith(("CELLBRIDGE_", "DOTNET_ROOT", "DOTNET_STARTUP_HOOKS",
                                          "ASPNETCORE_", "OTEL_", "SSL_CERT_"))}
    proxy = "http://127.0.0.1:1"
    env.update(DOTNET_ROOT=str(dotnet.parent), DOTNET_CLI_TELEMETRY_OPTOUT="1",
               DOTNET_GENERATE_ASPNET_CERTIFICATE="false", DOTNET_ADD_GLOBAL_TOOLS_TO_PATH="false",
               MSBUILDDISABLENODEREUSE="1",
               HTTP_PROXY=proxy, HTTPS_PROXY=proxy, ALL_PROXY=proxy, NO_PROXY="127.0.0.1",
               http_proxy=proxy, https_proxy=proxy, all_proxy=proxy, no_proxy="127.0.0.1")
    return env


def create_certificate(directory, env):
    ca = directory / "ca.pem"
    certificate = directory / "server.pem"
    private_key = directory / "server.key"
    ca_key = directory / "ca.key"
    request = directory / "server.csr"
    extensions = directory / "server.ext"
    extensions.write_text("subjectAltName=IP:127.0.0.1\nextendedKeyUsage=serverAuth\n", encoding="utf-8")
    run(["openssl", "req", "-x509", "-newkey", "rsa:2048", "-nodes", "-days", "1",
         "-subj", "/CN=CellBridge CLI smoke CA", "-addext", "basicConstraints=critical,CA:TRUE",
         "-addext", "keyUsage=critical,keyCertSign,cRLSign", "-keyout", ca_key, "-out", ca], env)
    run(["openssl", "req", "-new", "-newkey", "rsa:2048", "-nodes", "-subj", "/CN=127.0.0.1",
         "-keyout", private_key, "-out", request], env)
    run(["openssl", "x509", "-req", "-in", request, "-CA", ca, "-CAkey", ca_key, "-CAcreateserial",
         "-out", certificate, "-days", "1", "-extfile", extensions], env)
    return ca, certificate, private_key


def build_host(dotnet, directory, config, env):
    output = directory / "host"
    run([dotnet, "build", HOST_PROJECT, "--artifacts-path", output, "--disable-build-servers", "-v:q",
         f"-p:RestoreConfigFile={config}", "-p:NuGetAudit=false", "-p:EnableSourceControlManagerQueries=false"],
        env, timeout=180)
    host, = (output / "bin" / "NativeOpsSmokeHost").glob("*/NativeOpsSmokeHost.dll")
    return host


def install_cli(package, dotnet, directory, config, env):
    if package is None:
        output = directory / "package"
        run([dotnet, "pack", CLI_PROJECT, "--output", output, "--artifacts-path", directory / "cli-build",
             "--disable-build-servers", "-v:q", f"-p:RestoreConfigFile={config}", "-p:NuGetAudit=false",
             "-p:EnableSourceControlManagerQueries=false"], env, timeout=180)
        package, = output.glob("CellBridge.Cli.*.nupkg")
    with ZipFile(package) as archive:
        nuspec, = (name for name in archive.namelist() if name.endswith(".nuspec"))
        metadata = ET.fromstring(archive.read(nuspec)).find("{*}metadata")
        expect(metadata.findtext("{*}id"), "CellBridge.Cli", "Tool package ID")
        version = metadata.findtext("{*}version")
    # Give NuGet exactly one local package and no shared installation cache.
    source = directory / "feed"
    source.mkdir()
    shutil.copyfile(package, source / package.name)
    tools = directory / "tools"
    run([dotnet, "tool", "install", "CellBridge.Cli", "--version", version, "--tool-path", tools,
         "--source", source, "--configfile", config], env | {"NUGET_PACKAGES": str(directory / "tool-packages")})
    return tools / "cellbridge"


@contextmanager
def serve(dotnet, host, certificate, private_key, env, directory):
    log_path = directory / "host.log"
    with log_path.open("w", encoding="utf-8") as log:
        with subprocess.Popen([dotnet, host, certificate, private_key], env=env, cwd=directory,
                              stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=log, text=True) as server:
            try:
                ready, _, _ = select.select([server.stdout], [], [], 30)
                line = server.stdout.readline() if ready else ""
                if not line:
                    raise RuntimeError("The smoke host did not report its HTTPS endpoint.")
                fixture = json.loads(line)
                if not re.fullmatch(r"https://127\.0\.0\.1:[1-9][0-9]*", fixture["origin"]):
                    raise RuntimeError(f"Unexpected smoke host origin {fixture['origin']!r}.")
                yield fixture
            except Exception:
                if log_path.stat().st_size:
                    print(log_path.read_text(encoding="utf-8"), file=sys.stderr, end="")
                raise
            finally:
                if server.poll() is None:
                    server.terminate()
                    try:
                        server.wait(timeout=5)
                    except subprocess.TimeoutExpired:
                        server.kill()
                        server.wait()


class LocalRedirects(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        target = urlsplit(newurl)
        source = urlsplit(req.full_url)
        expect((target.scheme, target.netloc), (source.scheme, source.netloc), "Smoke redirect origin")
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def sign_in(origin, ca, username, password):
    client = build_opener(ProxyHandler({}), LocalRedirects(), HTTPSHandler(context=ssl.create_default_context(cafile=ca)),
                          HTTPCookieProcessor(CookieJar()))
    login_url = origin + "/auth/login"
    with client.open(login_url, timeout=10) as response:
        token = TOKEN.search(response.read().decode("utf-8"))
    if token is None:
        raise RuntimeError("WebDemo login did not issue an antiforgery token.")
    data = urlencode({"login": username, "password": password, "__RequestVerificationToken": html.unescape(token[1]),
                      "returnUrl": "/auth/complete"}).encode()
    with client.open(Request(login_url, data=data), timeout=10) as response:
        expect(response.url, origin + "/auth/complete", f"WebDemo signed in as {username}")
    return client


def download(client, origin, document):
    with client.open(origin + document["path"] + "?download=true", timeout=10) as response:
        return response.read()


def relationship_parts(package, owner, part_type):
    folder, filename = posixpath.split(owner)
    relationships = ET.fromstring(package.read(posixpath.join(folder, "_rels", filename + ".rels")))
    return {entry.attrib["Id"]: posixpath.normpath(posixpath.join(folder, entry.attrib["Target"])).lstrip("/")
            for entry in relationships if entry.attrib["Type"].endswith("/" + part_type)}


def workbook_parts(package):
    workbook = ET.fromstring(package.read("xl/workbook.xml"))
    parts = relationship_parts(package, "xl/workbook.xml", "worksheet")
    return {sheet.attrib["name"]: parts[sheet.attrib[RELATIONSHIP_ID]]
            for sheet in workbook.iter(f"{{{SPREADSHEET}}}sheet")}


def cell_values(package, worksheet):
    xml = ET.fromstring(package.read(worksheet))
    s = f"{{{SPREADSHEET}}}"
    cells = {}
    for cell in xml.iter(s + "c"):
        address = cell.attrib["r"]
        kind = cell.get("t", "n")
        value = cell.findtext(s + "v")
        formula = cell.findtext(s + "f")
        if formula is not None:
            cells[address] = ("formula", formula)
        elif kind == "inlineStr":
            cells[address] = ("string", "".join(node.text or "" for node in cell.iter(s + "t")))
        elif kind == "s":
            strings = ET.fromstring(package.read("xl/sharedStrings.xml")).findall(s + "si")
            cells[address] = ("string", "".join(node.text or "" for node in strings[int(value)].iter(s + "t")))
        elif value is not None:
            cells[address] = ({"n": "number", "b": "boolean", "str": "string"}.get(kind, kind), value)
    return cells


def slide_parts(package):
    presentation = ET.fromstring(package.read("ppt/presentation.xml"))
    parts = relationship_parts(package, "ppt/presentation.xml", "slide")
    return {int(slide.attrib["id"]): parts[slide.attrib[RELATIONSHIP_ID]]
            for slide in presentation.iter(f"{{{PRESENTATION}}}sldId")}


def shape_text(package, part, shape_id):
    p = f"{{{PRESENTATION}}}"
    slide = ET.fromstring(package.read(part))
    shape, = (shape for shape in slide.iter(p + "sp")
              if shape.find(f"{p}nvSpPr/{p}cNvPr").attrib["id"] == str(shape_id))
    return "".join(node.text or "" for node in shape.iter(f"{{{DRAWING}}}t"))


def notes_text(package, slide):
    notes_part, = relationship_parts(package, slide, "notesSlide").values()
    notes = ET.fromstring(package.read(notes_part))
    p = f"{{{PRESENTATION}}}"
    a = f"{{{DRAWING}}}"
    body, = (shape for shape in notes.iter(p + "sp")
             if shape.find(f"{p}nvSpPr/{p}nvPr/{p}ph[@type='body']") is not None)
    return "\n".join("".join(text.text or "" for text in paragraph.iter(a + "t"))
                     for paragraph in body.find(p + "txBody").findall(a + "p"))


def execute(cli, env, backend, application, origin, document):
    if backend == "office":
        target = [origin + document["path"]]
    elif application == "excel":
        target = [document["id"], "--server", origin]
    else:
        target = [f"{origin}{EDITOR_PREFIX}/slides/{document['id']}", "--server", origin, "--prefix", EDITOR_PREFIX]
    command = [cli, "--backend", backend, application, "execute", *target, "--json"]

    def invoke(operation, *, expected_status="success", stale=False, **fields):
        request = json.dumps({"operation": operation, **fields}) + "\n"
        result = subprocess.run(command, env=env, input=request, text=True, capture_output=True, timeout=45)
        description = f"{backend} {application} {operation} on {document['path']}"
        try:
            value = json.loads(result.stdout)
            status = value["status"]
        except (json.JSONDecodeError, KeyError, TypeError) as error:
            raise RuntimeError(f"{description} did not return one typed JSON result, exit {result.returncode}.\n"
                               f"{result.stdout}{result.stderr}") from error
        allowed = {expected_status}
        expected_exit = 0 if expected_status == "success" else 1
        if stale:
            # Native writes compare against the current head. Office may no longer have the base revision.
            allowed = {"conflict"} if backend == "native" else {"conflict", "baseRevisionUnavailable"}
            expected_exit = 1
        if status not in allowed or result.returncode != expected_exit:
            raise RuntimeError(f"{description} expected {' or '.join(sorted(allowed))} and exit {expected_exit}, "
                               f"received {status} and exit {result.returncode}.\n{result.stdout}{result.stderr}")
        return value

    return invoke


def advanced_version(result, previous):
    version = result["version"]
    if not isinstance(version, str) or not version.strip() or version == previous:
        raise RuntimeError(f"Expected a new version after a write, received {result!r}.")
    return version


def check_excel(invoke, get_package):
    listed = invoke("listSheets")
    sheet, = listed["sheets"]
    expect(sheet["name"], "Sheet1", "Initial worksheet name")
    first = sheet["sheetId"]
    added = invoke("addSheet", version=listed["version"], sheetName="Totals")
    before_batch = advanced_version(added, listed["version"])
    second = added["addedSheetId"]
    typed = {"A1": ("string", "Synthetic Æ"), "B1": ("number", "12.5"),
             "C1": ("boolean", "1"), "D1": ("formula", "B1*2"), "E1": ("string", "Clear me")}
    totals = {"B2": ("number", "25")}
    batch = invoke("setCells", version=before_batch, sheets=[
        {"sheetId": sheet_id, "edits": [{"address": address, "value": {"type": kind, "rawValue": raw}}
                                       for address, (kind, raw) in values.items()]}
        for sheet_id, values in ((first, typed), (second, totals))
    ])
    after_batch = advanced_version(batch, before_batch)
    invoke("clearRange", stale=True, version=before_batch, sheetId=first, range="A1")
    ranged = invoke("readRange", sheetId=first, range="A1:E1")
    expect(ranged["version"], after_batch, "Workbook version after rejected stale clear")
    expect({cell["address"]: (cell["value"]["type"], cell["value"]["rawValue"]) for cell in ranged["cells"]},
           typed, "Typed CLI range result")
    cleared = invoke("clearRange", version=after_batch, sheetId=first, range="E1")
    advanced_version(cleared, after_batch)
    del typed["E1"]
    with ZipFile(BytesIO(get_package())) as package:
        parts = workbook_parts(package)
        expect(list(parts), ["Sheet1", "Totals"], "Downloaded worksheet names and order")
        expect(cell_values(package, parts["Sheet1"]), typed, "Downloaded typed cells and cleared range")
        expect(cell_values(package, parts["Totals"]), totals, "Downloaded second worksheet batch edit")


def check_powerpoint(invoke, get_package):
    listed = invoke("listSlides")
    initial, = listed["slides"]
    slide = initial["id"]
    read = invoke("readSlide", slideId=slide)
    title, = read["slide"]["shapes"]
    expect(title["text"], "Seed title", "Initial slide title")
    shape = title["id"]
    new_title = "Updated synthetic title"
    edit = invoke("setShapeText", version=read["version"], slideId=slide, shapeId=shape, text=new_title)
    after_title = advanced_version(edit, read["version"])
    invoke("setShapeText", stale=True, version=read["version"], slideId=slide, shapeId=shape, text="Stale title")
    expect(invoke("readSlide", slideId=slide)["version"], after_title, "Deck version after rejected stale edit")
    added = invoke("addSlide", version=after_title, layoutFromSlideId=slide)
    after_add = advanced_version(added, after_title)
    added_slide = added["addedSlideId"]
    expect([entry["id"] for entry in invoke("listSlides")["slides"]], [slide, added_slide], "Appended slide order")
    notes = "Synthetic speaker note\nSecond paragraph"
    noted = invoke("setSlideNotes", version=after_add, slideId=slide, text=notes)
    after_notes = advanced_version(noted, after_add)
    read_back = invoke("readSlide", slideId=slide)["slide"]
    expect(read_back["notes"], notes, "CLI speaker notes")
    expect(read_back["shapes"][0]["text"], new_title, "CLI title after rejected stale edit")
    deleted = invoke("deleteSlide", version=after_notes, slideId=added_slide)
    advanced_version(deleted, after_notes)
    with ZipFile(BytesIO(get_package())) as package:
        parts = slide_parts(package)
        expect(list(parts), [slide], "Downloaded deck after slide deletion")
        expect(shape_text(package, parts[slide], shape), new_title, "Downloaded shape text")
        expect(notes_text(package, parts[slide]), notes, "Downloaded speaker notes")


def smoke(dotnet, package, prepare_only):
    WORK.mkdir(parents=True, exist_ok=True)
    env = loopback_environment(dotnet)
    with tempfile.TemporaryDirectory(prefix="run-", dir=WORK) as temp:
        directory = Path(temp)
        config = directory / "NuGet.Config"
        config.write_text("<configuration><packageSources><clear /></packageSources></configuration>", encoding="utf-8")
        host = build_host(dotnet, directory, config, env)
        ca, certificate, private_key = create_certificate(directory, env)
        password = secrets.token_hex(18) + "Aa1!"
        with serve(dotnet, host, certificate, private_key, env | {"SMOKE_FIXTURE_PASSWORD": password}, directory) as fixture:
            origin = fixture["origin"]
            reader = sign_in(origin, ca, "smoke-reader", password)
            for backend in ("native", "office"):
                with ZipFile(BytesIO(download(reader, origin, fixture["fixtures"][f"{backend}.xlsx"]))) as workbook:
                    expect(list(workbook_parts(workbook)), ["Sheet1"], f"{backend} seed workbook")
                with ZipFile(BytesIO(download(reader, origin, fixture["fixtures"][f"{backend}.pptx"]))) as deck:
                    slide, = slide_parts(deck).values()
                    expect(shape_text(deck, slide, 2), "Seed title", f"{backend} seed presentation")
            print("Verified the loopback TLS host, WebDemo sign-in and four fixture downloads.", flush=True)
            if prepare_only:
                return
            cli = install_cli(package, dotnet, directory, config, env)
            cert_dir = directory / "empty-ca-directory"
            cert_dir.mkdir()
            cli_env = env | {"SSL_CERT_FILE": str(ca), "SSL_CERT_DIR": str(cert_dir),
                             "CELLBRIDGE_LOGIN": "smoke-writer", "CELLBRIDGE_PASSWORD": password}
            for backend in ("office", "native"):
                for name in ("workbook-as-presentation.pptx", "malformed-presentation.pptx"):
                    invoke = execute(cli, cli_env, backend, "powerpoint", origin, fixture["fixtures"][name])
                    invoke("listSlides", expected_status="unsupported")
            missing = execute(cli, cli_env, "office", "powerpoint", origin, {"path": "/shared/missing.pptx"})
            missing("listSlides", expected_status="notFound")
            print("Passed installed PowerPoint package failures and missing Office document.", flush=True)
            for backend in ("native", "office"):
                for application, extension, check in (("excel", "xlsx", check_excel),
                                                       ("powerpoint", "pptx", check_powerpoint)):
                    document = fixture["fixtures"][f"{backend}.{extension}"]
                    check(execute(cli, cli_env, backend, application, origin, document),
                          lambda: download(reader, origin, document))
                    print(f"Passed installed {backend} {application} commands and independent package download.", flush=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("package", type=Path, nargs="?", help="local .nupkg, defaults to packing the current CLI")
    parser.add_argument("--dotnet", type=Path, default=SDK, help="pinned dotnet executable")
    parser.add_argument("--prepare-only", action="store_true", help="verify the host, TLS and seeded files without the CLI")
    args = parser.parse_args()
    if sys.platform != "linux":
        parser.error("The smoke test uses Linux process-scoped CA trust.")
    if args.prepare_only and args.package:
        parser.error("--prepare-only does not take a package.")
    try:
        smoke(args.dotnet.resolve(strict=True), args.package.resolve(strict=True) if args.package else None, args.prepare_only)
    except (OSError, RuntimeError, subprocess.SubprocessError) as error:
        sys.exit(str(error))
