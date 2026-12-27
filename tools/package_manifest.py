"""Validate the exact CellBridge package/symbol set and release provenance."""
import hashlib
import json
from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

LIBRARY_PROJECTS = ("CellBridge.FssHttpB", "CellBridge", "CellBridge.Client", "CellBridge.Storage.InMemory",
                    "CellBridge.Storage.PostgreSql", "CellBridge.Storage.SqlServer", "CellBridge.Storage.FileSystem",
                    "CellBridge.AspNetCore", "CellBridge.Lists", "CellBridge.Lists.PostgreSql",
                    "CellBridge.Lists.SqlServer", "CellBridge.Lists.AspNetCore", "CellBridge.Mcp.AspNetCore",
                    "CellBridge.Editors.AspNetCore")
TOOL_PROJECT = "CellBridge.Cli"
PROJECTS = (*LIBRARY_PROJECTS, TOOL_PROJECT)


def verify_tool(package, metadata):
    if [kind.get("name") for kind in metadata.findall(".//{*}packageType")] != ["DotnetTool"]:
        raise RuntimeError("CellBridge.Cli must declare the DotnetTool package type.")

    layout = "tools/net11.0/any/"
    settings = layout + "DotnetToolSettings.xml"
    required = {settings, *(layout + name for name in (
        "CellBridge.Cli.dll", "CellBridge.Cli.deps.json", "CellBridge.Cli.runtimeconfig.json",
        "CellBridge.Client.dll", "CellBridge.dll", "CellBridge.FssHttpB.dll",
        "WindowsBroker/CellBridge.Cli.Windows.dll", "WindowsBroker/CellBridge.Cli.Windows.deps.json",
        "WindowsBroker/Microsoft.Windows.SDK.NET.dll", "WindowsBroker/WinRT.Runtime.dll",
    ))}
    missing = required.difference(package.namelist())
    if missing:
        raise RuntimeError(f"Missing CellBridge.Cli tool files: {', '.join(sorted(missing))}.")
    commands = ET.fromstring(package.read(settings)).findall("./Commands/Command")
    if len(commands) != 1 or commands[0].attrib != {
        "Name": "cellbridge", "EntryPoint": "CellBridge.Cli.dll", "Runner": "dotnet"
    }:
        raise RuntimeError("CellBridge.Cli must install the cellbridge command.")


def verify_symbols(symbols, package_id, version, source_commit):
    with zipfile.ZipFile(symbols) as symbol_package:
        symbol_nuspec = next(n for n in symbol_package.namelist() if n.endswith(".nuspec"))
        symbol_metadata = ET.fromstring(symbol_package.read(symbol_nuspec))
        symbol_repository = symbol_metadata.find(".//{*}repository")
        if (symbol_metadata.findtext(".//{*}id") != package_id
                or symbol_metadata.findtext(".//{*}version") != version
                or symbol_repository is None or symbol_repository.get("commit") != source_commit):
            raise RuntimeError(f"Symbol package identity/version/commit mismatch in {symbols.name}.")
        if not any(n.startswith("lib/net11.0/") and n.endswith(".pdb") for n in symbol_package.namelist()):
            raise RuntimeError(f"Missing portable symbols in {symbols.name}.")


def build_manifest(output, version, source_commit, source_dirty):
    output = Path(output)
    expected = {f"{name}.{version}.nupkg" for name in PROJECTS}
    if {p.name for p in output.glob("*.nupkg")} != expected:
        raise RuntimeError("Packed artifacts do not match the expected package set and version.")
    if {p.name for p in output.glob("*.snupkg")} != {f"{name}.{version}.snupkg" for name in LIBRARY_PROJECTS}:
        raise RuntimeError("Symbol packages must match the shipping libraries and version.")
    manifest = {"version": version, "sourceCommit": source_commit, "sourceDirty": source_dirty, "packages": []}
    for path in sorted(output.glob("*.nupkg")):
        with zipfile.ZipFile(path) as package:
            nuspec = next(n for n in package.namelist() if n.endswith(".nuspec"))
            metadata = ET.fromstring(package.read(nuspec))
            package_id = path.name.removesuffix(f".{version}.nupkg")
            if metadata.findtext(".//{*}id") != package_id:
                raise RuntimeError(f"Incorrect package identity in {path.name}.")
            if metadata.findtext(".//{*}version") != version or metadata.findtext(".//{*}license") != "MIT":
                raise RuntimeError(f"Incorrect version or license in {path.name}.")
            if metadata.findtext(".//{*}readme") != "README.md" or "README.md" not in package.namelist():
                raise RuntimeError(f"Missing package readme in {path.name}.")
            if package_id == "CellBridge.Editors.AspNetCore":
                notice = "word-engine.LICENSE.txt"
                if notice not in package.namelist() or not package.read(notice).strip():
                    raise RuntimeError(f"Missing Word engine license notice in {path.name}.")
            repository = metadata.find(".//{*}repository")
            if repository is None or repository.get("url") != "https://github.com/PatrickMatthiesen/cellbridge":
                raise RuntimeError(f"Missing repository metadata in {path.name}.")
            if repository.get("commit") != source_commit:
                raise RuntimeError(f"Repository commit mismatch in {path.name}.")
            for dependency in metadata.findall(".//{*}dependency"):
                if (dependency.get("id") == "CellBridge" or dependency.get("id", "").startswith("CellBridge.")) and \
                        dependency.get("version") != version:
                    raise RuntimeError(f"Inconsistent internal dependency version in {path.name}.")
            if package_id == TOOL_PROJECT:
                verify_tool(package, metadata)
            elif not any(n.startswith("lib/net11.0/") and n.endswith(".dll") for n in package.namelist()):
                raise RuntimeError(f"Missing .NET 11 assembly in {path.name}.")
        entry = {"id": package_id, "file": path.name, "sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
                 "repositoryCommit": repository.get("commit")}
        if package_id != TOOL_PROJECT:
            symbols = path.with_suffix(".snupkg")
            verify_symbols(symbols, package_id, version, source_commit)
            entry.update(symbols=symbols.name, symbolsSha256=hashlib.sha256(symbols.read_bytes()).hexdigest())
        manifest["packages"].append(entry)
    return manifest


def validate_release(output, version, source_commit):
    output = Path(output)
    supplied = json.loads((output / "manifest.json").read_text())
    expected = build_manifest(output, version, source_commit, False)
    if supplied.get("sourceDirty") is not False or supplied != expected:
        raise RuntimeError("Release manifest, hashes or clean source provenance do not match the artifacts.")
    return supplied
