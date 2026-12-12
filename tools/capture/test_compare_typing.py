import json

import pytest
from mitmproxy import http
from wsproto.frame_protocol import Opcode

import test_inspect_capture
from inspect_capture import main
from test_capture_addon import capture_addon, env, make_flow
from test_websocket_capture import end, message, start


def timestamp(day, second):
    return f"2026-01-{day:02d}T12:00:{second:02d}Z"


def record_trial(run, monkeypatch, day, *, precommit_messages=False):
    time = timestamp(day, 0)
    monkeypatch.setattr(capture_addon, "_now", lambda: time)
    addon = capture_addon.CaptureAddon(env(run))
    time = timestamp(day, 5)
    sender = start(addon)
    time = timestamp(day, 12)
    receiver = start(addon)

    time = timestamp(day, 20)
    message(addon, sender, b"private presence")
    time = timestamp(day, 24)
    unrelated = make_flow(method="GET")
    unrelated.request.path = "/private-document?secret=local-only"
    addon.requestheaders(unrelated)
    addon.request(unrelated)
    time = timestamp(day, 30)
    unrelated.response = http.Response.make(200)
    addon.responseheaders(unrelated)
    addon.response(unrelated)
    if precommit_messages:
        message(addon, sender, b"private text")
        time = timestamp(day, 31)
        message(addon, receiver, b"private bytes", from_client=False, opcode=Opcode.BINARY)

    time = timestamp(day, 40)
    message(addon, receiver, b"commit", from_client=False)
    save = make_flow()
    suffix = "/CellStorageService" if day == 1 else ""
    save.request.path = f"/sites/lab/_vti_bin/CellStorage.svc{suffix}?secret=local-only"
    addon.requestheaders(save)
    addon.request(save)
    time = timestamp(day, 41)
    save.response = http.Response.make(200)
    addon.responseheaders(save)
    addon.response(save)

    time = timestamp(day, 47)
    end(addon, sender)
    time = timestamp(day, 50)
    end(addon, receiver)
    time = timestamp(day, 55)
    addon.done()
    return [addon.session_id, *addon.flow_ids.values()]


def comparison_args(reference, cellbridge):
    args = ["compare-typing", str(reference), str(cellbridge)]
    for day, trial in enumerate(("reference", "cellbridge"), 1):
        for i, phase in enumerate(("idle", "presence", "typing", "commit"), 1):
            args.extend([f"--{trial}-window", phase, timestamp(day, i * 10), timestamp(day, (i + 1) * 10)])
    return args


def test_compare_reference_and_cellbridge_by_phase(tmp_path, monkeypatch, capsys):
    reference, cellbridge = tmp_path / "private-reference", tmp_path / "private-cellbridge"
    private_ids = record_trial(reference, monkeypatch, 1, precommit_messages=True)
    private_ids.extend(record_trial(cellbridge, monkeypatch, 2))
    capsys.readouterr()

    assert main(comparison_args(reference, cellbridge)) == 0
    result = capsys.readouterr()
    assert result.err == ""
    for private in [*private_ids, str(tmp_path), "private", "sharepoint.test", "local-only", "2026-01"]:
        assert private not in result.out
    report = json.loads(result.out)
    for trial in report.values():
        assert all(window["duration_seconds"] == 10 for window in trial.values())
        assert trial["idle"]["http_request_starts"]["websocket_upgrade"] == 1
        assert trial["idle"]["http_response_headers"]["websocket_upgrade"] == 1
        assert len(trial["idle"]["websockets"]) == 2
        assert sum(connection["opened"] for connection in trial["idle"]["websockets"]) == 1
        assert all(not any(counts.values()) for connection in trial["idle"]["websockets"]
                   for counts in connection["messages"].values())
        assert trial["presence"]["http_request_starts"]["other"] == 1
        assert trial["typing"]["http_response_headers"]["other"] == 1
        assert trial["typing"]["http_request_starts"]["cellstorage_post"] == 0
        assert trial["commit"]["http_request_starts"]["cellstorage_post"] == 1
        assert trial["commit"]["http_response_headers"]["cellstorage_post"] == 1
        assert sum(connection["closed"] for connection in trial["commit"]["websockets"]) == 1

    ref = report["reference"]
    presence_sender, = [c["connection"] for c in ref["presence"]["websockets"]
                        if c["messages"]["client_to_server"]["text"]]
    typing_sender, = [c["connection"] for c in ref["typing"]["websockets"]
                      if c["messages"]["client_to_server"]["text"]]
    typing_receiver, = [c["connection"] for c in ref["typing"]["websockets"]
                        if c["messages"]["server_to_client"]["binary"]]
    assert presence_sender == typing_sender != typing_receiver
    assert sum(c["messages"]["server_to_client"]["text"] for c in ref["commit"]["websockets"]) == 1
    assert all(not any(counts.values()) for connection in report["cellbridge"]["typing"]["websockets"]
               for counts in connection["messages"].values())


@pytest.mark.parametrize(("phase", "bound", "value", "error"), [
    ("presence", 1, timestamp(1, 19), "non-overlapping"),
    ("typing", 2, timestamp(1, 30), "positive"),
    ("commit", 2, timestamp(1, 56), "within the capture"),
    ("idle", 1, "2026-01-01T12:00:10", "with a timezone"),
    ("typing", 0, "presence", "one window each"),
])
def test_compare_rejects_invalid_windows(tmp_path, monkeypatch, capsys, phase, bound, value, error):
    reference = tmp_path / "reference"
    record_trial(reference, monkeypatch, 1)
    capsys.readouterr()
    args = comparison_args(reference, tmp_path / "cellbridge")
    args[args.index(phase) + bound] = value
    assert main(args) == 1
    result = capsys.readouterr()
    assert result.out == ""
    assert error in result.err


def test_compare_requires_valid_runs_and_keeps_failures_private(tmp_path, monkeypatch, capsys):
    reference = tmp_path / "reference"
    cellbridge = tmp_path / "cellbridge"
    record_trial(reference, monkeypatch, 1)
    private_ids = record_trial(cellbridge, monkeypatch, 2)
    next((cellbridge / "files").glob("*.websocket.*.body.bin")).write_bytes(b"private corruption")
    capsys.readouterr()

    assert main(comparison_args(reference, cellbridge)) == 1
    result = capsys.readouterr()
    assert result.out == ""
    assert result.err == "error: cellbridge: capture failed validation; run validate locally for details\n"
    assert all(private not in result.err for private in private_ids)


def test_compare_rejects_legacy_http_only_capture(tmp_path, capsys):
    reference = test_inspect_capture.InspectCaptureTests().make_run(tmp_path)
    assert main(comparison_args(reference, tmp_path / "cellbridge")) == 1
    result = capsys.readouterr()
    assert result.out == ""
    assert "schema 2 proxy capture" in result.err
