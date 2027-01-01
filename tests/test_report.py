"""Report generation tests."""

from __future__ import annotations

import json

from exdumper.core import Workspace
from exdumper.report import build_report, render_html, write_report


def _workspace(tmp_path):
    ws = Workspace(tmp_path / "ws", label="test")
    ws.state_set("scan", {"version": {"build": "15.2.1258.12"}})
    ws.record("exploit.proxylogon", target="https://mail.corp.local", sid="S-1-5-21-1-2-3-1105")
    ws.save_text("loot.txt", "artifact")
    return ws


def test_build_report_collects_state_events_files(tmp_path):
    ws = _workspace(tmp_path)
    report = build_report(ws)
    assert report["state"]["scan"]["version"]["build"] == "15.2.1258.12"
    assert any(event["event"] == "exploit.proxylogon" for event in report["events"])
    paths = [item["path"] for item in report["files"]]
    assert any(path.endswith("loot.txt") for path in paths)
    assert report["totals"]["files"] >= 1


def test_write_report_creates_html_and_json(tmp_path):
    ws = _workspace(tmp_path)
    path = write_report(ws)
    assert path.exists()
    html = path.read_text(encoding="utf-8")
    assert "exploit.proxylogon" in html
    assert "S-1-5-21-1-2-3-1105" in html
    assert "15.2.1258.12" in html
    payload = json.loads((ws.root / "report.json").read_text())
    assert payload["workspace"] == str(ws.root)


def test_render_html_escapes_values():
    html = render_html(
        {
            "generated": "now",
            "workspace": "<script>alert(1)</script>",
            "state": {"k": "<b>x</b>"},
            "events": [{"ts": "t", "event": "<img>", "x": "&"}],
            "files": [],
            "totals": {"files": 0, "bytes": 0},
        }
    )
    assert "<script>alert(1)</script>" not in html
    assert "&lt;script&gt;" in html
