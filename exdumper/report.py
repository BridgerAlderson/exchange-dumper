"""Engagement reporting: JSON and standalone HTML."""

from __future__ import annotations

import html
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .core import Workspace
from .utils import human_size


def build_report(workspace: Workspace) -> dict[str, Any]:
    events = []
    if workspace.events_path.exists():
        for line in workspace.events_path.read_text(encoding="utf-8").splitlines():
            if line.strip():
                try:
                    events.append(json.loads(line))
                except json.JSONDecodeError:
                    continue
    files = []
    for path in sorted(workspace.root.rglob("*")):
        if path.is_file():
            files.append(
                {
                    "path": str(path.relative_to(workspace.root)),
                    "size": path.stat().st_size,
                }
            )
    return {
        "generated": datetime.now(timezone.utc).isoformat(),
        "workspace": str(workspace.root),
        "state": workspace.state,
        "events": events,
        "files": files,
        "totals": {
            "files": len(files),
            "bytes": sum(item["size"] for item in files),
        },
    }


def write_report(workspace: Workspace, *, path: Path | None = None) -> Path:
    report = build_report(workspace)
    target = path or (workspace.root / "report.html")
    target.write_text(render_html(report), encoding="utf-8")
    (workspace.root / "report.json").write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    return target


def render_html(report: dict[str, Any]) -> str:
    esc = html.escape
    rows = []
    for event in report.get("events", []):
        if event.get("event") == "http":
            continue
        fields = " ".join(
            f"<code>{esc(str(k))}</code>=<span>{esc(str(v))}</span>"
            for k, v in event.items()
            if k not in ("ts", "event")
        )
        rows.append(f"<tr><td>{esc(event.get('ts', ''))}</td><td><b>{esc(event.get('event', ''))}</b></td><td>{fields}</td></tr>")

    file_rows = "".join(
        f"<tr><td><code>{esc(item['path'])}</code></td><td>{human_size(item['size'])}</td></tr>"
        for item in report.get("files", [])
        if not item["path"].endswith(("events.jsonl",))
    )
    findings = report.get("state", {})
    finding_rows = "".join(
        f"<tr><td><b>{esc(str(key))}</b></td><td><pre>{esc(json.dumps(value, indent=2, default=str))}</pre></td></tr>"
        for key, value in findings.items()
    )
    totals = report.get("totals", {})
    return f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<title>ExDumper engagement report</title>
<style>
:root {{ color-scheme: dark; }}
body {{ background:#0d1117; color:#c9d1d9; font:14px/1.5 -apple-system,Segoe UI,Roboto,sans-serif; margin:0; padding:32px; }}
h1,h2 {{ color:#f0f6fc; }}
h1 {{ border-bottom:2px solid #f85149; padding-bottom:8px; }}
table {{ border-collapse:collapse; width:100%; margin:12px 0 28px; }}
th,td {{ border:1px solid #30363d; padding:6px 10px; vertical-align:top; text-align:left; }}
th {{ background:#161b22; }}
code {{ color:#79c0ff; }}
pre {{ margin:0; white-space:pre-wrap; color:#a5d6ff; }}
.meta {{ color:#8b949e; }}
.badge {{ background:#1f6feb; padding:2px 8px; border-radius:10px; font-size:12px; }}
</style></head>
<body>
<h1>Exchange engagement report</h1>
<p class="meta">Generated {esc(report.get('generated',''))} &middot; workspace <code>{esc(report.get('workspace',''))}</code>
&middot; <span class="badge">{totals.get('files',0)} files / {human_size(totals.get('bytes',0))}</span></p>
<h2>Findings &amp; state</h2>
<table><tr><th style="width:220px">Key</th><th>Value</th></tr>{finding_rows or '<tr><td colspan="2">No state recorded.</td></tr>'}</table>
<h2>Timeline</h2>
<table><tr><th style="width:200px">Time</th><th style="width:220px">Event</th><th>Details</th></tr>{''.join(rows) or '<tr><td colspan="3">No events.</td></tr>'}</table>
<h2>Collected files</h2>
<table><tr><th>Path</th><th>Size</th></tr>{file_rows or '<tr><td colspan="2">No files.</td></tr>'}</table>
</body></html>"""
