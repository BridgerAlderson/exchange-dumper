#!/usr/bin/env python3
"""ExDumper - legacy-compatible mailbox dumper.

Kept for backwards compatibility with the original 2021 entry point. It now
runs on the v2 engine: real EWS, MIME-faithful exports, attachments and a
machine-readable index. New engagements should use the ``exdumper`` CLI.

    python3 ExDumper.py --domain CORP --user svc --password '...' \
        --server 10.0.0.5 --target victim@corp.local
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from exdumper.core import Credential, Target, UI, Workspace, set_ui
from exdumper.ews import EWSClient
from exdumper.http import ExchangeSession
from exdumper.post import dump_mailbox
from exdumper.utils import utcnow


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Exchange Server data dumper (v2 engine)")
    parser.add_argument("--domain", required=True, help="NetBIOS or DNS domain")
    parser.add_argument("--user", required=True, help="Username")
    parser.add_argument("--password", required=True, help="Password")
    parser.add_argument("--server", required=True, help="Exchange server IP/hostname")
    parser.add_argument("--target", required=True, help="Target mailbox SMTP address")
    parser.add_argument("--limit", type=int, default=500, help="Items per folder (default 500)")
    parser.add_argument("--folder", action="append", default=[], help="Only these folders")
    parser.add_argument("--verify", action="store_true", help="Verify the TLS certificate (default: off)")
    parser.add_argument("-o", "--output", default=".", help="Output directory")
    parser.add_argument("-v", "--verbose", action="count", default=0)
    return parser


def main() -> int:
    args = build_parser().parse_args()
    ui = UI(verbosity=args.verbose)
    set_ui(ui)
    target = Target(args.server, verify=args.verify)
    credential = Credential(f"{args.domain}\\{args.user}", args.password)
    session = ExchangeSession(target, credential, ui=ui)

    ews = EWSClient(session, target, ui=ui)
    probe = ews.probe_access(args.target)
    if probe["mode"] == "impersonation":
        ews.impersonate = args.target
        ews.mailbox = None
        ui.good(f"ApplicationImpersonation access to {args.target}")
    elif probe["mode"] == "delegate":
        ews.mailbox = args.target
        ui.good(f"Delegate (FullAccess) access to {args.target}")
    else:
        ui.warn(f"no explicit impersonation/delegate right detected ({probe.get('error', '')})")
        ui.info("attempting direct mailbox access")

    label = f"ExDump_{args.target.split('@')[0]}_{utcnow().strftime('%Y%m%d_%H%M%S')}"
    workspace = Workspace.create(Path(args.output), target, label=label)
    ui.info(f"dump directory: {workspace.root}")

    stats = dump_mailbox(
        ews,
        workspace,
        mailbox=args.target,
        folders=args.folder or None,
        limit=args.limit,
        ui=ui,
    )
    ui.good(
        f"done: {stats.items} items, {stats.attachments} attachments, "
        f"{stats.bytes / 1024 / 1024:.1f} MB -> {workspace.root / 'mailbox'}"
    )
    return 0 if stats.items else 1


if __name__ == "__main__":
    sys.exit(main())
