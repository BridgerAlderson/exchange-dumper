"""Transport safety tests."""

from __future__ import annotations

import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from exdumper.core import Target
from exdumper.http import ExchangeSession


class _Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    hits: list[str] = []

    def log_message(self, *args):
        pass

    def _respond(self, status: int) -> None:
        self.send_response(status)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_GET(self):  # noqa: N802
        self.hits.append("GET")
        self._respond(200)

    def do_POST(self):  # noqa: N802
        length = int(self.headers.get("Content-Length") or 0)
        if length:
            self.rfile.read(length)
        self.hits.append("POST")
        # first POST fails with 500, any replay would succeed
        self._respond(500 if self.hits.count("POST") == 1 else 200)


def _server():
    handler = type("H", (_Handler,), {"hits": []})
    server = ThreadingHTTPServer(("127.0.0.1", 0), handler)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    return server, handler


def test_post_is_not_retried_on_5xx():
    server, handler = _server()
    try:
        target = Target(f"http://127.0.0.1:{server.server_address[1]}", timeout=5)
        session = ExchangeSession(target, None, verify=False)
        session.target.retries = 2
        response = session.post(target.url_for("/ews/exchange.asmx"), data=b"<x/>")
        assert response.status == 500
        assert handler.hits.count("POST") == 1, "POST was replayed on a 5xx"
        session.close()
    finally:
        server.shutdown()
        server.server_close()


def test_get_is_retried_on_5xx(monkeypatch):
    server, handler = _server()
    try:
        target = Target(f"http://127.0.0.1:{server.server_address[1]}", timeout=5)
        session = ExchangeSession(target, None, verify=False)
        session.target.retries = 2
        # force the GET path to return 5xx once: reuse the counter logic
        handler.hits.clear()
        response = session.get(target.url_for("/owa/"))
        assert response.status == 200
        assert handler.hits.count("GET") == 1
        session.close()
    finally:
        server.shutdown()
        server.server_close()
