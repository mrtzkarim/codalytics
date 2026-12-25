from __future__ import annotations

import argparse
import json
import threading
import time
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any


class MockOMSState:
    def __init__(
        self,
        open_epoch: float,
        rate_limit_ms: float = 350.0,
        server_offset_ms: float = 0.0,
    ) -> None:
        self.open_epoch = open_epoch
        self.rate_limit_ms = rate_limit_ms
        self.server_offset_ms = server_offset_ms
        self._lock = threading.Lock()
        self._last_order_perf: float | None = None
        self._connection_seq = 0
        self._order_seq = 0
        self.events: list[dict[str, Any]] = []

    def next_connection_id(self) -> int:
        with self._lock:
            self._connection_seq += 1
            return self._connection_seq

    def server_now_epoch(self) -> float:
        return time.time() + (self.server_offset_ms / 1000.0)

    def evaluate_order(
        self,
        payload: dict[str, Any] | str | None,
        connection_id: int,
        connection_reused: bool,
    ) -> tuple[int, dict[str, Any]]:
        with self._lock:
            now_perf = time.perf_counter()
            now_epoch = self.server_now_epoch()
            now_iso = datetime.fromtimestamp(now_epoch).strftime("%H:%M:%S.") + f"{int((now_epoch % 1) * 1000):03d}"

            gap_ms: float | None = None
            if self._last_order_perf is not None:
                gap_ms = (now_perf - self._last_order_perf) * 1000.0
            self._last_order_perf = now_perf

            if gap_ms is not None and gap_ms < self.rate_limit_ms:
                body = {
                    "status": "rejected",
                    "code": "RATE_LIMIT",
                    "message": (
                        f"محدودیت فاصله زمانی ارسال سفارش (rate limit {self.rate_limit_ms:.0f}ms)"
                    ),
                    "gap_ms": round(gap_ms, 3),
                    "server_time": now_iso,
                    "connection_id": connection_id,
                    "connection_reused": connection_reused,
                }
                self.events.append(
                    {
                        "type": "order",
                        "http_status": 429,
                        "code": "RATE_LIMIT",
                        "gap_ms": gap_ms,
                        "server_epoch": now_epoch,
                        "connection_id": connection_id,
                        "connection_reused": connection_reused,
                    }
                )
                return 429, body

            delta_to_open_ms = (now_epoch - self.open_epoch) * 1000.0
            if now_epoch < self.open_epoch:
                body = {
                    "status": "rejected",
                    "code": "PRE_OPEN",
                    "message": "سفارش خارج از ساعت مجاز معاملات است (pre-open)",
                    "delta_to_open_ms": round(delta_to_open_ms, 3),
                    "server_time": now_iso,
                    "connection_id": connection_id,
                    "connection_reused": connection_reused,
                }
                self.events.append(
                    {
                        "type": "order",
                        "http_status": 400,
                        "code": "PRE_OPEN",
                        "gap_ms": gap_ms,
                        "delta_to_open_ms": delta_to_open_ms,
                        "server_epoch": now_epoch,
                        "connection_id": connection_id,
                        "connection_reused": connection_reused,
                    }
                )
                return 400, body

            self._order_seq += 1
            body = {
                "status": "accepted",
                "code": "ACCEPTED",
                "order_id": f"MOCK-{self._order_seq:05d}",
                "message": "سفارش با موفقیت ثبت شد",
                "received_after_open_ms": round(delta_to_open_ms, 3),
                "server_time": now_iso,
                "connection_id": connection_id,
                "connection_reused": connection_reused,
                "echo": payload if isinstance(payload, dict) else None,
            }
            self.events.append(
                {
                    "type": "order",
                    "http_status": 200,
                    "code": "ACCEPTED",
                    "gap_ms": gap_ms,
                    "delta_to_open_ms": delta_to_open_ms,
                    "server_epoch": now_epoch,
                    "connection_id": connection_id,
                    "connection_reused": connection_reused,
                }
            )
            return 200, body

    def record_warmup(self, method: str, path: str, connection_id: int, connection_reused: bool) -> None:
        with self._lock:
            self.events.append(
                {
                    "type": "warmup",
                    "method": method,
                    "path": path,
                    "server_epoch": self.server_now_epoch(),
                    "connection_id": connection_id,
                    "connection_reused": connection_reused,
                }
            )


class _MockOMSHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = True
    daemon_threads = True

    def __init__(self, server_address: tuple[str, int], state: MockOMSState) -> None:
        self.oms_state = state
        super().__init__(server_address, _MockOMSRequestHandler)


class _MockOMSRequestHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def setup(self) -> None:
        super().setup()
        server: _MockOMSHTTPServer = self.server  # type: ignore[assignment]
        self._connection_id = server.oms_state.next_connection_id()
        self._conn_request_count = 0

    def log_message(self, format: str, *args: Any) -> None:
        return

    def _send_json(
        self,
        status_code: int,
        payload: dict[str, Any] | None,
        *,
        head_only: bool = False,
    ) -> None:
        self._conn_request_count += 1
        reused = self._conn_request_count > 1
        body = (
            json.dumps(payload, ensure_ascii=False).encode("utf-8")
            if payload is not None
            else b""
        )

        self.send_response(status_code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Connection", "keep-alive")
        self.send_header("Keep-Alive", "timeout=60, max=100")
        self.send_header("X-Connection-Id", str(self._connection_id))
        self.send_header("X-Connection-Reused", "true" if reused else "false")
        self.end_headers()
        if not head_only and body:
            self.wfile.write(body)
        self.wfile.flush()

    def do_HEAD(self) -> None:
        server: _MockOMSHTTPServer = self.server  # type: ignore[assignment]
        reused = self._conn_request_count > 0
        server.oms_state.record_warmup("HEAD", self.path, self._connection_id, reused)
        self._send_json(200, None, head_only=True)

    def do_GET(self) -> None:
        server: _MockOMSHTTPServer = self.server  # type: ignore[assignment]
        reused = self._conn_request_count > 0
        server.oms_state.record_warmup("GET", self.path, self._connection_id, reused)
        self._send_json(
            200,
            {
                "status": "ok",
                "endpoint": self.path,
                "buying_power": 500000000,
                "connection_id": self._connection_id,
                "connection_reused": reused,
            },
        )

    def do_POST(self) -> None:
        server: _MockOMSHTTPServer = self.server  # type: ignore[assignment]
        content_len = int(self.headers.get("Content-Length", "0"))
        raw_body = self.rfile.read(content_len) if content_len > 0 else b""
        decoded = raw_body.decode("utf-8", errors="replace")
        try:
            payload: dict[str, Any] | str | None = json.loads(decoded) if decoded else None
        except json.JSONDecodeError:
            payload = decoded

        reused = self._conn_request_count > 0
        status_code, response_payload = server.oms_state.evaluate_order(
            payload=payload,
            connection_id=self._connection_id,
            connection_reused=reused,
        )
        self._send_json(status_code, response_payload)


class MockOMSServer:
    def __init__(
        self,
        host: str = "127.0.0.1",
        port: int = 0,
        open_in_sec: float = 5.0,
        open_epoch: float | None = None,
        rate_limit_ms: float = 350.0,
        server_offset_ms: float = 0.0,
    ) -> None:
        self.host = host
        self.requested_port = port
        self.open_epoch = open_epoch if open_epoch is not None else (time.time() + open_in_sec)
        self.state = MockOMSState(
            open_epoch=self.open_epoch,
            rate_limit_ms=rate_limit_ms,
            server_offset_ms=server_offset_ms,
        )
        self._httpd: _MockOMSHTTPServer | None = None
        self._thread: threading.Thread | None = None

    @property
    def port(self) -> int:
        if self._httpd is None:
            return self.requested_port
        return int(self._httpd.server_address[1])

    @property
    def base_url(self) -> str:
        return f"http://{self.host}:{self.port}"

    @property
    def warmup_url(self) -> str:
        return f"{self.base_url}/v1/user/balance"

    @property
    def order_url(self) -> str:
        return f"{self.base_url}/v1/orders"

    def start(self) -> MockOMSServer:
        self._httpd = _MockOMSHTTPServer((self.host, self.requested_port), self.state)
        self._thread = threading.Thread(target=self._httpd.serve_forever, daemon=True)
        self._thread.start()
        return self

    def stop(self) -> None:
        if self._httpd is not None:
            self._httpd.shutdown()
            self._httpd.server_close()
            self._httpd = None
        if self._thread is not None:
            self._thread.join(timeout=2.0)
            self._thread = None

    def __enter__(self) -> MockOMSServer:
        return self.start()

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        self.stop()


def main() -> None:
    parser = argparse.ArgumentParser(description="Local Mock Broker OMS Server")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--open-in", type=float, default=5.0, help="Seconds until market opens")
    parser.add_argument("--rate-limit-ms", type=float, default=350.0)
    parser.add_argument("--server-offset-ms", type=float, default=0.0)
    args = parser.parse_args()

    with MockOMSServer(
        host=args.host,
        port=args.port,
        open_in_sec=args.open_in,
        rate_limit_ms=args.rate_limit_ms,
        server_offset_ms=args.server_offset_ms,
    ) as server:
        open_str = datetime.fromtimestamp(server.open_epoch).strftime("%H:%M:%S.%f")[:-3]
        print(f"Mock OMS listening on {server.base_url}")
        print(f"Warmup endpoint : GET  {server.warmup_url}")
        print(f"Order endpoint  : POST {server.order_url}")
        print(f"Open window at  : {open_str} (rate limit {args.rate_limit_ms:.0f} ms)")
        print("Press Ctrl+C to stop.")
        try:
            while True:
                time.sleep(0.5)
        except KeyboardInterrupt:
            print("\nStopping Mock OMS...")


if __name__ == "__main__":
    main()
