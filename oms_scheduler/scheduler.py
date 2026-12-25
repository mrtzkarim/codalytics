from __future__ import annotations

import json
import random
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

from rich.console import Console
from rich.table import Table

from clock_sync import (
    HighResolutionTimer,
    NTPSyncResult,
    derive_base_url,
    format_epoch_hms,
    format_epoch_iso,
    parse_target_time,
    precise_wait_perf,
    precise_wait_until,
    sync_ntp_offset,
)
from config_manager import PROJECT_ROOT

try:
    from curl_cffi import requests as curl_requests
except ImportError:
    curl_requests = None

try:
    import httpx
except ImportError:
    httpx = None


@dataclass(slots=True)
class HTTPResponseData:
    status_code: int
    body_text: str
    headers: dict[str, str]


@dataclass(slots=True)
class WarmupResult:
    url: str
    method: str
    status_code: int | None
    rtt_ms: float | None
    connection_id: str | None = None
    connection_reused: bool | None = None
    error: str | None = None


@dataclass(slots=True)
class BurstRecord:
    request_index: int
    scheduled_ntp_epoch: float
    scheduled_ntp_time: str
    actual_sent_ntp_epoch: float
    actual_sent_ntp_time: str
    timing_error_ms: float
    rtt_ms: float
    estimated_arrival_ntp_epoch: float
    estimated_arrival_ntp_time: str
    gap_from_prev_ms: float | None
    status_code: int
    response_body: str
    ntp_offset_ms: float
    warmup_status: int | None
    warmup_rtt_ms: float | None
    backend: str
    connection_id: str | None = None
    connection_reused: bool | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "request_index": self.request_index,
            "scheduled_ntp_time": self.scheduled_ntp_time,
            "scheduled_ntp_epoch": round(self.scheduled_ntp_epoch, 6),
            "actual_sent_ntp_time": self.actual_sent_ntp_time,
            "actual_sent_ntp_epoch": round(self.actual_sent_ntp_epoch, 6),
            "timing_error_ms": round(self.timing_error_ms, 4),
            "rtt_ms": round(self.rtt_ms, 4),
            "estimated_arrival_ntp_time": self.estimated_arrival_ntp_time,
            "estimated_arrival_ntp_epoch": round(self.estimated_arrival_ntp_epoch, 6),
            "gap_from_prev_ms": (
                round(self.gap_from_prev_ms, 4) if self.gap_from_prev_ms is not None else None
            ),
            "status_code": self.status_code,
            "response_body": self.response_body,
            "ntp_offset_ms": round(self.ntp_offset_ms, 4),
            "warmup_status": self.warmup_status,
            "warmup_rtt_ms": (
                round(self.warmup_rtt_ms, 4) if self.warmup_rtt_ms is not None else None
            ),
            "backend": self.backend,
            "connection_id": self.connection_id,
            "connection_reused": self.connection_reused,
        }


@dataclass(slots=True)
class ExecutionReport:
    backend: str
    target_epoch: float
    target_time_str: str
    ntp_sync: NTPSyncResult | None
    warmup: WarmupResult | None
    records: list[BurstRecord] = field(default_factory=list)
    log_path: Path | None = None


class PersistentHTTPClient:
    """Persistent HTTP session supporting curl_cffi (TLS impersonation) and httpx (HTTP/2)."""

    def __init__(
        self,
        backend: str = "curl_cffi",
        impersonate: str = "chrome",
        timeout_sec: float = 10.0,
        verify_tls: bool = True,
        trust_env: bool = False,
    ) -> None:
        self.requested_backend = backend.lower().strip()
        self.impersonate = impersonate
        self.timeout_sec = timeout_sec
        self.verify_tls = verify_tls
        self.trust_env = trust_env
        self.active_backend = ""
        self._session: Any = None

    def __enter__(self) -> PersistentHTTPClient:
        if self.requested_backend == "curl_cffi" and curl_requests is not None:
            self._session = curl_requests.Session(
                impersonate=self.impersonate,
                trust_env=self.trust_env,
            )
            self.active_backend = "curl_cffi"
        elif httpx is not None:
            self._session = httpx.Client(
                http2=True,
                verify=self.verify_tls,
                timeout=self.timeout_sec,
                trust_env=self.trust_env,
            )
            self.active_backend = "httpx"
        elif curl_requests is not None:
            self._session = curl_requests.Session(
                impersonate=self.impersonate,
                trust_env=self.trust_env,
            )
            self.active_backend = "curl_cffi"
        else:
            raise RuntimeError("Neither curl_cffi nor httpx is installed.")
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        if self._session is not None:
            try:
                self._session.close()
            finally:
                self._session = None

    @property
    def raw_session(self) -> Any:
        return self._session

    def send(
        self,
        method: str,
        url: str,
        headers: dict[str, str] | None = None,
        body_bytes: bytes | None = None,
        timeout_sec: float | None = None,
    ) -> HTTPResponseData:
        if self._session is None:
            raise RuntimeError("PersistentHTTPClient must be used inside a context manager.")

        timeout = timeout_sec if timeout_sec is not None else self.timeout_sec
        req_headers = headers or {}

        if self.active_backend == "curl_cffi":
            kwargs: dict[str, Any] = {
                "headers": req_headers,
                "timeout": timeout,
                "verify": self.verify_tls,
            }
            if body_bytes is not None:
                kwargs["data"] = body_bytes
            resp = self._session.request(method, url, **kwargs)
            raw_content = resp.content if resp.content is not None else b""
            body_text = raw_content.decode("utf-8", errors="replace")
            resp_headers = {str(k).lower(): str(v) for k, v in resp.headers.items()}
            return HTTPResponseData(
                status_code=int(resp.status_code),
                body_text=body_text,
                headers=resp_headers,
            )

        kwargs_hx: dict[str, Any] = {
            "headers": req_headers,
            "timeout": timeout,
        }
        if body_bytes is not None:
            kwargs_hx["content"] = body_bytes
        resp = self._session.request(method, url, **kwargs_hx)
        body_text = resp.content.decode("utf-8", errors="replace")
        resp_headers = {str(k).lower(): str(v) for k, v in resp.headers.items()}
        return HTTPResponseData(
            status_code=int(resp.status_code),
            body_text=body_text,
            headers=resp_headers,
        )


def _prepare_headers_and_body(
    headers: dict[str, str],
    payload: Any,
    method: str,
) -> tuple[dict[str, str], bytes | None]:
    req_headers = dict(headers)
    body_bytes: bytes | None = None

    if method.upper() not in ("GET", "HEAD", "DELETE") and payload is not None:
        if isinstance(payload, (dict, list)):
            body_bytes = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode(
                "utf-8"
            )
            if not any(k.lower() == "content-type" for k in req_headers):
                req_headers["Content-Type"] = "application/json; charset=utf-8"
        elif isinstance(payload, bytes):
            body_bytes = payload
        else:
            body_bytes = str(payload).encode("utf-8")

    return req_headers, body_bytes


def _prepare_warmup_headers(headers: dict[str, str]) -> dict[str, str]:
    return {
        k: v
        for k, v in headers.items()
        if k.lower() not in ("content-type", "content-length")
    }


def _resolve_log_path(log_dir_cfg: str) -> Path:
    log_dir = Path(log_dir_cfg)
    if not log_dir.is_absolute():
        log_dir = PROJECT_ROOT / log_dir
    log_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = log_dir / f"run_{stamp}.jsonl"
    suffix = 1
    while candidate.exists():
        candidate = log_dir / f"run_{stamp}_{suffix}.jsonl"
        suffix += 1
    return candidate


def _write_jsonl_log(records: list[BurstRecord], log_path: Path) -> None:
    lines = [json.dumps(r.to_dict(), ensure_ascii=False) for r in records]
    log_path.write_text("\n".join(lines) + ("\n" if lines else ""), encoding="utf-8")


def print_execution_summary(report: ExecutionReport, console: Console | None = None) -> None:
    out = console or Console()

    if report.warmup is not None:
        if report.warmup.error:
            out.print(f"[yellow]Warmup warning:[/yellow] {report.warmup.error}")
        else:
            conn_info = (
                f" | conn={report.warmup.connection_id}" if report.warmup.connection_id else ""
            )
            out.print(
                f"[cyan]Warmup:[/cyan] {report.warmup.method} {report.warmup.url} "
                f"-> HTTP {report.warmup.status_code} ({report.warmup.rtt_ms:.2f} ms{conn_info})"
            )

    table = Table(
        title=(
            f"Burst Execution Summary | backend={report.backend} | "
            f"target={report.target_time_str}"
        ),
        show_lines=False,
    )
    table.add_column("#", justify="right", style="cyan")
    table.add_column("Scheduled (NTP)", style="white")
    table.add_column("Sent (NTP)", style="white")
    table.add_column("Err (ms)", justify="right")
    table.add_column("Gap (ms)", justify="right")
    table.add_column("RTT (ms)", justify="right")
    table.add_column("Est. Arrival", style="green")
    table.add_column("HTTP", justify="center")
    table.add_column("Response Preview", max_width=52)

    for rec in report.records:
        err_style = "green" if abs(rec.timing_error_ms) < 2.0 else "yellow"
        http_style = (
            "green"
            if 200 <= rec.status_code < 300
            else ("red" if rec.status_code == 429 or rec.status_code <= 0 else "yellow")
        )
        preview = rec.response_body.replace("\n", " ").strip()
        if len(preview) > 52:
            preview = preview[:49] + "..."

        table.add_row(
            str(rec.request_index),
            format_epoch_hms(rec.scheduled_ntp_epoch),
            format_epoch_hms(rec.actual_sent_ntp_epoch),
            f"[{err_style}]{rec.timing_error_ms:+.3f}[/{err_style}]",
            f"{rec.gap_from_prev_ms:.1f}" if rec.gap_from_prev_ms is not None else "-",
            f"{rec.rtt_ms:.2f}",
            format_epoch_hms(rec.estimated_arrival_ntp_epoch),
            f"[{http_style}]{rec.status_code}[/{http_style}]",
            preview,
        )

    out.print(table)
    if report.log_path is not None:
        out.print(f"[dim]Log saved:[/dim] {report.log_path}")


def execute_scheduled_burst(
    config: dict[str, Any],
    *,
    target_epoch: float | None = None,
    ntp_offset_override: float | None = None,
    skip_ntp_sync: bool = False,
    log_path: Path | None = None,
    console: Console | None = None,
    seed: int | None = None,
    on_status: Callable[[dict[str, Any]], None] | None = None,
) -> ExecutionReport:
    out = console or Console()

    def _emit(stage: str, **extra: Any) -> None:
        if on_status is not None:
            try:
                on_status({"stage": stage, **extra})
            except Exception:
                pass
    req_cfg = config["request"]
    warmup_cfg = config["warmup"]
    timing_cfg = config["timing"]
    burst_cfg = config["burst"]
    client_cfg = config["client"]
    log_cfg = config["logging"]

    ntp_sync_result: NTPSyncResult | None = None
    if ntp_offset_override is not None:
        ntp_offset_sec = float(ntp_offset_override)
    elif skip_ntp_sync:
        ntp_offset_sec = 0.0
    else:
        ntp_sync_result = sync_ntp_offset(
            servers=timing_cfg.get("ntp_servers", []),
            timeout_sec=float(timing_cfg.get("ntp_timeout_sec", 2.0)),
        )
        ntp_offset_sec = ntp_sync_result.median_offset_sec

    if target_epoch is None:
        target_epoch = parse_target_time(
            str(timing_cfg["target_time"]),
            ntp_offset=ntp_offset_sec,
        )

    target_time_str = format_epoch_hms(target_epoch)
    spin_window_ms = float(timing_cfg.get("spin_window_ms", 120.0))
    warmup_lead_sec = max(0.0, float(warmup_cfg.get("warmup_lead_sec", 15.0)))
    burst_count = max(1, int(burst_cfg.get("burst_count", 4)))
    min_gap_ms = float(burst_cfg.get("min_gap_ms", 360.0))
    max_gap_ms = max(min_gap_ms, float(burst_cfg.get("max_gap_ms", 420.0)))

    order_url = str(req_cfg["order_url"]).strip()
    method = str(req_cfg.get("method", "POST")).strip().upper()
    req_headers, body_bytes = _prepare_headers_and_body(
        dict(req_cfg.get("headers", {})),
        req_cfg.get("payload"),
        method,
    )

    configured_warmup_url = str(warmup_cfg.get("warmup_url", "")).strip()
    if configured_warmup_url:
        warmup_url = configured_warmup_url
        warmup_method = "GET"
    else:
        warmup_url = derive_base_url(order_url)
        warmup_method = "HEAD"
    warmup_headers = _prepare_warmup_headers(req_headers)

    rng = random.Random(seed)
    records: list[BurstRecord] = []
    warmup_result: WarmupResult | None = None

    _emit(
        "synced",
        ntp_offset_ms=round(ntp_offset_sec * 1000.0, 3),
        ntp_ok=ntp_sync_result.successful_count if ntp_sync_result else 0,
        target_epoch=target_epoch,
        target_time=target_time_str,
        warmup_epoch=target_epoch - warmup_lead_sec,
        warmup_time=format_epoch_hms(target_epoch - warmup_lead_sec),
        burst_count=burst_count,
    )

    with HighResolutionTimer(1):
        with PersistentHTTPClient(
            backend=str(client_cfg.get("backend", "curl_cffi")),
            impersonate=str(client_cfg.get("impersonate", "chrome")),
            timeout_sec=float(client_cfg.get("timeout_sec", 10.0)),
            verify_tls=bool(client_cfg.get("verify_tls", True)),
            trust_env=bool(client_cfg.get("trust_env", False)),
        ) as client:
            backend_name = client.active_backend

            warmup_epoch = target_epoch - warmup_lead_sec
            now_ntp = time.time() + ntp_offset_sec
            if warmup_epoch > now_ntp:
                _emit(
                    "waiting_warmup",
                    warmup_epoch=warmup_epoch,
                    warmup_time=format_epoch_hms(warmup_epoch),
                    target_epoch=target_epoch,
                    target_time=target_time_str,
                    backend=backend_name,
                )
                out.print(
                    f"[dim]Waiting for pre-warm window at {format_epoch_hms(warmup_epoch)} "
                    f"({warmup_epoch - now_ntp:.2f}s)...[/dim]"
                )
                precise_wait_until(warmup_epoch, ntp_offset=ntp_offset_sec, spin_window_ms=30.0)

            t_warm_start = time.perf_counter()
            try:
                warm_resp = client.send(warmup_method, warmup_url, headers=warmup_headers)
                warm_rtt_ms = (time.perf_counter() - t_warm_start) * 1000.0
                reused_hdr = warm_resp.headers.get("x-connection-reused")
                warmup_result = WarmupResult(
                    url=warmup_url,
                    method=warmup_method,
                    status_code=warm_resp.status_code,
                    rtt_ms=warm_rtt_ms,
                    connection_id=warm_resp.headers.get("x-connection-id"),
                    connection_reused=(reused_hdr.lower() == "true") if reused_hdr else None,
                )
                out.print(
                    f"[cyan]Pre-warm completed:[/cyan] {warmup_method} {warmup_url} "
                    f"-> HTTP {warm_resp.status_code} in {warm_rtt_ms:.2f} ms"
                )
            except Exception as exc:
                warmup_result = WarmupResult(
                    url=warmup_url,
                    method=warmup_method,
                    status_code=None,
                    rtt_ms=None,
                    error=str(exc),
                )
                out.print(f"[yellow]Pre-warm failed (continuing):[/yellow] {exc}")

            _emit(
                "warmup_done",
                warmup_url=warmup_url,
                warmup_method=warmup_method,
                warmup_status=warmup_result.status_code if warmup_result else None,
                warmup_rtt_ms=round(warmup_result.rtt_ms, 2) if (warmup_result and warmup_result.rtt_ms is not None) else None,
                warmup_error=warmup_result.error if warmup_result else None,
            )

            remaining_to_target = target_epoch - (time.time() + ntp_offset_sec)
            _emit(
                "armed",
                target_epoch=target_epoch,
                target_time=target_time_str,
                remaining_sec=round(max(0.0, remaining_to_target), 3),
                burst_count=burst_count,
                backend=backend_name,
            )
            out.print(
                f"[bold green]Armed:[/bold green] {burst_count} sequential {method} requests "
                f"starting at {target_time_str} (in {max(0.0, remaining_to_target):.3f}s)"
            )

            while True:
                rem = target_epoch - (time.time() + ntp_offset_sec)
                if rem <= 1.0:
                    break
                time.sleep(min(rem - 0.8, 0.5))

            anchor_ntp_epoch = time.time() + ntp_offset_sec
            anchor_perf = time.perf_counter()
            target_perf = anchor_perf + (target_epoch - anchor_ntp_epoch)

            prev_sent_perf: float | None = None
            ntp_offset_ms = ntp_offset_sec * 1000.0

            for idx in range(burst_count):
                if idx == 0:
                    scheduled_perf = target_perf
                else:
                    assert prev_sent_perf is not None
                    gap_ms = rng.uniform(min_gap_ms, max_gap_ms)
                    scheduled_perf = prev_sent_perf + (gap_ms / 1000.0)

                if time.perf_counter() < scheduled_perf:
                    precise_wait_perf(scheduled_perf, spin_window_ms=spin_window_ms)

                sent_perf = time.perf_counter()
                try:
                    resp = client.send(
                        method,
                        order_url,
                        headers=req_headers,
                        body_bytes=body_bytes,
                    )
                    status_code = resp.status_code
                    body_text = resp.body_text
                    conn_id = resp.headers.get("x-connection-id")
                    reused_hdr = resp.headers.get("x-connection-reused")
                    conn_reused = (reused_hdr.lower() == "true") if reused_hdr else None
                except Exception as exc:
                    status_code = 0
                    body_text = f"REQUEST_ERROR: {exc}"
                    conn_id = None
                    conn_reused = None
                recv_perf = time.perf_counter()

                scheduled_ntp_epoch = anchor_ntp_epoch + (scheduled_perf - anchor_perf)
                actual_sent_ntp_epoch = anchor_ntp_epoch + (sent_perf - anchor_perf)
                timing_error_ms = (sent_perf - scheduled_perf) * 1000.0
                rtt_ms = (recv_perf - sent_perf) * 1000.0
                est_arrival_epoch = actual_sent_ntp_epoch + (rtt_ms / 2000.0)
                gap_from_prev_ms = (
                    (sent_perf - prev_sent_perf) * 1000.0 if prev_sent_perf is not None else None
                )

                records.append(
                    BurstRecord(
                        request_index=idx + 1,
                        scheduled_ntp_epoch=scheduled_ntp_epoch,
                        scheduled_ntp_time=format_epoch_iso(scheduled_ntp_epoch),
                        actual_sent_ntp_epoch=actual_sent_ntp_epoch,
                        actual_sent_ntp_time=format_epoch_iso(actual_sent_ntp_epoch),
                        timing_error_ms=timing_error_ms,
                        rtt_ms=rtt_ms,
                        estimated_arrival_ntp_epoch=est_arrival_epoch,
                        estimated_arrival_ntp_time=format_epoch_iso(est_arrival_epoch),
                        gap_from_prev_ms=gap_from_prev_ms,
                        status_code=status_code,
                        response_body=body_text,
                        ntp_offset_ms=ntp_offset_ms,
                        warmup_status=warmup_result.status_code if warmup_result else None,
                        warmup_rtt_ms=warmup_result.rtt_ms if warmup_result else None,
                        backend=backend_name,
                        connection_id=conn_id,
                        connection_reused=conn_reused,
                    )
                )
                prev_sent_perf = sent_perf

    resolved_log_path = log_path or _resolve_log_path(str(log_cfg.get("log_dir", "logs")))
    _write_jsonl_log(records, resolved_log_path)

    report = ExecutionReport(
        backend=backend_name,
        target_epoch=target_epoch,
        target_time_str=target_time_str,
        ntp_sync=ntp_sync_result,
        warmup=warmup_result,
        records=records,
        log_path=resolved_log_path,
    )
    print_execution_summary(report, console=out)
    _emit(
        "completed",
        log_path=str(resolved_log_path),
        record_count=len(records),
    )
    return report
