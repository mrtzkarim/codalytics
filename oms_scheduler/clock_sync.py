from __future__ import annotations

import ctypes
import math
import statistics
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from typing import Any
from urllib.parse import urlparse

import ntplib

DEFAULT_NTP_SERVERS: tuple[str, ...] = (
    "pool.ntp.org",
    "time.google.com",
    "time.cloudflare.com",
)


@dataclass(slots=True)
class NTPServerSample:
    server: str
    success: bool
    offset_sec: float | None = None
    delay_sec: float | None = None
    stratum: int | None = None
    error: str | None = None


@dataclass(slots=True)
class NTPSyncResult:
    median_offset_sec: float
    samples: list[NTPServerSample] = field(default_factory=list)
    successful_count: int = 0
    synced_at_epoch: float = 0.0

    @property
    def median_offset_ms(self) -> float:
        return self.median_offset_sec * 1000.0


@dataclass(slots=True)
class RTTBenchmarkResult:
    url: str
    method: str
    cold_rtt_ms: float | None
    samples_ms: list[float]
    min_ms: float
    avg_ms: float
    p95_ms: float
    status_codes: list[int]


class HighResolutionTimer:
    """Temporarily raises Windows OS timer resolution to 1ms with guaranteed cleanup."""

    def __init__(self, period_ms: int = 1) -> None:
        self.period_ms = period_ms
        self._active = False
        self._winmm: Any = None

    def __enter__(self) -> HighResolutionTimer:
        if sys.platform == "win32":
            try:
                self._winmm = ctypes.windll.winmm
                res = self._winmm.timeBeginPeriod(self.period_ms)
                self._active = res == 0
            except OSError:
                self._active = False
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        if self._active and self._winmm is not None:
            try:
                self._winmm.timeEndPeriod(self.period_ms)
            finally:
                self._active = False


def _query_single_ntp(server: str, timeout_sec: float) -> NTPServerSample:
    client = ntplib.NTPClient()
    try:
        response = client.request(server, version=3, timeout=timeout_sec)
        return NTPServerSample(
            server=server,
            success=True,
            offset_sec=float(response.offset),
            delay_sec=float(response.delay),
            stratum=int(response.stratum),
        )
    except Exception as exc:
        return NTPServerSample(
            server=server,
            success=False,
            error=str(exc),
        )


def sync_ntp_offset(
    servers: list[str] | tuple[str, ...] = DEFAULT_NTP_SERVERS,
    timeout_sec: float = 2.0,
) -> NTPSyncResult:
    server_list = list(servers) if servers else list(DEFAULT_NTP_SERVERS)
    samples: list[NTPServerSample] = []

    with ThreadPoolExecutor(max_workers=len(server_list)) as pool:
        future_map = {
            pool.submit(_query_single_ntp, srv, timeout_sec): srv for srv in server_list
        }
        for future in as_completed(future_map):
            samples.append(future.result())

    order_index = {srv: i for i, srv in enumerate(server_list)}
    samples.sort(key=lambda s: order_index.get(s.server, 999))

    valid_offsets = [s.offset_sec for s in samples if s.success and s.offset_sec is not None]
    median_offset = float(statistics.median(valid_offsets)) if valid_offsets else 0.0

    return NTPSyncResult(
        median_offset_sec=median_offset,
        samples=samples,
        successful_count=len(valid_offsets),
        synced_at_epoch=time.time(),
    )


def precise_wait_perf(deadline: float, spin_window_ms: float = 120.0) -> float:
    """Hybrid sleep + busy-wait targeting an exact time.perf_counter() deadline."""
    spin_window_sec = max(0.005, spin_window_ms / 1000.0)

    while True:
        remaining = deadline - time.perf_counter()
        if remaining <= spin_window_sec:
            break
        sleep_dur = min(remaining - spin_window_sec, 0.5)
        if sleep_dur > 0.001:
            time.sleep(sleep_dur)

    while time.perf_counter() < deadline:
        pass

    return time.perf_counter()


def precise_wait_until(
    target_epoch: float,
    ntp_offset: float = 0.0,
    spin_window_ms: float = 120.0,
) -> float:
    """Hybrid sleep + busy-wait until NTP-adjusted epoch time reaches target_epoch."""
    while True:
        remaining = target_epoch - (time.time() + ntp_offset)
        if remaining <= 1.0:
            break
        time.sleep(min(remaining - 0.8, 0.5))

    anchor_ntp = time.time() + ntp_offset
    anchor_perf = time.perf_counter()
    deadline_perf = anchor_perf + (target_epoch - anchor_ntp)
    woke_perf = precise_wait_perf(deadline_perf, spin_window_ms=spin_window_ms)
    return anchor_ntp + (woke_perf - anchor_perf)


def percentile(values: list[float], pct: float) -> float:
    if not values:
        return 0.0
    ordered = sorted(values)
    if len(ordered) == 1:
        return ordered[0]
    rank = (pct / 100.0) * (len(ordered) - 1)
    low = math.floor(rank)
    high = math.ceil(rank)
    if low == high:
        return ordered[low]
    weight = rank - low
    return ordered[low] * (1.0 - weight) + ordered[high] * weight


def derive_base_url(url: str) -> str:
    parsed = urlparse(url)
    return f"{parsed.scheme}://{parsed.netloc}/"


def benchmark_host_rtt(
    session: Any,
    url: str,
    method: str = "GET",
    headers: dict[str, str] | None = None,
    count: int = 5,
    timeout_sec: float = 10.0,
) -> RTTBenchmarkResult:
    req_headers = dict(headers or {})
    cold_rtt_ms: float | None = None
    samples_ms: list[float] = []
    status_codes: list[int] = []

    t0 = time.perf_counter()
    cold_resp = session.request(method, url, headers=req_headers, timeout=timeout_sec)
    cold_rtt_ms = (time.perf_counter() - t0) * 1000.0
    status_codes.append(int(cold_resp.status_code))

    for _ in range(max(1, count)):
        t_start = time.perf_counter()
        resp = session.request(method, url, headers=req_headers, timeout=timeout_sec)
        elapsed_ms = (time.perf_counter() - t_start) * 1000.0
        samples_ms.append(elapsed_ms)
        status_codes.append(int(resp.status_code))

    return RTTBenchmarkResult(
        url=url,
        method=method,
        cold_rtt_ms=cold_rtt_ms,
        samples_ms=samples_ms,
        min_ms=min(samples_ms),
        avg_ms=statistics.fmean(samples_ms),
        p95_ms=percentile(samples_ms, 95.0),
        status_codes=status_codes,
    )


def parse_target_time(
    target_time_str: str,
    ntp_offset: float = 0.0,
    reference_epoch: float | None = None,
    allow_past_rollover: bool = True,
) -> float:
    text = target_time_str.strip()
    now_ntp = reference_epoch if reference_epoch is not None else (time.time() + ntp_offset)

    if text.startswith("+"):
        return now_ntp + float(text[1:])

    now_dt = datetime.fromtimestamp(now_ntp)
    for fmt in ("%H:%M:%S.%f", "%H:%M:%S"):
        try:
            parsed = datetime.strptime(text, fmt)
            target_dt = now_dt.replace(
                hour=parsed.hour,
                minute=parsed.minute,
                second=parsed.second,
                microsecond=parsed.microsecond,
            )
            if allow_past_rollover and target_dt.timestamp() <= now_ntp:
                target_dt += timedelta(days=1)
            return target_dt.timestamp()
        except ValueError:
            continue

    raise ValueError(
        f"Invalid target_time '{target_time_str}'. Expected HH:MM:SS.mmm, HH:MM:SS, or +seconds."
    )


def format_epoch_hms(epoch: float) -> str:
    dt = datetime.fromtimestamp(epoch)
    return dt.strftime("%H:%M:%S.") + f"{dt.microsecond // 1000:03d}"


def format_epoch_iso(epoch: float) -> str:
    dt = datetime.fromtimestamp(epoch)
    return dt.strftime("%Y-%m-%dT%H:%M:%S.") + f"{dt.microsecond // 1000:03d}"
