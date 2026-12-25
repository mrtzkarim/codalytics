"""Local Persian Web UI server for Precision OMS HTTP Scheduler.

Uses Python's standard library ThreadingHTTPServer (zero extra dependencies),
binds strictly to 127.0.0.1, and runs scheduled order bursts in an isolated
subprocess (execution_worker.py) to preserve sub-2ms timing precision.
"""

from __future__ import annotations

import argparse
import copy
import json
import os
import socket
import subprocess
import sys
import threading
import time
import webbrowser
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

from calibrator import (
    analyze_log_file,
    apply_calibrated_target,
    list_log_files,
    resolve_log_dir,
)
from clock_sync import (
    benchmark_host_rtt,
    derive_base_url,
    format_epoch_hms,
    parse_target_time,
    sync_ntp_offset,
)
from config_manager import DEFAULT_CONFIG_PATH, PROJECT_ROOT, load_config, save_config
from curl_parser import import_curl_to_config, set_warmup_url
from execution_worker import serialize_calibration
from scheduler import PersistentHTTPClient

UI_DIR = PROJECT_ROOT / "ui"
INDEX_HTML_PATH = UI_DIR / "index.html"
WORKER_SCRIPT = PROJECT_ROOT / "execution_worker.py"
MAX_BODY_BYTES = 2 * 1024 * 1024  # 2 MB safety cap

SENSITIVE_HEADER_TOKENS = ("auth", "cookie", "token", "secret", "key", "session")


def _mask_header_value(name: str, value: str) -> tuple[str, bool]:
    lower = name.lower()
    is_sensitive = any(tok in lower for tok in SENSITIVE_HEADER_TOKENS)
    if not is_sensitive:
        return value, False
    if not value:
        return "", True
    if len(value) <= 10:
        return "••••••••", True
    return f"{value[:6]}••••••{value[-4:]}", True


def _is_placeholder_config(config: dict[str, Any]) -> bool:
    req = config.get("request", {})
    url = str(req.get("order_url", "")).lower()
    headers = req.get("headers", {}) or {}
    if "example-broker.local" in url or not url.startswith(("http://", "https://")):
        return True
    for val in headers.values():
        s = str(val)
        if "YOUR_ACCESS_TOKEN_HERE" in s or "YOUR_SESSION_COOKIE_HERE" in s:
            return True
    return False


def _sanitize_config_for_ui(config: dict[str, Any]) -> dict[str, Any]:
    req = config.get("request", {})
    raw_headers = dict(req.get("headers", {}) or {})
    masked_headers: list[dict[str, Any]] = []
    has_auth = False
    has_cookie = False

    for k, v in raw_headers.items():
        kl = k.lower()
        if kl == "authorization" and str(v).strip() and "YOUR_ACCESS_TOKEN_HERE" not in str(v):
            has_auth = True
        if kl == "cookie" and str(v).strip() and "YOUR_SESSION_COOKIE_HERE" not in str(v):
            has_cookie = True
        masked_val, sensitive = _mask_header_value(k, str(v))
        masked_headers.append(
            {
                "name": k,
                "value": masked_val,
                "sensitive": sensitive,
            }
        )

    return {
        "request": {
            "order_url": str(req.get("order_url", "")),
            "method": str(req.get("method", "POST")),
            "payload": copy.deepcopy(req.get("payload")),
            "headers_count": len(raw_headers),
            "has_authorization": has_auth,
            "has_cookie": has_cookie,
            "masked_headers": masked_headers,
        },
        "warmup": copy.deepcopy(config.get("warmup", {})),
        "timing": copy.deepcopy(config.get("timing", {})),
        "burst": copy.deepcopy(config.get("burst", {})),
        "client": copy.deepcopy(config.get("client", {})),
        "calibration": copy.deepcopy(config.get("calibration", {})),
        "logging": copy.deepcopy(config.get("logging", {})),
    }


class ExecutionManager:
    """Manages a single isolated execution worker subprocess and live status state."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._proc: subprocess.Popen[str] | None = None
        self._ntp_cache: dict[str, Any] | None = None
        self._state: dict[str, Any] = self._blank_state()

    @staticmethod
    def _blank_state() -> dict[str, Any]:
        return {
            "state": "idle",  # idle | running | completed | cancelled | error
            "mode": None,  # mock | live
            "stage": "idle",
            "started_at_epoch": None,
            "target_epoch": None,
            "target_time": None,
            "warmup_epoch": None,
            "warmup_time": None,
            "warmup_info": None,
            "mock_open_time": None,
            "ntp_offset_ms": None,
            "backend": None,
            "burst_count": None,
            "events": [],
            "report": None,
            "calibration": None,
            "error": None,
        }

    def set_ntp_cache(self, data: dict[str, Any]) -> None:
        with self._lock:
            self._ntp_cache = copy.deepcopy(data)

    def get_ntp_cache(self) -> dict[str, Any] | None:
        with self._lock:
            return copy.deepcopy(self._ntp_cache)

    def get_job_snapshot(self) -> dict[str, Any]:
        with self._lock:
            return copy.deepcopy(self._state)

    def is_running(self) -> bool:
        with self._lock:
            return self._proc is not None and self._proc.poll() is None

    def start_job(
        self,
        mode: str,
        *,
        open_in_sec: float = 5.0,
        rate_limit_ms: float = 350.0,
    ) -> dict[str, Any]:
        prev_proc_to_reap: subprocess.Popen[str] | None = None
        with self._lock:
            if self._proc is not None and self._proc.poll() is None:
                if self._state["state"] == "running":
                    raise RuntimeError(
                        "یک عملیات ارسال هم‌اکنون در حال اجرا است. ابتدا آن را لغو کنید."
                    )
                prev_proc_to_reap = self._proc

        if prev_proc_to_reap is not None:
            try:
                prev_proc_to_reap.wait(timeout=2.0)
            except subprocess.TimeoutExpired:
                prev_proc_to_reap.kill()
                prev_proc_to_reap.wait(timeout=1.0)

        with self._lock:
            if self._proc is not None and self._proc.poll() is None:
                raise RuntimeError("یک عملیات ارسال هم‌اکنون در حال اجرا است. ابتدا آن را لغو کنید.")

            cmd = [
                sys.executable,
                "-u",
                str(WORKER_SCRIPT),
                "--mode",
                mode,
                "--config",
                str(DEFAULT_CONFIG_PATH),
            ]
            if mode == "mock":
                cmd.extend(
                    [
                        "--open-in-sec",
                        str(open_in_sec),
                        "--rate-limit-ms",
                        str(rate_limit_ms),
                    ]
                )

            creationflags = 0
            if sys.platform == "win32" and hasattr(subprocess, "CREATE_NO_WINDOW"):
                creationflags = subprocess.CREATE_NO_WINDOW

            env = os.environ.copy()
            env["PYTHONUTF8"] = "1"
            env["PYTHONIOENCODING"] = "utf-8"

            proc = subprocess.Popen(
                cmd,
                cwd=str(PROJECT_ROOT),
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                errors="replace",
                bufsize=1,
                env=env,
                creationflags=creationflags,
            )
            self._proc = proc
            self._state = self._blank_state()
            self._state["state"] = "running"
            self._state["mode"] = mode
            self._state["stage"] = "starting"
            self._state["started_at_epoch"] = time.time()
            self._append_event_locked("شروع پروسه ایزوله اجرا...")

            reader = threading.Thread(
                target=self._watch_process,
                args=(proc,),
                daemon=True,
            )
            reader.start()
            return copy.deepcopy(self._state)

    def cancel_job(self) -> dict[str, Any]:
        with self._lock:
            proc = self._proc
            if proc is None or proc.poll() is not None:
                return copy.deepcopy(self._state)
            self._state["state"] = "cancelled"
            self._state["stage"] = "cancelled"
            self._append_event_locked("دستور لغو فوری توسط کاربر ارسال شد.")

        try:
            proc.terminate()
            try:
                proc.wait(timeout=1.5)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.wait(timeout=1.5)
        except Exception:
            pass

        with self._lock:
            if self._proc is proc:
                self._proc = None
            return copy.deepcopy(self._state)

    def _append_event_locked(self, text: str) -> None:
        stamp = format_epoch_hms(time.time())
        events = self._state["events"]
        events.append({"time": stamp, "text": text})
        if len(events) > 40:
            del events[:-40]

    def _handle_worker_event(self, payload: dict[str, Any]) -> None:
        evt_type = payload.get("type")
        with self._lock:
            if self._state["state"] == "cancelled":
                return

            if evt_type == "status":
                stage = str(payload.get("stage", ""))
                self._state["stage"] = stage
                for key in (
                    "target_epoch",
                    "target_time",
                    "warmup_epoch",
                    "warmup_time",
                    "mock_open_time",
                    "ntp_offset_ms",
                    "backend",
                    "burst_count",
                ):
                    if key in payload and payload[key] is not None:
                        self._state[key] = payload[key]

                if stage == "mock_started":
                    self._append_event_locked(
                        f"سرور آزمایشی آماده شد (باز شدن در {payload.get('mock_open_time')})."
                    )
                elif stage == "syncing_ntp":
                    self._append_event_locked("در حال همگام‌سازی ساعت با سرورهای NTP...")
                elif stage == "synced":
                    offset = payload.get("ntp_offset_ms", 0.0)
                    self._append_event_locked(
                        f"همگام‌سازی انجام شد (اختلاف NTP: {offset:+.2f} ms) | هدف: {payload.get('target_time')}"
                    )
                elif stage == "waiting_warmup":
                    self._append_event_locked(
                        f"در انتظار زمان پیش‌گرمایش اتصال ({payload.get('warmup_time')})..."
                    )
                elif stage == "warmup_done":
                    self._state["warmup_info"] = {
                        "url": payload.get("warmup_url"),
                        "method": payload.get("warmup_method"),
                        "status_code": payload.get("warmup_status"),
                        "rtt_ms": payload.get("warmup_rtt_ms"),
                        "error": payload.get("warmup_error"),
                    }
                    if payload.get("warmup_error"):
                        self._append_event_locked(
                            f"پیش‌گرمایش با خطا مواجه شد (ادامه می‌دهیم): {payload.get('warmup_error')}"
                        )
                    else:
                        self._append_event_locked(
                            f"اتصال گرم شد: HTTP {payload.get('warmup_status')} در {payload.get('warmup_rtt_ms')} ms"
                        )
                elif stage == "armed":
                    self._append_event_locked(
                        f"آماده‌باش نهایی ({payload.get('burst_count')} درخواست) تا ساعت {payload.get('target_time')}..."
                    )
                elif stage == "completed":
                    self._append_event_locked("ارسال سفارش‌ها کامل شد و لاگ ذخیره گردید.")

            elif evt_type == "result":
                self._state["report"] = payload.get("report")
                self._state["calibration"] = payload.get("calibration")
                self._state["state"] = "completed"
                self._state["stage"] = "completed"

            elif evt_type == "cancelled":
                self._state["state"] = "cancelled"
                self._state["stage"] = "cancelled"
                self._append_event_locked(str(payload.get("message") or "اجرا لغو شد."))

            elif evt_type == "error":
                self._state["state"] = "error"
                self._state["stage"] = "error"
                self._state["error"] = str(payload.get("message") or "خطای نامشخص")
                self._append_event_locked(f"خطا: {self._state['error']}")

    def _watch_process(self, proc: subprocess.Popen[str]) -> None:
        try:
            assert proc.stdout is not None
            for raw_line in proc.stdout:
                line = raw_line.strip()
                if not line:
                    continue
                try:
                    data = json.loads(line)
                    if isinstance(data, dict):
                        self._handle_worker_event(data)
                except json.JSONDecodeError:
                    with self._lock:
                        self._append_event_locked(line)
        finally:
            stderr_text = ""
            try:
                if proc.stderr is not None:
                    stderr_text = proc.stderr.read().strip()
            except Exception:
                pass
            rc = proc.wait()
            with self._lock:
                if self._proc is proc:
                    self._proc = None
                if self._state["state"] == "running":
                    if rc == 0:
                        self._state["state"] = "completed"
                        self._state["stage"] = "completed"
                    else:
                        self._state["state"] = "error"
                        self._state["stage"] = "error"
                        self._state["error"] = (
                            stderr_text or f"پروسه اجرا با کد خطای {rc} متوقف شد."
                        )
                        self._append_event_locked(f"خطا: {self._state['error']}")


MANAGER = ExecutionManager()


def _run_network_benchmark(probe_url_override: str | None = None) -> dict[str, Any]:
    config = load_config(DEFAULT_CONFIG_PATH)
    timing_cfg = config["timing"]
    client_cfg = config["client"]
    req_cfg = config["request"]
    warmup_cfg = config["warmup"]

    ntp = sync_ntp_offset(
        servers=timing_cfg.get("ntp_servers", []),
        timeout_sec=float(timing_cfg.get("ntp_timeout_sec", 2.0)),
    )
    ntp_dict = {
        "median_offset_sec": ntp.median_offset_sec,
        "median_offset_ms": round(ntp.median_offset_ms, 3),
        "successful_count": ntp.successful_count,
        "total_count": len(ntp.samples),
        "synced_at_epoch": ntp.synced_at_epoch,
        "synced_at_hms": format_epoch_hms(ntp.synced_at_epoch),
        "samples": [
            {
                "server": s.server,
                "success": s.success,
                "offset_ms": round(s.offset_sec * 1000.0, 3) if s.offset_sec is not None else None,
                "delay_ms": round(s.delay_sec * 1000.0, 2) if s.delay_sec is not None else None,
                "stratum": s.stratum,
                "error": s.error,
            }
            for s in ntp.samples
        ],
    }
    MANAGER.set_ntp_cache(ntp_dict)

    warmup_url = str(warmup_cfg.get("warmup_url", "")).strip()
    order_url = str(req_cfg.get("order_url", "")).strip()
    target_probe = (probe_url_override or "").strip() or warmup_url or derive_base_url(order_url)
    method = "GET" if (probe_url_override or warmup_url) else "HEAD"
    probe_count = int(timing_cfg.get("rtt_probe_count", 5))

    headers = {
        k: v
        for k, v in (req_cfg.get("headers") or {}).items()
        if k.lower() not in ("content-type", "content-length")
    }

    rtt_dict: dict[str, Any] | None = None
    rtt_error: str | None = None

    if "example-broker.local" in target_probe.lower():
        rtt_error = (
            "آدرس کارگزاری هنوز مقدار نمونه (example-broker.local) است. "
            "ابتدا دستور cURL واقعی خود را وارد کنید."
        )
    else:
        try:
            with PersistentHTTPClient(
                backend=str(client_cfg.get("backend", "curl_cffi")),
                impersonate=str(client_cfg.get("impersonate", "chrome")),
                timeout_sec=float(client_cfg.get("timeout_sec", 10.0)),
                verify_tls=bool(client_cfg.get("verify_tls", True)),
                trust_env=bool(client_cfg.get("trust_env", False)),
            ) as client:
                rtt = benchmark_host_rtt(
                    client.raw_session,
                    target_probe,
                    method=method,
                    headers=headers,
                    count=probe_count,
                    timeout_sec=float(client_cfg.get("timeout_sec", 10.0)),
                )
                rtt_dict = {
                    "backend": client.active_backend,
                    "url": rtt.url,
                    "method": rtt.method,
                    "cold_rtt_ms": round(rtt.cold_rtt_ms, 2) if rtt.cold_rtt_ms is not None else None,
                    "min_ms": round(rtt.min_ms, 2),
                    "avg_ms": round(rtt.avg_ms, 2),
                    "p95_ms": round(rtt.p95_ms, 2),
                    "one_way_ms": round(rtt.avg_ms / 2.0, 2),
                    "status_codes": rtt.status_codes,
                }
        except Exception as exc:
            rtt_error = str(exc)

    return {
        "ntp": ntp_dict,
        "rtt": rtt_dict,
        "rtt_error": rtt_error,
    }


def _update_config_from_ui(body: dict[str, Any]) -> dict[str, Any]:
    config = load_config(DEFAULT_CONFIG_PATH)

    if "warmup" in body and isinstance(body["warmup"], dict):
        w = body["warmup"]
        if "warmup_url" in w:
            config["warmup"]["warmup_url"] = str(w["warmup_url"] or "").strip()
        if "warmup_lead_sec" in w:
            lead = float(w["warmup_lead_sec"])
            if lead < 0 or lead > 600:
                raise ValueError("زمان پیش‌گرمایش باید بین 0 تا 600 ثانیه باشد.")
            config["warmup"]["warmup_lead_sec"] = lead

    if "timing" in body and isinstance(body["timing"], dict):
        t = body["timing"]
        if "target_time" in t:
            target_str = str(t["target_time"]).strip()
            parse_target_time(target_str)  # validates format
            config["timing"]["target_time"] = target_str
        if "spin_window_ms" in t:
            spin = float(t["spin_window_ms"])
            if spin < 5 or spin > 1000:
                raise ValueError("بازه spin_window_ms باید بین 5 تا 1000 میلی‌ثانیه باشد.")
            config["timing"]["spin_window_ms"] = spin
        if "rtt_probe_count" in t:
            cnt = int(t["rtt_probe_count"])
            if cnt < 1 or cnt > 20:
                raise ValueError("تعداد تست پینگ باید بین 1 تا 20 باشد.")
            config["timing"]["rtt_probe_count"] = cnt

    if "burst" in body and isinstance(body["burst"], dict):
        b = body["burst"]
        if "burst_count" in b:
            bc = int(b["burst_count"])
            if bc < 1 or bc > 30:
                raise ValueError("تعداد درخواست (burst_count) باید بین 1 تا 30 باشد.")
            config["burst"]["burst_count"] = bc
        min_gap = float(b.get("min_gap_ms", config["burst"]["min_gap_ms"]))
        max_gap = float(b.get("max_gap_ms", config["burst"]["max_gap_ms"]))
        if min_gap < 0 or max_gap < min_gap:
            raise ValueError("حداکثر فاصله زمانی باید بزرگ‌تر یا مساوی حداقل فاصله باشد.")
        config["burst"]["min_gap_ms"] = min_gap
        config["burst"]["max_gap_ms"] = max_gap

    if "client" in body and isinstance(body["client"], dict):
        c = body["client"]
        if "backend" in c:
            backend = str(c["backend"]).strip()
            if backend not in ("curl_cffi", "httpx"):
                raise ValueError("کلاینت HTTP باید curl_cffi یا httpx باشد.")
            config["client"]["backend"] = backend
        if "timeout_sec" in c:
            timeout = float(c["timeout_sec"])
            if timeout <= 0 or timeout > 60:
                raise ValueError("timeout_sec باید بین 0.1 تا 60 ثانیه باشد.")
            config["client"]["timeout_sec"] = timeout

    if "calibration" in body and isinstance(body["calibration"], dict):
        cal = body["calibration"]
        if "safety_buffer_ms" in cal:
            buf = float(cal["safety_buffer_ms"])
            if buf < -500 or buf > 2000:
                raise ValueError("مقدار safety_buffer_ms نامعتبر است.")
            config["calibration"]["safety_buffer_ms"] = buf

    if "request" in body and isinstance(body["request"], dict):
        r = body["request"]
        if "order_url" in r:
            url = str(r["order_url"]).strip()
            if not url.startswith(("http://", "https://")):
                raise ValueError("آدرس سفارش باید با http:// یا https:// شروع شود.")
            config["request"]["order_url"] = url
        if "method" in r:
            method = str(r["method"]).strip().upper()
            if method not in ("GET", "POST", "PUT", "PATCH", "DELETE"):
                raise ValueError("متد HTTP نامعتبر است.")
            config["request"]["method"] = method
        if "payload" in r:
            config["request"]["payload"] = r["payload"]

    save_config(config, DEFAULT_CONFIG_PATH)
    return config


class OMSRequestHandler(BaseHTTPRequestHandler):
    server_version = "OMSSchedulerUI/1.0"

    def log_message(self, format: str, *args: Any) -> None:
        # Keep console quiet unless explicitly debugging
        return

    def _send_json(self, status: int, data: dict[str, Any]) -> None:
        raw = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def _send_html(self, path: Path) -> None:
        if not path.exists():
            self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "UI file not found."})
            return
        raw = path.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def _read_json_body(self) -> dict[str, Any]:
        length_hdr = self.headers.get("Content-Length", "0").strip()
        try:
            length = int(length_hdr)
        except ValueError as exc:
            raise ValueError("Invalid Content-Length header.") from exc
        if length < 0 or length > MAX_BODY_BYTES:
            raise ValueError("اندازه بدنه درخواست بیش از حد مجاز است.")
        if length == 0:
            return {}
        raw = self.rfile.read(length).decode("utf-8")
        parsed = json.loads(raw)
        if not isinstance(parsed, dict):
            raise ValueError("بدنه JSON باید یک شیء (object) باشد.")
        return parsed

    def _send_static_font(self, filename: str) -> None:
        safe_name = Path(filename).name
        font_path = UI_DIR / "fonts" / safe_name
        if not font_path.exists() or not font_path.is_file():
            self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "Font not found."})
            return
        raw = font_path.read_bytes()
        content_type = "font/woff2" if safe_name.endswith(".woff2") else "application/octet-stream"
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "public, max-age=86400")
        self.end_headers()
        self.wfile.write(raw)

    def do_GET(self) -> None:
        path = urlparse(self.path).path
        try:
            if path in ("/", "/index.html"):
                self._send_html(INDEX_HTML_PATH)
                return

            if path.startswith("/fonts/"):
                self._send_static_font(path[len("/fonts/"):])
                return

            if path == "/api/state":
                config = load_config(DEFAULT_CONFIG_PATH)
                ntp_cache = MANAGER.get_ntp_cache()
                offset_sec = float(ntp_cache["median_offset_sec"]) if ntp_cache else 0.0
                now_epoch = time.time()
                self._send_json(
                    HTTPStatus.OK,
                    {
                        "ok": True,
                        "config": _sanitize_config_for_ui(config),
                        "is_placeholder": _is_placeholder_config(config),
                        "server_time_epoch": now_epoch,
                        "ntp_offset_sec": offset_sec,
                        "ntp_cache": ntp_cache,
                        "job": MANAGER.get_job_snapshot(),
                    },
                )
                return

            if path == "/api/logs":
                config = load_config(DEFAULT_CONFIG_PATH)
                log_dir = resolve_log_dir(config)
                files = list_log_files(log_dir)
                items = []
                for p in files[:30]:
                    st = p.stat()
                    items.append(
                        {
                            "name": p.name,
                            "size_bytes": st.st_size,
                            "modified_iso": datetime.fromtimestamp(st.st_mtime).strftime(
                                "%Y-%m-%d %H:%M:%S"
                            ),
                        }
                    )
                self._send_json(HTTPStatus.OK, {"ok": True, "logs": items})
                return

            self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "مسیر پیدا نشد."})
        except Exception as exc:
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": str(exc)})

    def do_POST(self) -> None:
        path = urlparse(self.path).path
        try:
            body = self._read_json_body()

            if path == "/api/import-curl":
                raw_curl = str(body.get("raw_curl", "")).strip()
                if not raw_curl:
                    self._send_json(
                        HTTPStatus.BAD_REQUEST,
                        {"ok": False, "error": "متن دستور cURL خالی است."},
                    )
                    return

                parsed, config = import_curl_to_config(raw_curl, DEFAULT_CONFIG_PATH)
                if "warmup_url" in body and body["warmup_url"] is not None:
                    warmup_url = str(body["warmup_url"]).strip()
                    if warmup_url:
                        config = set_warmup_url(warmup_url, DEFAULT_CONFIG_PATH)

                has_auth = any(k.lower() == "authorization" for k in parsed.headers)
                has_cookie = any(k.lower() == "cookie" for k in parsed.headers)
                self._send_json(
                    HTTPStatus.OK,
                    {
                        "ok": True,
                        "parsed": {
                            "detected_format": parsed.detected_format,
                            "method": parsed.method,
                            "order_url": parsed.order_url,
                            "headers_count": len(parsed.headers),
                            "has_authorization": has_auth,
                            "has_cookie": has_cookie,
                            "payload_type": type(parsed.payload).__name__,
                        },
                        "config": _sanitize_config_for_ui(config),
                        "is_placeholder": _is_placeholder_config(config),
                    },
                )
                return

            if path == "/api/config":
                config = _update_config_from_ui(body)
                self._send_json(
                    HTTPStatus.OK,
                    {
                        "ok": True,
                        "config": _sanitize_config_for_ui(config),
                        "is_placeholder": _is_placeholder_config(config),
                    },
                )
                return

            if path == "/api/benchmark":
                probe_url = body.get("probe_url")
                result = _run_network_benchmark(
                    str(probe_url) if probe_url is not None else None
                )
                self._send_json(HTTPStatus.OK, {"ok": True, **result})
                return

            if path == "/api/run/mock":
                open_in_sec = float(body.get("open_in_sec", 5.0))
                rate_limit_ms = float(body.get("rate_limit_ms", 350.0))
                open_in_sec = max(2.5, min(30.0, open_in_sec))
                job = MANAGER.start_job(
                    "mock",
                    open_in_sec=open_in_sec,
                    rate_limit_ms=rate_limit_ms,
                )
                self._send_json(HTTPStatus.OK, {"ok": True, "job": job})
                return

            if path == "/api/run/live":
                config = load_config(DEFAULT_CONFIG_PATH)
                if _is_placeholder_config(config):
                    self._send_json(
                        HTTPStatus.BAD_REQUEST,
                        {
                            "ok": False,
                            "error": (
                                "هنوز دستور cURL واقعی کارگزاری وارد نشده است "
                                "(تنظیمات فعلی مقادیر نمونه هستند)."
                            ),
                        },
                    )
                    return
                job = MANAGER.start_job("live")
                self._send_json(HTTPStatus.OK, {"ok": True, "job": job})
                return

            if path == "/api/run/cancel":
                job = MANAGER.cancel_job()
                self._send_json(HTTPStatus.OK, {"ok": True, "job": job})
                return

            if path == "/api/calibrate":
                config = load_config(DEFAULT_CONFIG_PATH)
                log_dir = resolve_log_dir(config)
                files = list_log_files(log_dir)
                if not files:
                    self._send_json(
                        HTTPStatus.NOT_FOUND,
                        {"ok": False, "error": "هیچ فایل لاگی در پوشه logs یافت نشد."},
                    )
                    return

                requested_name = str(body.get("log_file") or "").strip()
                if requested_name:
                    target_path = next((p for p in files if p.name == requested_name), None)
                    if target_path is None:
                        self._send_json(
                            HTTPStatus.NOT_FOUND,
                            {"ok": False, "error": f"فایل لاگ '{requested_name}' پیدا نشد."},
                        )
                        return
                else:
                    target_path = files[0]

                nominal_open = str(body.get("nominal_open_time") or "").strip() or None
                te_raw = body.get("too_early_index")
                acc_raw = body.get("accepted_index")
                te_idx = int(te_raw) if te_raw not in (None, "") else None
                acc_idx = int(acc_raw) if acc_raw not in (None, "") else None

                cal = analyze_log_file(
                    target_path,
                    config=config,
                    too_early_index=te_idx,
                    accepted_index=acc_idx,
                    nominal_open_time=nominal_open,
                )
                self._send_json(
                    HTTPStatus.OK,
                    {"ok": True, "calibration": serialize_calibration(cal)},
                )
                return

            if path == "/api/calibrate/apply":
                target_time = str(body.get("target_time") or "").strip()
                if not target_time:
                    self._send_json(
                        HTTPStatus.BAD_REQUEST,
                        {"ok": False, "error": "ساعت هدف پیشنهادی ارسال نشده است."},
                    )
                    return
                parse_target_time(target_time)
                config = apply_calibrated_target(target_time, DEFAULT_CONFIG_PATH)
                self._send_json(
                    HTTPStatus.OK,
                    {
                        "ok": True,
                        "config": _sanitize_config_for_ui(config),
                        "target_time": target_time,
                    },
                )
                return

            self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "مسیر پیدا نشد."})
        except (ValueError, RuntimeError) as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": str(exc)})
        except Exception as exc:
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": str(exc)})


def _find_available_port(host: str, preferred_port: int) -> int:
    for port in range(preferred_port, preferred_port + 25):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                sock.bind((host, port))
                return port
            except OSError:
                continue
    raise OSError(f"No free TCP port found starting from {preferred_port}")


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8")
            except Exception:
                pass

    parser = argparse.ArgumentParser(description="Precision OMS Scheduler Local Web UI")
    parser.add_argument("--host", default="127.0.0.1", help="Bind host (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8765, help="Preferred port (default: 8765)")
    parser.add_argument(
        "--no-browser",
        action="store_true",
        help="Do not automatically open the web browser",
    )
    args = parser.parse_args()

    load_config(DEFAULT_CONFIG_PATH)
    port = _find_available_port(args.host, args.port)
    url = f"http://{args.host}:{port}"

    httpd = ThreadingHTTPServer((args.host, port), OMSRequestHandler)
    httpd.daemon_threads = True

    print(f"============================================================")
    print(f"  Precision OMS Scheduler - Web Dashboard")
    print(f"  URL: {url}")
    print(f"  برای توقف برنامه این پنجره را ببندید یا Ctrl+C بزنید.")
    print(f"============================================================")

    if not args.no_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()

    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nدر حال بستن سرور...")
    finally:
        MANAGER.cancel_job()
        httpd.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
