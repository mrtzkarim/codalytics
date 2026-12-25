from __future__ import annotations

import copy
import json
from pathlib import Path
from typing import Any

PROJECT_ROOT = Path(__file__).resolve().parent
DEFAULT_CONFIG_PATH = PROJECT_ROOT / "config.json"
EXAMPLE_CONFIG_PATH = PROJECT_ROOT / "config.example.json"

DEFAULT_CONFIG: dict[str, Any] = {
    "request": {
        "order_url": "https://api.example-broker.local/v1/orders",
        "method": "POST",
        "headers": {
            "Accept": "application/json",
            "Content-Type": "application/json",
            "Authorization": "Bearer YOUR_ACCESS_TOKEN_HERE",
            "Cookie": "session_id=YOUR_SESSION_COOKIE_HERE",
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/131.0.0.0 Safari/537.36"
            ),
        },
        "payload": {
            "isin": "IRO1FOLD0001",
            "price": 12500,
            "quantity": 1000,
            "side": "buy",
        },
    },
    "warmup": {
        "warmup_url": "https://api.example-broker.local/v1/user/balance",
        "warmup_lead_sec": 15.0,
    },
    "timing": {
        "target_time": "08:44:59.950",
        "ntp_servers": [
            "pool.ntp.org",
            "time.google.com",
            "time.cloudflare.com",
        ],
        "ntp_timeout_sec": 2.0,
        "spin_window_ms": 120.0,
        "rtt_probe_count": 5,
    },
    "burst": {
        "burst_count": 4,
        "min_gap_ms": 360.0,
        "max_gap_ms": 420.0,
    },
    "client": {
        "backend": "curl_cffi",
        "impersonate": "chrome",
        "timeout_sec": 10.0,
        "verify_tls": True,
        "trust_env": False,
    },
    "calibration": {
        "too_early_keywords": [
            "خارج از ساعت",
            "outside",
            "pre-open",
            "not open",
            "قبل از شروع",
            "بسته",
        ],
        "rate_limit_keywords": [
            "rate limit",
            "too many",
            "محدودیت",
            "فاصله زمانی",
        ],
        "safety_buffer_ms": 15.0,
    },
    "logging": {
        "log_dir": "logs",
    },
}


def _deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    merged = copy.deepcopy(base)
    for key, value in override.items():
        if key in merged and isinstance(merged[key], dict) and isinstance(value, dict):
            if key in ("headers", "payload"):
                merged[key] = copy.deepcopy(value)
            else:
                merged[key] = _deep_merge(merged[key], value)
        else:
            merged[key] = copy.deepcopy(value)
    return merged


def load_config(path: Path | str = DEFAULT_CONFIG_PATH) -> dict[str, Any]:
    cfg_path = Path(path)
    if not cfg_path.exists():
        if EXAMPLE_CONFIG_PATH.exists():
            raw = json.loads(EXAMPLE_CONFIG_PATH.read_text(encoding="utf-8"))
            merged = _deep_merge(DEFAULT_CONFIG, raw)
        else:
            merged = copy.deepcopy(DEFAULT_CONFIG)
        save_config(merged, cfg_path)
        return merged

    raw = json.loads(cfg_path.read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise ValueError(f"Invalid configuration format in {cfg_path}")
    return _deep_merge(DEFAULT_CONFIG, raw)


def save_config(config: dict[str, Any], path: Path | str = DEFAULT_CONFIG_PATH) -> Path:
    cfg_path = Path(path)
    cfg_path.parent.mkdir(parents=True, exist_ok=True)
    cfg_path.write_text(
        json.dumps(config, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    return cfg_path
