# Precision OMS HTTP Scheduler & Clock Calibrator

A modular Python 3.10+ toolkit for millisecond-precision HTTP request scheduling, TLS browser impersonation (`curl_cffi` with `httpx[http2]` fallback), persistent connection pre-warming, controlled sequential jittered bursts, and OMS server clock offset calibration. Designed for both Windows and Linux VPS environments.

## Project Structure

- `main.py` — Interactive CLI unifying all workflows.
- `web_ui.py` — Local Persian RTL Web Dashboard server (`http://127.0.0.1:8765`, zero extra dependencies).
- `execution_worker.py` — Isolated subprocess runner used by the Web UI to preserve sub-2ms timing precision and support instant cancellation.
- `ui/index.html` — Self-contained Persian RTL dashboard frontend.
- `Start_OMS.bat` — One-click Windows launcher that starts the local Web Dashboard and opens it in your browser.
- `config_manager.py` — Centralized UTF-8 configuration loader/saver with safe defaults.
- `config.json` — Local runtime configuration (excluded from git via `.gitignore`).
- `config.example.json` — Safe configuration template with dummy placeholders.
- `curl_parser.py` — Parses Chrome DevTools `Copy as cURL (bash)` and `Copy as cURL (cmd)` commands (multiline, ANSI-C `$'...'`, Windows caret `^` escapes, UTF-8/Persian payloads) and updates `config.json` without overwriting timing/burst settings.
- `clock_sync.py` — Multi-server median NTP synchronization (`pool.ntp.org`, `time.google.com`, `time.cloudflare.com`), persistent HTTP RTT benchmarking (min/avg/p95), Windows `timeBeginPeriod(1)` context manager, and hybrid sleep + `perf_counter()` busy-wait primitives.
- `scheduler.py` — Core execution engine with `curl_cffi` Chrome TLS impersonation (plus `httpx` HTTP/2 fallback), connection pre-warming, strictly sequential jittered burst execution, zero-I/O critical loop, and UTF-8 JSONL logging (`logs/run_YYYYMMDD_HHMMSS.jsonl`).
- `calibrator.py` — Analyzes execution `.jsonl` logs, identifies the `too_early -> accepted` boundary window using `sent + rtt/2`, estimates OMS server clock offset, and computes/applies the optimal `target_time` for the next session.
- `mock_server.py` — Local HTTP/1.1 persistent-connection mock OMS server simulating pre-open rejection, a strict `350ms` rate limiter, and an accepted market window.
- `verify_e2e.py` — Automated end-to-end verification suite.

## Quick Start (Web Dashboard — Recommended)

On Windows, simply double-click **`Start_OMS.bat`** in the project folder.  
It starts the local web server (`http://127.0.0.1:8765`) and automatically opens the Persian RTL dashboard in your browser.

Or start it manually:
```powershell
.\.venv\Scripts\python.exe web_ui.py
```

## Setup (CLI)

### Windows (PowerShell)
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python main.py
```

### Linux VPS
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python main.py
```

## Automated End-to-End Verification

```bash
python verify_e2e.py
```

This starts `mock_server.py` opening 5 seconds in the future with a `350ms` rate-limit rule, runs `scheduler.py` with a 2-second pre-warm and 4-request sequential burst, verifies sub-2ms timing accuracy, connection reuse, rate-limit avoidance, `calibrator.py` boundary calculation, and `curl_parser.py` against both bash and Windows cmd cURL inputs with Persian JSON fields.
