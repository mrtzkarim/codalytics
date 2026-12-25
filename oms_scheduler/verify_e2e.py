from __future__ import annotations

import copy
import json
import sys
import tempfile
import time
from pathlib import Path

from rich.console import Console

from calibrator import analyze_log_file, print_calibration_report
from clock_sync import benchmark_host_rtt, format_epoch_hms, sync_ntp_offset
from config_manager import DEFAULT_CONFIG
from curl_parser import import_curl_to_config, parse_curl
from mock_server import MockOMSServer
from scheduler import PersistentHTTPClient, execute_scheduled_burst


def _ensure_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8")
            except Exception:
                pass


def test_curl_parser() -> dict[str, object]:
    bash_curl = (
        "curl 'https://api.example-broker.local/v1/orders' \\\n"
        "  -H 'Accept: application/json' \\\n"
        "  -H 'Authorization: Bearer bash-secret-token-123' \\\n"
        "  -H 'Content-Type: application/json; charset=utf-8' \\\n"
        "  -H 'Content-Length: 999' \\\n"
        "  -H ':authority: api.example-broker.local' \\\n"
        "  -H 'Connection: keep-alive' \\\n"
        "  -b 'sid=bash_cookie_abc; theme=dark' \\\n"
        "  --data-raw '{\"isin\":\"IRO1FOLD0001\",\"price\":12500,\"quantity\":1000,"
        "\"side\":\"buy\",\"note\":\"سفارش خرید فولاد\"}' \\\n"
        "  --compressed"
    )

    cmd_curl = (
        'curl ^"https://api.example-broker.local/v1/orders^" ^\n'
        '  -H ^"Accept: application/json^" ^\n'
        '  -H ^"Authorization: Bearer cmd-secret-token-456^" ^\n'
        '  -H ^"Content-Type: application/json; charset=utf-8^" ^\n'
        '  -H ^"Content-Length: 888^" ^\n'
        '  -H ^":path: /v1/orders^" ^\n'
        '  -H ^"Cookie: sid=cmd_cookie_xyz; lang=fa^" ^\n'
        '  --data-raw ^"^{^\\^"isin^\\^":^\\^"IRO1FOLD0001^\\^",'
        '^\\^"price^\\^":12600,^\\^"quantity^\\^":500,'
        '^\\^"side^\\^":^\\^"buy^\\^",^\\^"note^\\^":^\\^"سفارش خرید مبارکه^\\^"^}^"'
    )

    parsed_bash = parse_curl(bash_curl)
    assert parsed_bash.detected_format == "bash"
    assert parsed_bash.order_url == "https://api.example-broker.local/v1/orders"
    assert parsed_bash.method == "POST"
    assert parsed_bash.headers["Authorization"] == "Bearer bash-secret-token-123"
    assert parsed_bash.headers["Cookie"] == "sid=bash_cookie_abc; theme=dark"
    assert "Content-Length" not in parsed_bash.headers
    assert ":authority" not in parsed_bash.headers
    assert "Connection" not in parsed_bash.headers
    assert isinstance(parsed_bash.payload, dict)
    assert parsed_bash.payload["note"] == "سفارش خرید فولاد"
    assert parsed_bash.payload["price"] == 12500

    parsed_cmd = parse_curl(cmd_curl)
    assert parsed_cmd.detected_format == "cmd"
    assert parsed_cmd.order_url == "https://api.example-broker.local/v1/orders"
    assert parsed_cmd.method == "POST"
    assert parsed_cmd.headers["Authorization"] == "Bearer cmd-secret-token-456"
    assert parsed_cmd.headers["Cookie"] == "sid=cmd_cookie_xyz; lang=fa"
    assert "Content-Length" not in parsed_cmd.headers
    assert ":path" not in parsed_cmd.headers
    assert isinstance(parsed_cmd.payload, dict)
    assert parsed_cmd.payload["note"] == "سفارش خرید مبارکه"
    assert parsed_cmd.payload["price"] == 12600

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_cfg = Path(tmp_dir) / "config.json"
        seed_cfg = copy.deepcopy(DEFAULT_CONFIG)
        seed_cfg["timing"]["target_time"] = "08:44:59.875"
        seed_cfg["burst"]["burst_count"] = 6
        tmp_cfg.write_text(json.dumps(seed_cfg, ensure_ascii=False), encoding="utf-8")

        _, updated = import_curl_to_config(cmd_curl, config_path=tmp_cfg)
        assert updated["timing"]["target_time"] == "08:44:59.875"
        assert updated["burst"]["burst_count"] == 6
        assert updated["request"]["payload"]["note"] == "سفارش خرید مبارکه"

    return {
        "bash_format": parsed_bash.detected_format,
        "bash_persian_note": parsed_bash.payload["note"],
        "bash_headers_count": len(parsed_bash.headers),
        "cmd_format": parsed_cmd.detected_format,
        "cmd_persian_note": parsed_cmd.payload["note"],
        "cmd_headers_count": len(parsed_cmd.headers),
        "preserved_timing_and_burst": True,
    }


def test_e2e_mock_oms(console: Console) -> dict[str, object]:
    config = copy.deepcopy(DEFAULT_CONFIG)
    config["burst"]["burst_count"] = 4
    config["burst"]["min_gap_ms"] = 360.0
    config["burst"]["max_gap_ms"] = 420.0
    config["warmup"]["warmup_lead_sec"] = 2.0

    with MockOMSServer(open_in_sec=5.0, rate_limit_ms=350.0) as mock:
        with PersistentHTTPClient(backend="curl_cffi") as probe_client:
            rtt_bench = benchmark_host_rtt(
                probe_client.raw_session,
                mock.warmup_url,
                method="GET",
                count=5,
            )

        target_epoch = mock.open_epoch - 0.180
        config["request"]["order_url"] = mock.order_url
        config["request"]["method"] = "POST"
        config["request"]["payload"] = {
            "isin": "IRO1FOLD0001",
            "price": 12500,
            "quantity": 1000,
            "side": "buy",
            "note": "سفارش تست خودکار",
        }
        config["warmup"]["warmup_url"] = mock.warmup_url
        config["timing"]["target_time"] = format_epoch_hms(target_epoch)

        report = execute_scheduled_burst(
            config,
            target_epoch=target_epoch,
            ntp_offset_override=0.0,
            skip_ntp_sync=True,
            console=console,
            seed=42,
        )

        assert report.warmup is not None
        assert report.warmup.status_code == 200, f"Warmup failed: {report.warmup}"
        assert len(report.records) == 4

        warmup_conn_id = report.warmup.connection_id
        for rec in report.records:
            assert rec.connection_id == warmup_conn_id, (
                f"Expected reused connection {warmup_conn_id}, got {rec.connection_id}"
            )
            assert rec.connection_reused is True, "Expected persistent connection reuse"
            assert abs(rec.timing_error_ms) < 2.0, (
                f"Timing error exceeded 2.0 ms: {rec.timing_error_ms:.3f} ms"
            )
            assert rec.status_code != 429, f"Hit 350ms rate limit on request #{rec.request_index}"
            if rec.gap_from_prev_ms is not None:
                assert rec.gap_from_prev_ms >= 355.0, (
                    f"Gap too small: {rec.gap_from_prev_ms:.2f} ms"
                )

        assert report.records[0].status_code == 400
        assert "خارج از ساعت" in report.records[0].response_body
        assert report.records[1].status_code == 200
        assert "ثبت شد" in report.records[1].response_body

        assert report.log_path is not None and report.log_path.exists()
        cal = analyze_log_file(
            report.log_path,
            config=config,
            nominal_open_time=format_epoch_hms(mock.open_epoch),
        )
        print_calibration_report(cal, console=console)

        assert cal.status == "transition_found", f"Unexpected calibrator status: {cal.status}"
        assert cal.last_too_early is not None and cal.last_too_early.request_index == 1
        assert cal.first_accepted is not None and cal.first_accepted.request_index == 2
        assert cal.recommended_target_ms is not None

        # Verify httpx HTTP/2 fallback backend works cleanly and reuses connections
        with PersistentHTTPClient(backend="httpx", trust_env=False) as hx_client:
            assert hx_client.active_backend == "httpx"
            hx_resp1 = hx_client.send("GET", mock.warmup_url)
            hx_resp2 = hx_client.send("GET", mock.warmup_url)
            assert hx_resp1.status_code == 200
            assert hx_resp2.status_code == 200
            assert hx_resp2.headers.get("x-connection-reused") == "true"

        return {
            "backend": report.backend,
            "warmup_status": report.warmup.status_code,
            "warmup_rtt_ms": round(report.warmup.rtt_ms or 0.0, 3),
            "warmup_connection_id": warmup_conn_id,
            "all_burst_reused_connection": all(r.connection_reused for r in report.records),
            "max_abs_timing_error_ms": round(
                max(abs(r.timing_error_ms) for r in report.records), 4
            ),
            "timing_errors_ms": [round(r.timing_error_ms, 4) for r in report.records],
            "gaps_ms": [
                round(r.gap_from_prev_ms, 2)
                for r in report.records
                if r.gap_from_prev_ms is not None
            ],
            "rtts_ms": [round(r.rtt_ms, 3) for r in report.records],
            "benchmark_rtt": {
                "cold_ms": round(rtt_bench.cold_rtt_ms or 0.0, 3),
                "min_ms": round(rtt_bench.min_ms, 3),
                "avg_ms": round(rtt_bench.avg_ms, 3),
                "p95_ms": round(rtt_bench.p95_ms, 3),
            },
            "status_codes": [r.status_code for r in report.records],
            "log_file": str(report.log_path),
            "mock_actual_open": format_epoch_hms(mock.open_epoch),
            "calibrator_status": cal.status,
            "calibrator_window_width_ms": round(cal.window_width_ms or 0.0, 2),
            "calibrator_recommended_target_ms": cal.recommended_target_ms,
            "httpx_fallback_ok": True,
        }


def main() -> None:
    _ensure_utf8()
    console = Console()

    console.print("[bold cyan]1/3 Testing curl_parser.py (bash + cmd + Persian UTF-8)...[/bold cyan]")
    parser_metrics = test_curl_parser()
    console.print("[green]curl_parser tests PASSED.[/green]")

    console.print("\n[bold cyan]2/3 Testing multi-server NTP sync (clock_sync.py)...[/bold cyan]")
    ntp_result = sync_ntp_offset(timeout_sec=2.0)
    console.print(
        f"NTP servers succeeded: {ntp_result.successful_count}/{len(ntp_result.samples)} | "
        f"median offset: {ntp_result.median_offset_ms:+.3f} ms"
    )

    console.print("\n[bold cyan]3/3 Running End-to-End Mock OMS Verification...[/bold cyan]")
    e2e_metrics = test_e2e_mock_oms(console)
    console.print("[bold green]ALL END-TO-END TESTS PASSED![/bold green]\n")

    summary = {
        "curl_parser": parser_metrics,
        "ntp_sync": {
            "successful_servers": ntp_result.successful_count,
            "total_servers": len(ntp_result.samples),
            "median_offset_ms": round(ntp_result.median_offset_ms, 3),
        },
        "e2e_mock_oms": e2e_metrics,
    }
    print(json.dumps(summary, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
