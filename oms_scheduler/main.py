from __future__ import annotations

import copy
import sys
import time
from typing import Any

from rich.console import Console
from rich.panel import Panel
from rich.prompt import Confirm, Prompt
from rich.table import Table

from calibrator import (
    analyze_log_file,
    apply_calibrated_target,
    list_log_files,
    print_calibration_report,
    resolve_log_dir,
)
from clock_sync import (
    benchmark_host_rtt,
    derive_base_url,
    format_epoch_hms,
    sync_ntp_offset,
)
from config_manager import DEFAULT_CONFIG_PATH, load_config, save_config
from curl_parser import import_curl_to_config, set_warmup_url
from mock_server import MockOMSServer
from scheduler import PersistentHTTPClient, execute_scheduled_burst


def _ensure_utf8_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8")
            except Exception:
                pass


def _read_multiline_curl(console: Console) -> str:
    console.print(
        "[cyan]Paste your 'Copy as cURL (bash)' or 'Copy as cURL (cmd)' command below.[/cyan]\n"
        "[dim]Press Enter on an empty line (or type END) when finished.[/dim]"
    )
    lines: list[str] = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip().upper() == "END":
            break
        if not line.strip() and lines:
            break
        if line.strip() or lines:
            lines.append(line)
    return "\n".join(lines).strip()


def _parse_scalar_like(raw_text: str, original: Any) -> Any:
    text = raw_text.strip()
    if isinstance(original, bool):
        return text.lower() in ("true", "1", "yes", "y")
    if isinstance(original, int):
        return int(text)
    if isinstance(original, float):
        return float(text)
    return text


def action_import_curl(console: Console) -> None:
    raw_curl = _read_multiline_curl(console)
    if not raw_curl:
        console.print("[yellow]No cURL input provided.[/yellow]")
        return

    try:
        parsed, config = import_curl_to_config(raw_curl, DEFAULT_CONFIG_PATH)
    except Exception as exc:
        console.print(f"[red]Failed to parse cURL:[/red] {exc}")
        return

    has_auth = any(k.lower() == "authorization" for k in parsed.headers)
    has_cookie = any(k.lower() == "cookie" for k in parsed.headers)

    summary = (
        f"Format Detected : [bold]{parsed.detected_format}[/bold]\n"
        f"Method & URL    : [bold]{parsed.method}[/bold] {parsed.order_url}\n"
        f"Headers Saved   : {len(parsed.headers)} "
        f"(Authorization={'Yes' if has_auth else 'No'}, Cookie={'Yes' if has_cookie else 'No'})\n"
        f"Payload Type    : {type(parsed.payload).__name__}"
    )
    console.print(Panel(summary, title="cURL Imported into config.json", border_style="green"))

    current_warmup = config["warmup"].get("warmup_url", "")
    new_warmup = Prompt.ask(
        "Warmup URL (leave empty to keep current, or '-' to clear)",
        default=current_warmup,
    )
    if new_warmup.strip() == "-":
        set_warmup_url("", DEFAULT_CONFIG_PATH)
        console.print("[green]Warmup URL cleared (HEAD to base domain will be used).[/green]")
    elif new_warmup.strip() != current_warmup:
        set_warmup_url(new_warmup.strip(), DEFAULT_CONFIG_PATH)
        console.print(f"[green]Warmup URL updated to:[/green] {new_warmup.strip()}")


def action_configure_parameters(console: Console) -> None:
    config = load_config(DEFAULT_CONFIG_PATH)

    console.print(Panel("Leave any prompt as default to keep its current value.", title="Settings"))

    warmup_url = Prompt.ask(
        "Warmup URL (use '-' to clear)",
        default=str(config["warmup"].get("warmup_url", "")),
    )
    config["warmup"]["warmup_url"] = "" if warmup_url.strip() == "-" else warmup_url.strip()

    config["warmup"]["warmup_lead_sec"] = float(
        Prompt.ask(
            "Warmup lead seconds before target",
            default=str(config["warmup"].get("warmup_lead_sec", 15.0)),
        )
    )
    config["timing"]["target_time"] = Prompt.ask(
        "Target time (HH:MM:SS.mmm)",
        default=str(config["timing"].get("target_time", "08:44:59.950")),
    ).strip()
    config["burst"]["burst_count"] = int(
        Prompt.ask(
            "Burst request count",
            default=str(config["burst"].get("burst_count", 4)),
        )
    )
    config["burst"]["min_gap_ms"] = float(
        Prompt.ask(
            "Minimum inter-request gap (ms)",
            default=str(config["burst"].get("min_gap_ms", 360.0)),
        )
    )
    config["burst"]["max_gap_ms"] = float(
        Prompt.ask(
            "Maximum inter-request gap (ms)",
            default=str(config["burst"].get("max_gap_ms", 420.0)),
        )
    )
    config["client"]["backend"] = Prompt.ask(
        "HTTP client backend",
        choices=["curl_cffi", "httpx"],
        default=str(config["client"].get("backend", "curl_cffi")),
    )
    config["calibration"]["safety_buffer_ms"] = float(
        Prompt.ask(
            "Calibration safety buffer (ms)",
            default=str(config["calibration"].get("safety_buffer_ms", 15.0)),
        )
    )

    save_config(config, DEFAULT_CONFIG_PATH)
    console.print("[green]Configuration saved to config.json.[/green]")


def action_network_benchmark(console: Console) -> None:
    config = load_config(DEFAULT_CONFIG_PATH)
    timing_cfg = config["timing"]
    client_cfg = config["client"]
    req_cfg = config["request"]
    warmup_cfg = config["warmup"]

    console.print("[cyan]Querying NTP servers...[/cyan]")
    ntp = sync_ntp_offset(
        servers=timing_cfg.get("ntp_servers", []),
        timeout_sec=float(timing_cfg.get("ntp_timeout_sec", 2.0)),
    )

    ntp_table = Table(title="NTP Synchronization")
    ntp_table.add_column("Server")
    ntp_table.add_column("Status")
    ntp_table.add_column("Offset (ms)", justify="right")
    ntp_table.add_column("Delay (ms)", justify="right")
    ntp_table.add_column("Stratum", justify="right")

    for s in ntp.samples:
        if s.success and s.offset_sec is not None and s.delay_sec is not None:
            ntp_table.add_row(
                s.server,
                "[green]OK[/green]",
                f"{s.offset_sec * 1000.0:+.3f}",
                f"{s.delay_sec * 1000.0:.2f}",
                str(s.stratum),
            )
        else:
            ntp_table.add_row(s.server, f"[red]FAIL[/red] ({s.error})", "-", "-", "-")

    console.print(ntp_table)
    console.print(
        f"[bold]Median NTP Offset:[/bold] {ntp.median_offset_ms:+.3f} ms "
        f"({ntp.successful_count}/{len(ntp.samples)} servers succeeded)\n"
    )

    warmup_url = str(warmup_cfg.get("warmup_url", "")).strip()
    order_url = str(req_cfg.get("order_url", "")).strip()
    default_probe_url = warmup_url or derive_base_url(order_url)
    default_method = "GET" if warmup_url else "HEAD"
    probe_url = Prompt.ask("Host URL for persistent HTTP RTT benchmark", default=default_probe_url)
    probe_count = int(timing_cfg.get("rtt_probe_count", 5))

    headers = {
        k: v
        for k, v in req_cfg.get("headers", {}).items()
        if k.lower() not in ("content-type", "content-length")
    }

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
                probe_url,
                method=default_method,
                headers=headers,
                count=probe_count,
                timeout_sec=float(client_cfg.get("timeout_sec", 10.0)),
            )

        rtt_table = Table(title=f"Persistent HTTP RTT Benchmark ({client.active_backend})")
        rtt_table.add_column("Metric")
        rtt_table.add_column("Value", justify="right")
        rtt_table.add_row("Target URL", rtt.url)
        rtt_table.add_row("Cold Request RTT", f"{rtt.cold_rtt_ms:.2f} ms" if rtt.cold_rtt_ms else "-")
        rtt_table.add_row("Warm Min RTT", f"{rtt.min_ms:.2f} ms")
        rtt_table.add_row("Warm Avg RTT", f"{rtt.avg_ms:.2f} ms")
        rtt_table.add_row("Warm P95 RTT", f"{rtt.p95_ms:.2f} ms")
        rtt_table.add_row("Est. One-Way (avg/2)", f"{rtt.avg_ms / 2.0:.2f} ms")
        rtt_table.add_row("HTTP Status Codes", ", ".join(str(c) for c in rtt.status_codes))
        console.print(rtt_table)
    except Exception as exc:
        console.print(f"[red]RTT benchmark failed:[/red] {exc}")


def action_dry_run_mock(console: Console) -> None:
    config = copy.deepcopy(load_config(DEFAULT_CONFIG_PATH))
    open_in_sec = 5.0
    rate_limit_ms = 350.0

    with MockOMSServer(open_in_sec=open_in_sec, rate_limit_ms=rate_limit_ms) as mock:
        target_epoch = mock.open_epoch - 0.180
        config["request"]["order_url"] = mock.order_url
        config["request"]["method"] = "POST"
        config["warmup"]["warmup_url"] = mock.warmup_url
        config["warmup"]["warmup_lead_sec"] = 2.0
        config["timing"]["target_time"] = format_epoch_hms(target_epoch)

        console.print(
            Panel(
                f"Mock OMS URL   : {mock.order_url}\n"
                f"Mock Open Time : {format_epoch_hms(mock.open_epoch)} (+{open_in_sec:.1f}s)\n"
                f"Burst Start    : {format_epoch_hms(target_epoch)} (180ms pre-open to test boundary)\n"
                f"Rate Limit     : {rate_limit_ms:.0f} ms",
                title="Safe Local Mock OMS Dry-Run",
                border_style="cyan",
            )
        )

        report = execute_scheduled_burst(
            config,
            target_epoch=target_epoch,
            ntp_offset_override=0.0,
            skip_ntp_sync=True,
            console=console,
        )

    if report.log_path is not None:
        cal = analyze_log_file(
            report.log_path,
            config=config,
            nominal_open_time=format_epoch_hms(mock.open_epoch),
        )
        print_calibration_report(cal, console=console)


def _confirm_and_override_order(config: dict[str, Any], console: Console) -> dict[str, Any] | None:
    active = copy.deepcopy(config)
    payload = active["request"].get("payload")
    is_dict_payload = isinstance(payload, dict)

    def _render_preview() -> None:
        table = Table(title="Armed Order Parameters")
        table.add_column("Field", style="cyan")
        table.add_column("Value")
        table.add_row("Order URL", str(active["request"]["order_url"]))
        table.add_row("Warmup URL", str(active["warmup"].get("warmup_url") or "(HEAD base domain)"))
        table.add_row("Target Time", str(active["timing"]["target_time"]))
        table.add_row(
            "Burst",
            f"{active['burst']['burst_count']} reqs | "
            f"{active['burst']['min_gap_ms']:.0f}-{active['burst']['max_gap_ms']:.0f} ms gap",
        )
        if is_dict_payload:
            for field_name in ("isin", "price", "quantity", "side"):
                if field_name in payload:
                    table.add_row(field_name, str(payload[field_name]))
        console.print(table)

    _render_preview()

    if Confirm.ask("Edit order fields (isin/price/quantity/side/target_time) before arming?", default=False):
        if is_dict_payload:
            for field_name in ("isin", "price", "quantity", "side"):
                if field_name in payload:
                    current_val = payload[field_name]
                    new_val = Prompt.ask(f"{field_name}", default=str(current_val))
                    payload[field_name] = _parse_scalar_like(new_val, current_val)
        active["timing"]["target_time"] = Prompt.ask(
            "target_time (HH:MM:SS.mmm)",
            default=str(active["timing"]["target_time"]),
        ).strip()
        if Confirm.ask("Save these updated values to config.json?", default=True):
            save_config(active, DEFAULT_CONFIG_PATH)
        _render_preview()

    if not Confirm.ask("[bold yellow]Confirm ARM & EXECUTE live scheduled order?[/bold yellow]", default=False):
        console.print("[dim]Aborted by user.[/dim]")
        return None
    return active


def action_live_execute(console: Console) -> None:
    config = load_config(DEFAULT_CONFIG_PATH)
    armed_config = _confirm_and_override_order(config, console)
    if armed_config is None:
        return

    try:
        execute_scheduled_burst(armed_config, console=console)
    except KeyboardInterrupt:
        console.print("\n[yellow]Scheduled execution cancelled by user.[/yellow]")
    except Exception as exc:
        console.print(f"[red]Execution error:[/red] {exc}")


def action_calibrate_logs(console: Console) -> None:
    config = load_config(DEFAULT_CONFIG_PATH)
    log_dir = resolve_log_dir(config)
    log_files = list_log_files(log_dir)

    if not log_files:
        console.print(f"[yellow]No .jsonl logs found in {log_dir}.[/yellow]")
        return

    table = Table(title="Available Execution Logs")
    table.add_column("#", justify="right", style="cyan")
    table.add_column("File")
    table.add_column("Size (B)", justify="right")
    for i, path in enumerate(log_files[:10], start=1):
        table.add_row(str(i), path.name, str(path.stat().st_size))
    console.print(table)

    choice = Prompt.ask("Select log number (Enter for latest)", default="1")
    try:
        selected_path = log_files[int(choice) - 1]
    except (ValueError, IndexError):
        console.print("[red]Invalid selection.[/red]")
        return

    nominal_open = Prompt.ask(
        "Nominal market open time (HH:MM:SS.mmm, optional - Enter to auto-round)",
        default="",
    ).strip() or None

    result = analyze_log_file(
        selected_path,
        config=config,
        nominal_open_time=nominal_open,
    )
    print_calibration_report(result, console=console)

    if Confirm.ask("Override transition request indices manually?", default=False):
        te_raw = Prompt.ask("Last 'too_early' request # (blank if none)", default="").strip()
        acc_raw = Prompt.ask("First 'accepted' request # (blank if none)", default="").strip()
        result = analyze_log_file(
            selected_path,
            config=config,
            too_early_index=int(te_raw) if te_raw else None,
            accepted_index=int(acc_raw) if acc_raw else None,
            nominal_open_time=nominal_open,
        )
        print_calibration_report(result, console=console)

    if result.recommended_target_ms is not None:
        if Confirm.ask(
            f"Apply recommended target_time ({result.recommended_target_ms}) to config.json?",
            default=True,
        ):
            apply_calibrated_target(result.recommended_target_ms, DEFAULT_CONFIG_PATH)
            console.print(
                f"[bold green]Updated config.json target_time -> "
                f"{result.recommended_target_ms}[/bold green]"
            )


def main() -> None:
    _ensure_utf8_stdio()
    console = Console()
    load_config(DEFAULT_CONFIG_PATH)

    while True:
        cfg = load_config(DEFAULT_CONFIG_PATH)
        header = (
            f"Target: [bold]{cfg['timing']['target_time']}[/bold] | "
            f"Burst: {cfg['burst']['burst_count']}x "
            f"({cfg['burst']['min_gap_ms']:.0f}-{cfg['burst']['max_gap_ms']:.0f}ms) | "
            f"Client: {cfg['client']['backend']}"
        )
        menu_text = (
            "1. Import Order Request from DevTools (Copy as cURL)\n"
            "2. Configure Warmup URL, Target Time & Burst Parameters\n"
            "3. Network Benchmark (NTP Offset + Broker Host RTT)\n"
            "4. Run Safe Dry-Run Against Local Mock OMS\n"
            "5. Arm & Execute Live Scheduled Order\n"
            "6. Analyze Logs & Calibrate OMS Offset\n"
            "7. Exit"
        )
        console.print(Panel(menu_text, title="Precision OMS HTTP Scheduler", subtitle=header))

        choice = Prompt.ask("Select an option", choices=["1", "2", "3", "4", "5", "6", "7"])
        if choice == "1":
            action_import_curl(console)
        elif choice == "2":
            action_configure_parameters(console)
        elif choice == "3":
            action_network_benchmark(console)
        elif choice == "4":
            action_dry_run_mock(console)
        elif choice == "5":
            action_live_execute(console)
        elif choice == "6":
            action_calibrate_logs(console)
        elif choice == "7":
            console.print("[dim]Goodbye.[/dim]")
            break


if __name__ == "__main__":
    main()
