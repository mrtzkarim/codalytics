from __future__ import annotations

import json
import statistics
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from clock_sync import format_epoch_hms, format_epoch_iso
from config_manager import DEFAULT_CONFIG_PATH, PROJECT_ROOT, load_config, save_config


@dataclass(slots=True)
class ClassifiedLogEntry:
    request_index: int
    scheduled_ntp_epoch: float
    actual_sent_ntp_epoch: float
    estimated_arrival_ntp_epoch: float
    timing_error_ms: float
    rtt_ms: float
    status_code: int
    response_body: str
    classification: str


@dataclass(slots=True)
class CalibrationResult:
    log_path: Path
    entries: list[ClassifiedLogEntry]
    status: str
    last_too_early: ClassifiedLogEntry | None
    first_accepted: ClassifiedLogEntry | None
    window_start_epoch: float | None
    window_end_epoch: float | None
    window_width_ms: float | None
    estimated_open_epoch: float | None
    nominal_open_epoch: float | None
    oms_clock_offset_ms: float | None
    avg_rtt_ms: float
    safety_buffer_ms: float
    recommended_target_epoch: float | None
    recommended_target_ms: str | None
    notes: str


def resolve_log_dir(config: dict[str, Any]) -> Path:
    log_dir = Path(str(config.get("logging", {}).get("log_dir", "logs")))
    if not log_dir.is_absolute():
        log_dir = PROJECT_ROOT / log_dir
    return log_dir


def list_log_files(log_dir: Path) -> list[Path]:
    if not log_dir.exists():
        return []
    return sorted(
        log_dir.glob("*.jsonl"),
        key=lambda p: (p.stat().st_mtime, p.name),
        reverse=True,
    )


def _extract_epoch(row: dict[str, Any], epoch_key: str, time_key: str) -> float:
    if epoch_key in row and row[epoch_key] is not None:
        return float(row[epoch_key])
    ts_str = str(row.get(time_key, "")).strip()
    if ts_str:
        return datetime.fromisoformat(ts_str).timestamp()
    raise ValueError(f"Missing timestamp fields '{epoch_key}' / '{time_key}' in log record.")


def load_log_records(log_path: Path | str) -> list[dict[str, Any]]:
    path = Path(log_path)
    records: list[dict[str, Any]] = []
    for line in path.read_text(encoding="utf-8").splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        records.append(json.loads(stripped))
    return records


def _classify_response(
    status_code: int,
    response_body: str,
    too_early_keywords: list[str],
    rate_limit_keywords: list[str],
) -> str:
    body_lower = response_body.lower()

    if status_code == 429 or any(kw.lower() in body_lower for kw in rate_limit_keywords if kw):
        return "rate_limited"

    if any(kw.lower() in body_lower for kw in too_early_keywords if kw):
        return "too_early"

    if 200 <= status_code < 300:
        return "accepted"

    return "other"


def _parse_nominal_open_on_same_day(
    nominal_open_time: str | None,
    reference_epoch: float,
) -> float:
    if not nominal_open_time:
        return float(round(reference_epoch))

    ref_dt = datetime.fromtimestamp(reference_epoch)
    for fmt in ("%H:%M:%S.%f", "%H:%M:%S"):
        try:
            parsed = datetime.strptime(nominal_open_time.strip(), fmt)
            return ref_dt.replace(
                hour=parsed.hour,
                minute=parsed.minute,
                second=parsed.second,
                microsecond=parsed.microsecond,
            ).timestamp()
        except ValueError:
            continue
    return float(round(reference_epoch))


def analyze_log_file(
    log_path: Path | str,
    config: dict[str, Any] | None = None,
    *,
    too_early_index: int | None = None,
    accepted_index: int | None = None,
    nominal_open_time: str | None = None,
    safety_buffer_ms: float | None = None,
) -> CalibrationResult:
    cfg = config or load_config()
    cal_cfg = cfg.get("calibration", {})
    too_early_kw = list(cal_cfg.get("too_early_keywords", []))
    rate_limit_kw = list(cal_cfg.get("rate_limit_keywords", []))
    buffer_ms = (
        float(safety_buffer_ms)
        if safety_buffer_ms is not None
        else float(cal_cfg.get("safety_buffer_ms", 15.0))
    )

    path = Path(log_path)
    raw_rows = load_log_records(path)
    if not raw_rows:
        raise ValueError(f"Log file {path} contains no records.")

    entries: list[ClassifiedLogEntry] = []
    for pos, row in enumerate(raw_rows, start=1):
        req_idx = int(row.get("request_index", pos))
        sched_epoch = _extract_epoch(row, "scheduled_ntp_epoch", "scheduled_ntp_time")
        sent_epoch = _extract_epoch(row, "actual_sent_ntp_epoch", "actual_sent_ntp_time")
        rtt_ms = float(row.get("rtt_ms", 0.0))
        est_arrival = (
            float(row["estimated_arrival_ntp_epoch"])
            if row.get("estimated_arrival_ntp_epoch") is not None
            else sent_epoch + (rtt_ms / 2000.0)
        )
        status_code = int(row.get("status_code", 0))
        body = str(row.get("response_body", ""))
        classification = _classify_response(status_code, body, too_early_kw, rate_limit_kw)

        entries.append(
            ClassifiedLogEntry(
                request_index=req_idx,
                scheduled_ntp_epoch=sched_epoch,
                actual_sent_ntp_epoch=sent_epoch,
                estimated_arrival_ntp_epoch=est_arrival,
                timing_error_ms=float(row.get("timing_error_ms", 0.0)),
                rtt_ms=rtt_ms,
                status_code=status_code,
                response_body=body,
                classification=classification,
            )
        )

    valid_rtts = [e.rtt_ms for e in entries if e.rtt_ms > 0.0 and e.status_code > 0]
    avg_rtt_ms = statistics.fmean(valid_rtts) if valid_rtts else 0.0
    one_way_sec = avg_rtt_ms / 2000.0
    buffer_sec = buffer_ms / 1000.0

    by_index = {e.request_index: e for e in entries}

    last_too_early: ClassifiedLogEntry | None = None
    first_accepted: ClassifiedLogEntry | None = None

    if too_early_index is not None:
        last_too_early = by_index.get(too_early_index)
    if accepted_index is not None:
        first_accepted = by_index.get(accepted_index)

    if too_early_index is None and accepted_index is None:
        first_accepted = next((e for e in entries if e.classification == "accepted"), None)
        if first_accepted is not None:
            earlier_rejects = [
                e
                for e in entries
                if e.classification == "too_early"
                and e.request_index < first_accepted.request_index
            ]
            if earlier_rejects:
                last_too_early = earlier_rejects[-1]
        else:
            all_too_early = [e for e in entries if e.classification == "too_early"]
            if all_too_early:
                last_too_early = all_too_early[-1]

    if last_too_early is not None and first_accepted is not None:
        win_start = last_too_early.estimated_arrival_ntp_epoch
        win_end = first_accepted.estimated_arrival_ntp_epoch
        width_ms = (win_end - win_start) * 1000.0
        est_open = (win_start + win_end) / 2.0
        nominal_epoch = _parse_nominal_open_on_same_day(nominal_open_time, est_open)
        oms_offset_ms = (nominal_epoch - est_open) * 1000.0
        rec_target_epoch = est_open - one_way_sec + buffer_sec
        return CalibrationResult(
            log_path=path,
            entries=entries,
            status="transition_found",
            last_too_early=last_too_early,
            first_accepted=first_accepted,
            window_start_epoch=win_start,
            window_end_epoch=win_end,
            window_width_ms=width_ms,
            estimated_open_epoch=est_open,
            nominal_open_epoch=nominal_epoch,
            oms_clock_offset_ms=oms_offset_ms,
            avg_rtt_ms=avg_rtt_ms,
            safety_buffer_ms=buffer_ms,
            recommended_target_epoch=rec_target_epoch,
            recommended_target_ms=format_epoch_hms(rec_target_epoch),
            notes=(
                f"Transition detected between request #{last_too_early.request_index} (too_early) "
                f"and #{first_accepted.request_index} (accepted). "
                f"Boundary window width is {width_ms:.1f} ms."
            ),
        )

    if first_accepted is not None and last_too_early is None:
        est_open = first_accepted.estimated_arrival_ntp_epoch - 0.150
        nominal_epoch = _parse_nominal_open_on_same_day(nominal_open_time, est_open)
        oms_offset_ms = (nominal_epoch - est_open) * 1000.0
        rec_target_epoch = est_open - one_way_sec + buffer_sec
        return CalibrationResult(
            log_path=path,
            entries=entries,
            status="all_accepted",
            last_too_early=None,
            first_accepted=first_accepted,
            window_start_epoch=None,
            window_end_epoch=first_accepted.estimated_arrival_ntp_epoch,
            window_width_ms=None,
            estimated_open_epoch=est_open,
            nominal_open_epoch=nominal_epoch,
            oms_clock_offset_ms=oms_offset_ms,
            avg_rtt_ms=avg_rtt_ms,
            safety_buffer_ms=buffer_ms,
            recommended_target_epoch=rec_target_epoch,
            recommended_target_ms=format_epoch_hms(rec_target_epoch),
            notes=(
                "All valid requests were already accepted (no pre-open boundary observed). "
                "Recommended shifting target earlier by ~150 ms to find the exact open edge."
            ),
        )

    if last_too_early is not None and first_accepted is None:
        est_open = last_too_early.estimated_arrival_ntp_epoch + 0.150
        nominal_epoch = _parse_nominal_open_on_same_day(nominal_open_time, est_open)
        oms_offset_ms = (nominal_epoch - est_open) * 1000.0
        rec_target_epoch = est_open - one_way_sec + buffer_sec
        return CalibrationResult(
            log_path=path,
            entries=entries,
            status="all_too_early",
            last_too_early=last_too_early,
            first_accepted=None,
            window_start_epoch=last_too_early.estimated_arrival_ntp_epoch,
            window_end_epoch=None,
            window_width_ms=None,
            estimated_open_epoch=est_open,
            nominal_open_epoch=nominal_epoch,
            oms_clock_offset_ms=oms_offset_ms,
            avg_rtt_ms=avg_rtt_ms,
            safety_buffer_ms=buffer_ms,
            recommended_target_epoch=rec_target_epoch,
            recommended_target_ms=format_epoch_hms(rec_target_epoch),
            notes=(
                "Every request was rejected as too early (no accepted request observed). "
                "Recommended shifting target later by ~150 ms after the last pre-open arrival."
            ),
        )

    return CalibrationResult(
        log_path=path,
        entries=entries,
        status="inconclusive",
        last_too_early=None,
        first_accepted=None,
        window_start_epoch=None,
        window_end_epoch=None,
        window_width_ms=None,
        estimated_open_epoch=None,
        nominal_open_epoch=None,
        oms_clock_offset_ms=None,
        avg_rtt_ms=avg_rtt_ms,
        safety_buffer_ms=buffer_ms,
        recommended_target_epoch=None,
        recommended_target_ms=None,
        notes=(
            "Could not automatically classify a pre-open or accepted transition. "
            "Use manual request index selection or update calibration keywords in config.json."
        ),
    )


def apply_calibrated_target(
    recommended_target_ms: str,
    config_path: Path | str = DEFAULT_CONFIG_PATH,
) -> dict[str, Any]:
    config = load_config(config_path)
    config["timing"]["target_time"] = recommended_target_ms.strip()
    save_config(config, config_path)
    return config


def print_calibration_report(result: CalibrationResult, console: Console | None = None) -> None:
    out = console or Console()

    table = Table(title=f"Log Inspection: {result.log_path.name}")
    table.add_column("#", justify="right", style="cyan")
    table.add_column("Sent (NTP)")
    table.add_column("RTT (ms)", justify="right")
    table.add_column("Est. Arrival (NTP)")
    table.add_column("HTTP", justify="center")
    table.add_column("Class", justify="center")
    table.add_column("Body", max_width=48)

    class_colors = {
        "too_early": "yellow",
        "accepted": "green",
        "rate_limited": "red",
        "other": "magenta",
    }

    for entry in result.entries:
        color = class_colors.get(entry.classification, "white")
        preview = entry.response_body.replace("\n", " ").strip()
        if len(preview) > 48:
            preview = preview[:45] + "..."
        table.add_row(
            str(entry.request_index),
            format_epoch_hms(entry.actual_sent_ntp_epoch),
            f"{entry.rtt_ms:.2f}",
            format_epoch_hms(entry.estimated_arrival_ntp_epoch),
            str(entry.status_code),
            f"[{color}]{entry.classification}[/{color}]",
            preview,
        )

    out.print(table)

    summary_lines = [
        f"Status: [bold]{result.status}[/bold]",
        f"Average RTT: {result.avg_rtt_ms:.2f} ms (one-way ≈ {result.avg_rtt_ms / 2.0:.2f} ms)",
        f"Safety Buffer: {result.safety_buffer_ms:.1f} ms",
    ]
    if result.window_start_epoch is not None and result.window_end_epoch is not None:
        summary_lines.append(
            f"Server Open Boundary Window: [{format_epoch_hms(result.window_start_epoch)}, "
            f"{format_epoch_hms(result.window_end_epoch)}] "
            f"(width={result.window_width_ms:.1f} ms)"
        )
    if result.estimated_open_epoch is not None:
        summary_lines.append(
            f"Estimated OMS Open (NTP): {format_epoch_iso(result.estimated_open_epoch)}"
        )
    if result.oms_clock_offset_ms is not None and result.nominal_open_epoch is not None:
        direction = "ahead of" if result.oms_clock_offset_ms >= 0 else "behind"
        summary_lines.append(
            f"OMS Clock Offset vs {format_epoch_hms(result.nominal_open_epoch)}: "
            f"{result.oms_clock_offset_ms:+.1f} ms "
            f"(OMS is {abs(result.oms_clock_offset_ms):.1f} ms {direction} NTP)"
        )
    if result.recommended_target_ms is not None:
        summary_lines.append(
            f"[bold green]Recommended target_time: {result.recommended_target_ms}[/bold green]"
        )
    summary_lines.append(f"Notes: {result.notes}")

    out.print(Panel("\n".join(summary_lines), title="OMS Calibration Result", border_style="cyan"))
