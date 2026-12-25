from __future__ import annotations

import base64
import json
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from config_manager import DEFAULT_CONFIG_PATH, load_config, save_config

FILTERED_HEADERS: frozenset[str] = frozenset(
    {
        "content-length",
        "host",
        "connection",
        "keep-alive",
        "proxy-connection",
        "proxy-authenticate",
        "proxy-authorization",
        "te",
        "trailer",
        "trailers",
        "transfer-encoding",
        "upgrade",
    }
)

VALUE_OPTIONS_TO_IGNORE: frozenset[str] = frozenset(
    {
        "-o",
        "--output",
        "-m",
        "--max-time",
        "--connect-timeout",
        "--resolve",
        "--proxy",
        "-x",
        "--cacert",
        "--cert",
        "--key",
        "-w",
        "--write-out",
        "--interface",
        "--ciphers",
    }
)


@dataclass(slots=True)
class ParsedCurlRequest:
    order_url: str
    method: str
    headers: dict[str, str]
    payload: dict[str, Any] | list[Any] | str | None
    raw_data: str | None = None
    detected_format: str = "bash"


def _is_cmd_format(raw_curl: str) -> bool:
    if '^"' in raw_curl or "^{" in raw_curl or "^\\" in raw_curl:
        return True
    return bool(re.search(r"\^[ \t]*\r?\n", raw_curl))


def _unescape_cmd_layer(raw_curl: str) -> str:
    text = raw_curl.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"\^\n\n", "\n", text)
    text = re.sub(r"[ \t]*\^[ \t]*\n[ \t]*", " ", text)

    out: list[str] = []
    in_plain_quotes = False
    i = 0
    length = len(text)

    while i < length:
        ch = text[i]
        if ch == "^" and not in_plain_quotes:
            if i + 1 < length:
                nxt = text[i + 1]
                if nxt == "\n":
                    i += 2
                    continue
                out.append(nxt)
                i += 2
                continue
            i += 1
            continue

        if ch == '"':
            in_plain_quotes = not in_plain_quotes
        out.append(ch)
        i += 1

    return "".join(out)


def _tokenize_windows_argv(command_line: str) -> list[str]:
    tokens: list[str] = []
    buf: list[str] = []
    in_quotes = False
    has_token = False
    i = 0
    length = len(command_line)

    while i < length:
        ch = command_line[i]

        if ch == "\\":
            bs_count = 0
            while i < length and command_line[i] == "\\":
                bs_count += 1
                i += 1
            if i < length and command_line[i] == '"':
                buf.append("\\" * (bs_count // 2))
                if bs_count % 2 == 1:
                    buf.append('"')
                else:
                    in_quotes = not in_quotes
                has_token = True
                i += 1
            else:
                buf.append("\\" * bs_count)
                has_token = True
            continue

        if ch == '"':
            if in_quotes and i + 1 < length and command_line[i + 1] == '"':
                buf.append('"')
                i += 2
            else:
                in_quotes = not in_quotes
                i += 1
            has_token = True
            continue

        if ch.isspace() and not in_quotes:
            if has_token:
                tokens.append("".join(buf))
                buf.clear()
                has_token = False
            i += 1
            continue

        buf.append(ch)
        has_token = True
        i += 1

    if has_token:
        tokens.append("".join(buf))

    return tokens


def _decode_ansi_c_escape(text: str, start: int) -> tuple[str, int]:
    ch = text[start]
    simple = {
        "a": "\a",
        "b": "\b",
        "e": "\x1b",
        "E": "\x1b",
        "f": "\f",
        "n": "\n",
        "r": "\r",
        "t": "\t",
        "v": "\v",
        "\\": "\\",
        "'": "'",
        '"': '"',
        "?": "?",
    }
    if ch in simple:
        return simple[ch], start + 1

    if ch == "x":
        hex_part = text[start + 1 : start + 3]
        if len(hex_part) == 2 and all(c in "0123456789abcdefABCDEF" for c in hex_part):
            return chr(int(hex_part, 16)), start + 3

    if ch == "u":
        hex_part = text[start + 1 : start + 5]
        if len(hex_part) == 4 and all(c in "0123456789abcdefABCDEF" for c in hex_part):
            return chr(int(hex_part, 16)), start + 5

    if ch == "U":
        hex_part = text[start + 1 : start + 9]
        if len(hex_part) == 8 and all(c in "0123456789abcdefABCDEF" for c in hex_part):
            return chr(int(hex_part, 16)), start + 9

    return "\\" + ch, start + 1


def _tokenize_bash(raw_curl: str) -> list[str]:
    text = raw_curl.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"\\[ \t]*\n", "", text)

    tokens: list[str] = []
    buf: list[str] = []
    has_token = False
    i = 0
    length = len(text)

    while i < length:
        ch = text[i]

        if ch.isspace():
            if has_token:
                tokens.append("".join(buf))
                buf.clear()
                has_token = False
            i += 1
            continue

        if ch == "$" and i + 1 < length and text[i + 1] == "'":
            has_token = True
            i += 2
            while i < length and text[i] != "'":
                if text[i] == "\\" and i + 1 < length:
                    decoded, i = _decode_ansi_c_escape(text, i + 1)
                    buf.append(decoded)
                else:
                    buf.append(text[i])
                    i += 1
            if i < length and text[i] == "'":
                i += 1
            continue

        if ch == "'":
            has_token = True
            i += 1
            while i < length and text[i] != "'":
                buf.append(text[i])
                i += 1
            if i < length and text[i] == "'":
                i += 1
            continue

        if ch == '"':
            has_token = True
            i += 1
            while i < length and text[i] != '"':
                if text[i] == "\\" and i + 1 < length and text[i + 1] in ('"', "\\", "$", "`", "\n"):
                    if text[i + 1] != "\n":
                        buf.append(text[i + 1])
                    i += 2
                else:
                    buf.append(text[i])
                    i += 1
            if i < length and text[i] == '"':
                i += 1
            continue

        if ch == "\\" and i + 1 < length:
            has_token = True
            buf.append(text[i + 1])
            i += 2
            continue

        has_token = True
        buf.append(ch)
        i += 1

    if has_token:
        tokens.append("".join(buf))

    return tokens


def _set_header_ci(headers: dict[str, str], name: str, value: str) -> None:
    lower = name.lower()
    existing_key = next((k for k in headers if k.lower() == lower), None)
    if existing_key is not None:
        del headers[existing_key]
    headers[name] = value


def _get_header_ci(headers: dict[str, str], name: str) -> str | None:
    lower = name.lower()
    for k, v in headers.items():
        if k.lower() == lower:
            return v
    return None


def _should_filter_header(name: str) -> bool:
    stripped = name.strip()
    if not stripped or stripped.startswith(":"):
        return True
    return stripped.lower() in FILTERED_HEADERS


def parse_curl(raw_curl: str) -> ParsedCurlRequest:
    cleaned = raw_curl.strip()
    if not cleaned:
        raise ValueError("Empty cURL input.")

    is_cmd = _is_cmd_format(cleaned)
    if is_cmd:
        tokens = _tokenize_windows_argv(_unescape_cmd_layer(cleaned))
        detected_format = "cmd"
    else:
        tokens = _tokenize_bash(cleaned)
        detected_format = "bash"

    if not tokens:
        raise ValueError("Could not tokenize cURL command.")

    idx = 0
    if tokens[0].lower() in ("curl", "curl.exe"):
        idx = 1

    url: str | None = None
    explicit_method: str | None = None
    headers: dict[str, str] = {}
    cookies: list[str] = []
    data_chunks: list[str] = []

    def _split_opt(tok: str) -> tuple[str, str | None]:
        if tok.startswith("--") and "=" in tok:
            opt, val = tok.split("=", 1)
            return opt, val
        return tok, None

    while idx < len(tokens):
        raw_tok = tokens[idx]
        opt, inline_val = _split_opt(raw_tok)

        def consume_value() -> str:
            nonlocal idx
            if inline_val is not None:
                return inline_val
            if idx + 1 >= len(tokens):
                raise ValueError(f"Missing value for option {opt}")
            idx += 1
            return tokens[idx]

        if opt in ("-X", "--request"):
            explicit_method = consume_value().strip().upper()
        elif opt in ("-H", "--header"):
            header_line = consume_value()
            if ":" in header_line:
                name, val = header_line.split(":", 1)
                name = name.strip()
                val = val.strip()
                if not _should_filter_header(name):
                    if name.lower() == "cookie":
                        if val:
                            cookies.append(val)
                    else:
                        _set_header_ci(headers, name, val)
        elif opt in ("-b", "--cookie"):
            cookie_val = consume_value().strip()
            if cookie_val:
                cookies.append(cookie_val)
        elif opt in ("-A", "--user-agent"):
            _set_header_ci(headers, "User-Agent", consume_value().strip())
        elif opt in ("-e", "--referer"):
            _set_header_ci(headers, "Referer", consume_value().strip())
        elif opt in ("-u", "--user"):
            creds = consume_value()
            encoded = base64.b64encode(creds.encode("utf-8")).decode("ascii")
            _set_header_ci(headers, "Authorization", f"Basic {encoded}")
        elif opt in (
            "-d",
            "--data",
            "--data-raw",
            "--data-binary",
            "--data-ascii",
            "--data-urlencode",
        ):
            data_chunks.append(consume_value())
        elif opt == "--json":
            data_chunks.append(consume_value())
            if _get_header_ci(headers, "Content-Type") is None:
                _set_header_ci(headers, "Content-Type", "application/json")
            if _get_header_ci(headers, "Accept") is None:
                _set_header_ci(headers, "Accept", "application/json")
        elif opt == "--url":
            url = consume_value().strip()
        elif opt in VALUE_OPTIONS_TO_IGNORE:
            consume_value()
        elif opt.startswith("-"):
            pass
        else:
            if url is None and (raw_tok.startswith("http://") or raw_tok.startswith("https://")):
                url = raw_tok.strip()
            elif url is None:
                url = raw_tok.strip()

        idx += 1

    if not url:
        raise ValueError("Could not find target URL in cURL command.")

    if cookies:
        combined_cookie = "; ".join(c.strip().rstrip(";") for c in cookies if c.strip())
        _set_header_ci(headers, "Cookie", combined_cookie)

    raw_data: str | None = "&".join(data_chunks) if data_chunks else None
    method = explicit_method or ("POST" if raw_data is not None else "GET")

    payload: dict[str, Any] | list[Any] | str | None = None
    if raw_data is not None:
        stripped_data = raw_data.strip()
        if stripped_data:
            try:
                payload = json.loads(stripped_data)
            except json.JSONDecodeError:
                payload = raw_data

    return ParsedCurlRequest(
        order_url=url,
        method=method,
        headers=headers,
        payload=payload,
        raw_data=raw_data,
        detected_format=detected_format,
    )


def import_curl_to_config(
    raw_curl: str,
    config_path: Path | str = DEFAULT_CONFIG_PATH,
    warmup_url: str | None = None,
) -> tuple[ParsedCurlRequest, dict[str, Any]]:
    parsed = parse_curl(raw_curl)
    config = load_config(config_path)

    config["request"]["order_url"] = parsed.order_url
    config["request"]["method"] = parsed.method
    config["request"]["headers"] = parsed.headers
    config["request"]["payload"] = parsed.payload if parsed.payload is not None else {}

    if warmup_url is not None:
        config["warmup"]["warmup_url"] = warmup_url.strip()

    save_config(config, config_path)
    return parsed, config


def set_warmup_url(
    warmup_url: str,
    config_path: Path | str = DEFAULT_CONFIG_PATH,
) -> dict[str, Any]:
    config = load_config(config_path)
    config["warmup"]["warmup_url"] = warmup_url.strip()
    save_config(config, config_path)
    return config
