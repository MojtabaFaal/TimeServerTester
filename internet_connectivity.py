"""HTTP connectivity checks for TimeServerTester.

Uses only the Python standard library; no requests package is required.
Place internet_check_urls.json in the same directory as this module.
"""

from __future__ import annotations

import ipaddress
import json
import socket
import ssl
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional
from urllib.error import HTTPError, URLError
from urllib.parse import urlparse
from urllib.request import Request, urlopen

CONFIG_PATH = Path(__file__).with_name("internet_check_urls.json")


def load_config(path: Optional[str] = None) -> Dict[str, Any]:
    """Load and validate the JSON configuration file."""
    config_path = Path(path) if path else CONFIG_PATH
    try:
        with config_path.open("r", encoding="utf-8") as file:
            config = json.load(file)
    except FileNotFoundError as exc:
        raise FileNotFoundError(
            f"Internet-check configuration not found: {config_path}"
        ) from exc
    except json.JSONDecodeError as exc:
        raise ValueError(f"Invalid JSON in {config_path}: {exc}") from exc

    if not isinstance(config.get("endpoints"), list):
        raise ValueError("The JSON config must contain an 'endpoints' list.")
    return config


def _read_json_field(data: Any, dotted_path: str) -> Any:
    """Read a simple dotted JSON path, for example 'info.name'."""
    value = data
    for part in dotted_path.split("."):
        if isinstance(value, dict) and part in value:
            value = value[part]
        else:
            raise KeyError(dotted_path)
    return value


def _validate_response(endpoint: Dict[str, Any], status: int, body: bytes) -> tuple[bool, str]:
    expected_status = endpoint.get("expected_status") or []
    if expected_status and status not in expected_status:
        return False, f"Unexpected HTTP status: {status}"

    check_type = endpoint.get("check_type", "status")
    text = body.decode("utf-8", errors="replace")

    if check_type == "status":
        return True, "HTTP status is expected"

    if check_type == "empty_body":
        if not body.strip():
            return True, "Expected empty response body received"
        return False, "Expected an empty response body"

    if check_type == "text_contains":
        expected_text = str(endpoint.get("expected_text") or "")
        if expected_text.casefold() in text.casefold():
            return True, "Expected text found"
        return False, f"Expected text not found: {expected_text!r}"

    if check_type == "non_empty":
        if body.strip():
            return True, "Non-empty response received"
        return False, "Response body is empty"

    if check_type == "ip_address":
        try:
            parsed_ip = ipaddress.ip_address(text.strip())
            if parsed_ip.is_global:
                return True, "Valid public IP address received"
            return False, "Response is an IP address, but it is not globally routable"
        except ValueError:
            return False, "Response is not a valid IP address"

    if check_type == "json_field":
        try:
            parsed = json.loads(text)
        except json.JSONDecodeError:
            return False, "Response is not valid JSON"
        field = endpoint.get("expected_json_field")
        if not field:
            return False, "JSON field was not configured"
        try:
            actual_value = _read_json_field(parsed, field)
        except KeyError:
            return False, f"JSON field not found: {field}"
        expected_value = endpoint.get("expected_json_value")
        if actual_value == expected_value:
            return True, f"JSON field {field} has the expected value"
        return False, f"Unexpected JSON value for {field}: {actual_value!r}"

    return False, f"Unknown check_type: {check_type}"


def check_endpoint(
    endpoint: Dict[str, Any],
    timeout: Optional[float] = None,
    max_response_bytes: Optional[int] = None,
    user_agent: Optional[str] = None,
) -> Dict[str, Any]:
    """Check one endpoint and return a result dictionary.

    http_reached=True means an HTTP response was received, even if the server
    returned 403/404/429/500. check_passed=True means the endpoint-specific
    status/content validation also matched.
    """
    timeout_value = float(5 if timeout is None else timeout)
    byte_limit = int(65536 if max_response_bytes is None else max_response_bytes)
    agent = user_agent or "TimeServerTester/1.0 (Internet connectivity check)"

    url = str(endpoint["url"])
    headers = {"User-Agent": agent, "Accept": "*/*"}
    headers.update(endpoint.get("headers") or {})
    request = Request(url, headers=headers, method="GET")

    started = time.perf_counter()
    status = None
    body = b""
    final_url = url
    response_headers: Dict[str, str] = {}
    http_reached = False
    error = None

    try:
        with urlopen(request, timeout=timeout_value) as response:
            http_reached = True
            status = int(response.status)
            final_url = response.geturl()
            response_headers = dict(response.headers.items())
            body = response.read(byte_limit)
    except HTTPError as exc:
        # HTTP 4xx/5xx still means the remote HTTP server answered.
        http_reached = True
        status = int(exc.code)
        final_url = exc.geturl() or url
        response_headers = dict(exc.headers.items()) if exc.headers else {}
        try:
            body = exc.read(byte_limit)
        except OSError:
            body = b""
    except (URLError, TimeoutError, socket.timeout, ssl.SSLError, OSError, ValueError) as exc:
        reason = getattr(exc, "reason", exc)
        error = str(reason)

    elapsed_ms = round((time.perf_counter() - started) * 1000, 1)
    redirected = urlparse(final_url).netloc.lower() != urlparse(url).netloc.lower()

    if http_reached and status is not None:
        passed, validation_message = _validate_response(endpoint, status, body)
    else:
        passed = False
        validation_message = error or "No HTTP response received"

    result = {
        "id": endpoint.get("id"),
        "provider": endpoint.get("provider"),
        "name_en": endpoint.get("name_en"),
        "name_fa": endpoint.get("name_fa"),
        "url": url,
        "independence_group": endpoint.get("independence_group"),
        "ipv6_only": bool(endpoint.get("ipv6_only", False)),
        "http_reached": http_reached,
        "check_passed": passed,
        "http_status": status,
        "elapsed_ms": elapsed_ms,
        "redirected_to_different_host": redirected,
        "final_url": final_url,
        "message": validation_message,
        "error": error,
        "response_bytes_read": len(body),
        "content_type": response_headers.get("Content-Type"),
    }
    return result


def check_all(
    endpoint_ids: Optional[Iterable[int]] = None,
    workers: Optional[int] = None,
    timeout: Optional[float] = None,
    config_path: Optional[str] = None,
) -> List[Dict[str, Any]]:
    """Check all endpoints, or only the given IDs, concurrently."""
    config = load_config(config_path)
    defaults = config.get("defaults", {})
    selected_ids = set(endpoint_ids) if endpoint_ids is not None else None
    endpoints = [
        endpoint for endpoint in config["endpoints"]
        if selected_ids is None or endpoint.get("id") in selected_ids
    ]
    max_workers = max(1, int(workers or defaults.get("max_workers", 8)))

    results: List[Dict[str, Any]] = []
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_to_endpoint = {
            executor.submit(
                check_endpoint,
                endpoint,
                timeout=(timeout if timeout is not None else defaults.get("timeout_seconds", 5)),
                max_response_bytes=defaults.get("max_response_bytes", 65536),
                user_agent=defaults.get("user_agent"),
            ): endpoint
            for endpoint in endpoints
        }
        for future in as_completed(future_to_endpoint):
            endpoint = future_to_endpoint[future]
            try:
                results.append(future.result())
            except Exception as exc:  # Keep one unexpected failure from stopping all tests.
                results.append({
                    "id": endpoint.get("id"),
                    "provider": endpoint.get("provider"),
                    "name_en": endpoint.get("name_en"),
                    "name_fa": endpoint.get("name_fa"),
                    "url": endpoint.get("url"),
                    "independence_group": endpoint.get("independence_group"),
                    "ipv6_only": bool(endpoint.get("ipv6_only", False)),
                    "http_reached": False,
                    "check_passed": False,
                    "http_status": None,
                    "elapsed_ms": None,
                    "redirected_to_different_host": False,
                    "final_url": endpoint.get("url"),
                    "message": f"Unexpected test error: {exc}",
                    "error": str(exc),
                    "response_bytes_read": 0,
                    "content_type": None,
                })

    # Keep output in the same order as the JSON file, not completion order.
    order = {endpoint.get("id"): index for index, endpoint in enumerate(endpoints)}
    results.sort(key=lambda item: order.get(item.get("id"), 10**9))
    return results


def summarize(results: List[Dict[str, Any]], required_providers: int = 2) -> Dict[str, Any]:
    """Summarize results without counting multiple URLs from one provider twice.

    A provider is counted as verified only when its configured content/status
    check passes. IPv6-only endpoints are ignored in the quorum when failed.
    """
    reached_groups = set()
    verified_groups = set()
    for item in results:
        group = item.get("independence_group") or item.get("provider") or str(item.get("id"))
        if item.get("http_reached"):
            reached_groups.add(group)
        if item.get("check_passed"):
            verified_groups.add(group)

    return {
        "total_endpoints": len(results),
        "http_reached_count": sum(bool(item.get("http_reached")) for item in results),
        "check_passed_count": sum(bool(item.get("check_passed")) for item in results),
        "independent_provider_groups_reached": len(reached_groups),
        "independent_provider_groups_verified": len(verified_groups),
        "http_network_reachable": len(reached_groups) >= required_providers,
        "internet_confirmed_by_expected_checks": len(verified_groups) >= required_providers,
        "required_independent_providers": required_providers,
    }


def main() -> int:
    """Command-line test: python internet_connectivity.py"""
    results = check_all()
    summary = summarize(results)

    print("TimeServerTester - Internet connectivity checks")
    print("-" * 72)
    for item in results:
        if item.get("check_passed"):
            state = "PASS"
        elif item.get("http_reached"):
            state = "HTTP RESPONDED (check mismatch)"
        else:
            state = "FAILED"
        duration = item.get("elapsed_ms")
        duration_text = f"{duration} ms" if duration is not None else "N/A"
        print(
            f"[{state}] #{item.get('id'):>2} "
            f"{item.get('provider')}: {item.get('http_status')} - {duration_text} - "
            f"{item.get('message')}"
        )

    print("-" * 72)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
