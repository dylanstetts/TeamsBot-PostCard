"""
retry.py – Transient-error retry helper with exponential back-off.

Handles:
  • 429 Too Many Requests  – honours Retry-After header
  • 503 Service Unavailable – honours Retry-After header
  • 500 Internal Server Error
  • 502 Bad Gateway
  • 504 Gateway Timeout
  • requests.ConnectionError / requests.Timeout

Non-retryable status codes (e.g. 400, 401, 403, 404, 409) are raised
immediately without retrying.

Usage
-----
    from retry import retry_request

    resp = retry_request("POST", url, headers=h, json=body)
    # raises on final failure

    # Or with a custom set of retryable codes:
    resp = retry_request("GET", url, retryable_statuses={429, 503})
"""

from __future__ import annotations

import logging
import time
from typing import Any

import requests

logger = logging.getLogger(__name__)

# Status codes that indicate a transient error worth retrying.
DEFAULT_RETRYABLE_STATUSES = {429, 500, 502, 503, 504}

# Default retry parameters
DEFAULT_MAX_RETRIES = 3
DEFAULT_BACKOFF_BASE = 2  # seconds – doubles each attempt


def retry_request(
    method: str,
    url: str,
    *,
    max_retries: int = DEFAULT_MAX_RETRIES,
    backoff_base: float = DEFAULT_BACKOFF_BASE,
    retryable_statuses: set[int] | None = None,
    **kwargs: Any,
) -> requests.Response:
    """
    Execute an HTTP request with automatic retry on transient errors.

    Parameters
    ----------
    method : str
        HTTP method (GET, POST, PUT, PATCH, DELETE).
    url : str
        Target URL.
    max_retries : int
        Maximum number of retry attempts (default: 3). Total calls = 1 + max_retries.
    backoff_base : float
        Base delay in seconds; doubles each retry unless Retry-After is present.
    retryable_statuses : set[int] | None
        HTTP status codes to retry on. Defaults to {429, 500, 502, 503, 504}.
    **kwargs
        Passed through to ``requests.request()`` (headers, json, data, timeout, etc.).

    Returns
    -------
    requests.Response
        The successful response (status < 400) or the last response
        before giving up (caller should check ``.ok``).

    Raises
    ------
    requests.ConnectionError / requests.Timeout
        Re-raised after exhausting retries on network-level failures.
    """
    if retryable_statuses is None:
        retryable_statuses = DEFAULT_RETRYABLE_STATUSES

    last_exc: Exception | None = None

    for attempt in range(max_retries + 1):
        try:
            resp = requests.request(method, url, **kwargs)

            # Success or non-retryable error → return immediately
            if resp.ok or resp.status_code not in retryable_statuses:
                return resp

            # Retryable HTTP error
            wait = _compute_delay(resp, attempt, backoff_base)
            if attempt < max_retries:
                logger.warning(
                    "Retryable HTTP %d from %s %s – retry %d/%d in %.1fs",
                    resp.status_code,
                    method,
                    _shorten(url),
                    attempt + 1,
                    max_retries,
                    wait,
                )
                time.sleep(wait)
            else:
                # Exhausted retries – return the last response
                logger.error(
                    "Exhausted %d retries for %s %s (last HTTP %d)",
                    max_retries,
                    method,
                    _shorten(url),
                    resp.status_code,
                )
                return resp

        except (requests.ConnectionError, requests.Timeout) as exc:
            last_exc = exc
            if attempt < max_retries:
                wait = backoff_base * (2 ** attempt)
                logger.warning(
                    "Network error on %s %s – retry %d/%d in %.1fs: %s",
                    method,
                    _shorten(url),
                    attempt + 1,
                    max_retries,
                    wait,
                    exc,
                )
                time.sleep(wait)
            else:
                logger.error(
                    "Exhausted %d retries for %s %s due to network error: %s",
                    max_retries,
                    method,
                    _shorten(url),
                    exc,
                )
                raise

    # Should never reach here, but satisfy type checkers
    if last_exc:
        raise last_exc
    raise RuntimeError("Unexpected retry loop exit")


def _compute_delay(
    resp: requests.Response,
    attempt: int,
    backoff_base: float,
) -> float:
    """Compute wait time: prefer Retry-After header, else exponential backoff."""
    retry_after = resp.headers.get("Retry-After")
    if retry_after:
        try:
            return max(float(retry_after), 1.0)
        except ValueError:
            pass
    return backoff_base * (2 ** attempt)


def _shorten(url: str, max_len: int = 80) -> str:
    """Shorten a URL for log messages."""
    return url[:max_len] + "…" if len(url) > max_len else url
