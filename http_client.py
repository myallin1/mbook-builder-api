"""Shared HTTP client factory for outbound AI provider requests."""

import httpx


def make_async_client(timeout: float = 90.0) -> httpx.AsyncClient:
    """Create an httpx.AsyncClient that ignores broken local SOCKS proxy env vars."""
    return httpx.AsyncClient(timeout=timeout, trust_env=False)
