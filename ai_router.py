"""Hybrid AI provider configuration, quota guard, and usage/cost telemetry (Sprint 06).
Gemini = Vision (handwritten M-Book / PDF / screenshot extraction)
DeepSeek = Reasoning (Tamil/English Chitti, formula selection, template understanding, bill reasoning)
"""
from __future__ import annotations

import os
import threading
from datetime import datetime, timezone
from typing import Any

_LOCK = threading.Lock()
_USAGE: dict[str, Any] = {
    "day": datetime.now(timezone.utc).strftime("%Y-%m-%d"),
    "total_calls": 0,
    "by_provider": {},
}

# Approximate per-1M token blended rates (USD) for server-side cost monitoring only
_COST_PER_1M_TOKENS = {
    "gemini": 0.15,
    "deepseek": 0.27,
}


def get_ai_config() -> dict[str, Any]:
    vision_provider = (os.getenv("VISION_PROVIDER") or "gemini").strip().lower()
    reasoning_provider = (os.getenv("REASONING_PROVIDER") or "deepseek").strip().lower()
    gemini_ok = bool(os.getenv("GEMINI_API_KEY", "").strip())
    deepseek_ok = bool(os.getenv("DEEPSEEK_API_KEY", "").strip())
    daily_quota = max(10, int(os.getenv("MBOOK_AI_DAILY_QUOTA", "500")))

    if reasoning_provider == "deepseek" and deepseek_ok:
        active_reasoning = "DeepSeek (Reasoning)"
    elif gemini_ok:
        active_reasoning = "Gemini (2.5 Flash)"
    elif deepseek_ok:
        active_reasoning = "DeepSeek (Reasoning)"
    else:
        active_reasoning = "Built-in"

    active_vision = "Gemini Vision" if (vision_provider == "gemini" and gemini_ok) else (
        "DeepSeek Vision" if deepseek_ok else "Unavailable (Configure GEMINI_API_KEY)"
    )
    return {
        "vision_provider": vision_provider,
        "reasoning_provider": reasoning_provider,
        "gemini_configured": gemini_ok,
        "deepseek_configured": deepseek_ok,
        "active_vision": active_vision,
        "active_reasoning": active_reasoning,
        "active_agent": active_reasoning,
        "daily_quota": daily_quota,
    }


def _roll_day_if_needed() -> None:
    today = datetime.now(timezone.utc).strftime("%Y-%m-%d")
    if _USAGE["day"] != today:
        _USAGE["day"] = today
        _USAGE["total_calls"] = 0
        _USAGE["by_provider"] = {}


def check_ai_quota() -> tuple[bool, str]:
    cfg = get_ai_config()
    with _LOCK:
        _roll_day_if_needed()
        if _USAGE["total_calls"] >= cfg["daily_quota"]:
            return False, f"Daily AI quota ({cfg['daily_quota']} calls) reached."
        return True, ""


def record_ai_usage(
    provider: str,
    role: str,
    prompt_tokens: int = 0,
    completion_tokens: int = 0,
    ok: bool = True,
    quota_exceeded: bool = False,
) -> None:
    prov = (provider or "built_in").lower()
    with _LOCK:
        _roll_day_if_needed()
        _USAGE["total_calls"] += 1
        bucket = _USAGE["by_provider"].setdefault(
            prov,
            {"calls": 0, "errors": 0, "quota_hits": 0, "tokens": 0, "estimated_cost_usd": 0.0, "roles": {}},
        )
        bucket["calls"] += 1
        if not ok:
            bucket["errors"] += 1
        if quota_exceeded:
            bucket["quota_hits"] += 1
        tok = max(0, int(prompt_tokens) + int(completion_tokens))
        bucket["tokens"] += tok
        rate = _COST_PER_1M_TOKENS.get(prov, 0.0)
        bucket["estimated_cost_usd"] = round(bucket["estimated_cost_usd"] + (tok / 1_000_000.0) * rate, 6)
        bucket["roles"][role] = bucket["roles"].get(role, 0) + 1


def get_ai_usage_summary() -> dict[str, Any]:
    cfg = get_ai_config()
    with _LOCK:
        _roll_day_if_needed()
        return {
            "day": _USAGE["day"],
            "total_calls": _USAGE["total_calls"],
            "daily_quota": cfg["daily_quota"],
            "by_provider": {k: dict(v) for k, v in _USAGE["by_provider"].items()},
        }
