"""
Optional High-Accuracy AI Legal Auditor & External Paid API Provisions for MahaTitle AI.

Supports:
1. Multi-Provider LLMs (configured via env vars or `output/api_settings.json`):
   - Anthropic Claude Messages API (`ANTHROPIC_API_KEY`)
   - OpenAI ChatGPT API (`OPENAI_API_KEY`)
   - Google Gemini API (`GEMINI_API_KEY` / `GOOGLE_API_KEY`)
   - Pass 1 (`enhance_parsed_with_ai` / `enhance_parsed_with_anthropic`): Deep extraction & OCR-glitch repair for
     complex scanned/digital Maharashtra title agreements (including PyMuPDF Vision page fallback
     & blurry/handwritten PNG/JPG scan reading) + chronological devolution chain.
   - Pass 2 (`review_and_finalize_draft_with_ai` / `audit_final_report_with_anthropic`): Cross-audits extracted
     particulars, live IGR Index-II extracts, GRAS challans, Stamp Duty math, and MahaRERA dates, AND reviews
     & polishes the draft Flow of Title & Final Title Opinion before generating Word/HTML deliverables.
2. Optional Paid Provisions (only run when explicitly configured by the user):
   - Serper Web Litigation / Builder Fraud Search (`SERPER_API_KEY`)
   - Promoter Corporate/PAN KYC API (`KYC_API_KEY`)
"""

import base64
import hashlib
import json
import os
import re
import threading
import time
from typing import Any, Dict, List, Optional, Tuple

import requests

from core.app_paths import get_data_dir
from core.models import AuditFinding, TitleInvestigationData, VerificationCheck

_BASE_DIR = get_data_dir()
_SETTINGS_PATH = os.path.join(_BASE_DIR, "output", "api_settings.json")
_DEFAULT_SETTINGS_DIR = os.path.abspath(os.path.join(_BASE_DIR, "output"))
_AI_CACHE_LOCK = threading.Lock()
_VALID_EFFICIENCY_MODES = ("smart", "gaps_only", "full")

_DEFAULT_ANTHROPIC_MODEL = "claude-sonnet-4-20250514"
_ANTHROPIC_PRICING_PER_MTOK: Dict[str, Tuple[float, float]] = {
    "claude-sonnet-4-20250514": (3.0, 15.0),
    "claude-3-7-sonnet-latest": (3.0, 15.0),
    "claude-3-5-haiku-latest": (0.8, 4.0),
}

_DEFAULT_OPENAI_MODEL = "gpt-4o"
_OPENAI_PRICING_PER_MTOK: Dict[str, Tuple[float, float]] = {
    "gpt-4o": (2.5, 10.0),
    "gpt-4.1": (2.0, 8.0),
    "gpt-4o-mini": (0.15, 0.6),
    "gpt-4.1-mini": (0.4, 1.6),
}

_DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"
_GEMINI_PRICING_PER_MTOK: Dict[str, Tuple[float, float]] = {
    "gemini-2.5-flash": (0.3, 2.5),
    "gemini-2.5-pro": (1.25, 10.0),
    "gemini-2.0-flash": (0.1, 0.4),
}

_VALID_AI_PROVIDERS = ("anthropic", "openai", "gemini")
_PROVIDER_LABELS: Dict[str, str] = {
    "anthropic": "Anthropic Claude",
    "openai": "OpenAI ChatGPT",
    "gemini": "Google Gemini",
}


def _cache_dir_and_enabled(settings_arg: Optional[Dict[str, Any]], cfg: Optional[Dict[str, Any]] = None) -> Tuple[str, bool]:
    """Resolve persistent cache dir next to _SETTINGS_PATH while keeping unisolated inline-dict unit tests isolated."""
    cur_dir = os.path.dirname(os.path.abspath(_SETTINGS_PATH))
    if settings_arg is not None and cur_dir == _DEFAULT_SETTINGS_DIR:
        allow = bool((cfg or settings_arg or {}).get("use_cache"))
        return cur_dir, allow
    if bool((cfg or settings_arg or {}).get("bypass_cache")):
        return cur_dir, False
    return cur_dir, True


def _ai_cache_path() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(_SETTINGS_PATH)), ".ai_cache.json")


def _ai_stats_path() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(_SETTINGS_PATH)), ".ai_usage_stats.json")


def _default_usage_stats() -> Dict[str, Any]:
    return {
        "paid_calls": 0,
        "cache_hits": 0,
        "skipped_free_hits": 0,
        "vision_pages_saved": 0,
        "estimated_usd": 0.0,
        "input_tokens": 0,
        "output_tokens": 0,
        "by_provider": {},
    }


def get_ai_usage_stats() -> Dict[str, Any]:
    """Return cumulative AI/paid-API usage and Free-First savings counters."""
    p = _ai_stats_path()
    with _AI_CACHE_LOCK:
        if os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                if isinstance(raw, dict):
                    base = _default_usage_stats()
                    base.update(raw)
                    return base
            except Exception:
                pass
    return _default_usage_stats()


def record_efficiency_event(
    event_type: str,
    provider: str = "",
    usd: float = 0.0,
    tokens_in: int = 0,
    tokens_out: int = 0,
    vision_saved: int = 0,
    settings_arg: Optional[Dict[str, Any]] = None,
) -> None:
    """Record live API spend or saved/cached calls in `.ai_usage_stats.json` cleanly."""
    _, enabled = _cache_dir_and_enabled(settings_arg, None)
    if not enabled:
        return
    p = _ai_stats_path()
    with _AI_CACHE_LOCK:
        stats = _default_usage_stats()
        if os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                    if isinstance(raw, dict):
                        stats.update(raw)
            except Exception:
                pass
        if event_type == "paid_call":
            stats["paid_calls"] = int(stats.get("paid_calls") or 0) + 1
            stats["estimated_usd"] = round(float(stats.get("estimated_usd") or 0.0) + float(usd or 0.0), 4)
            stats["input_tokens"] = int(stats.get("input_tokens") or 0) + int(tokens_in or 0)
            stats["output_tokens"] = int(stats.get("output_tokens") or 0) + int(tokens_out or 0)
            if provider:
                bp = stats.setdefault("by_provider", {})
                bp[provider] = int(bp.get(provider) or 0) + 1
        elif event_type == "cache_hit":
            stats["cache_hits"] = int(stats.get("cache_hits") or 0) + 1
        elif event_type == "skipped_free":
            stats["skipped_free_hits"] = int(stats.get("skipped_free_hits") or 0) + 1
        if vision_saved > 0:
            stats["vision_pages_saved"] = int(stats.get("vision_pages_saved") or 0) + int(vision_saved)
        try:
            os.makedirs(os.path.dirname(p), exist_ok=True)
            with open(p, "w", encoding="utf-8") as f:
                json.dump(stats, f, indent=2)
        except Exception:
            pass


def _read_ai_cache(cache_key: str, max_age_sec: int = 7 * 86400, settings_arg: Optional[Dict[str, Any]] = None) -> Optional[Dict[str, Any]]:
    _, enabled = _cache_dir_and_enabled(settings_arg, None)
    if not enabled:
        return None
    p = _ai_cache_path()
    with _AI_CACHE_LOCK:
        if not os.path.exists(p):
            return None
        try:
            with open(p, "r", encoding="utf-8") as f:
                db = json.load(f)
            entry = db.get(cache_key) if isinstance(db, dict) else None
            if isinstance(entry, dict) and (time.time() - float(entry.get("ts") or 0)) <= max_age_sec:
                val = entry.get("data")
                return dict(val) if isinstance(val, dict) else None
        except Exception:
            pass
    return None


def _write_ai_cache(cache_key: str, data: Dict[str, Any], settings_arg: Optional[Dict[str, Any]] = None) -> None:
    _, enabled = _cache_dir_and_enabled(settings_arg, None)
    if not enabled or not isinstance(data, dict):
        return
    p = _ai_cache_path()
    with _AI_CACHE_LOCK:
        db: Dict[str, Any] = {}
        if os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                    if isinstance(raw, dict):
                        db = raw
            except Exception:
                db = {}
        db[cache_key] = {"ts": time.time(), "data": data}
        if len(db) > 250:
            oldest = sorted(db.keys(), key=lambda k: float((db.get(k) or {}).get("ts") or 0))[:-200]
            for ok in oldest:
                db.pop(ok, None)
        try:
            os.makedirs(os.path.dirname(p), exist_ok=True)
            with open(p, "w", encoding="utf-8") as f:
                json.dump(db, f, ensure_ascii=False)
        except Exception:
            pass


def _sanitize_secret(text: str, secret: str) -> str:
    """Scrub raw API keys from error/status strings before surfacing them."""
    msg = str(text or "")
    sec = (secret or "").strip()
    if sec and sec in msg:
        msg = msg.replace(sec, mask_secret(sec))
    return msg


def mask_secret(secret: str) -> str:
    """Return a UI-safe masked representation of an API key (never exposing full secret)."""
    val = (secret or "").strip()
    if not val:
        return ""
    if len(val) <= 10:
        return val[:2] + "..." + val[-2:]
    return val[:7] + "..." + val[-4:]


def load_api_settings() -> Dict[str, Any]:
    """Load saved API configuration from `output/api_settings.json` overlaid with environment variables."""
    saved: Dict[str, Any] = {}
    if os.path.exists(_SETTINGS_PATH):
        try:
            with open(_SETTINGS_PATH, "r", encoding="utf-8") as f:
                raw = json.load(f)
                if isinstance(raw, dict):
                    saved = raw
        except Exception:
            saved = {}

    ant_key = (os.environ.get("ANTHROPIC_API_KEY") or saved.get("anthropic_api_key") or "").strip()
    ant_model = (os.environ.get("ANTHROPIC_MODEL") or saved.get("anthropic_model") or _DEFAULT_ANTHROPIC_MODEL).strip()
    ant_enabled = saved.get("anthropic_enabled")
    if ant_enabled is None:
        ant_enabled = bool(ant_key)
    ant_vision = saved.get("anthropic_vision_enabled")
    if ant_vision is None:
        ant_vision = True

    oa_key = (os.environ.get("OPENAI_API_KEY") or saved.get("openai_api_key") or "").strip()
    oa_model = (os.environ.get("OPENAI_MODEL") or saved.get("openai_model") or _DEFAULT_OPENAI_MODEL).strip()
    oa_enabled = saved.get("openai_enabled")
    if oa_enabled is None:
        oa_enabled = bool(oa_key)
    oa_vision = saved.get("openai_vision_enabled")
    if oa_vision is None:
        oa_vision = True

    gem_key = (os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY") or saved.get("gemini_api_key") or "").strip()
    gem_model = (os.environ.get("GEMINI_MODEL") or saved.get("gemini_model") or _DEFAULT_GEMINI_MODEL).strip()
    gem_enabled = saved.get("gemini_enabled")
    if gem_enabled is None:
        gem_enabled = bool(gem_key)
    gem_vision = saved.get("gemini_vision_enabled")
    if gem_vision is None:
        gem_vision = True

    ext_prov = str(saved.get("ai_extract_provider") or "auto").strip().lower()
    if ext_prov not in ("auto",) + _VALID_AI_PROVIDERS:
        ext_prov = "auto"
    rev_prov = str(saved.get("ai_review_provider") or "auto").strip().lower()
    if rev_prov not in ("auto",) + _VALID_AI_PROVIDERS:
        rev_prov = "auto"
    eff_mode = str(os.environ.get("MAHATITLE_AI_EFFICIENCY") or saved.get("ai_efficiency_mode") or "smart").strip().lower()
    if eff_mode not in _VALID_EFFICIENCY_MODES:
        eff_mode = "smart"

    serper_key = (os.environ.get("SERPER_API_KEY") or saved.get("serper_api_key") or "").strip()
    kyc_key = (os.environ.get("KYC_API_KEY") or saved.get("kyc_api_key") or "").strip()
    kyc_url = (os.environ.get("KYC_API_URL") or saved.get("kyc_api_url") or "").strip()
    ecourts_key = (os.environ.get("ECOURTS_API_KEY") or saved.get("ecourts_api_key") or "").strip()
    ecourts_url = (os.environ.get("ECOURTS_API_URL") or saved.get("ecourts_api_url") or "").strip()
    bhulekh_key = (os.environ.get("BHULEKH_API_KEY") or saved.get("bhulekh_api_key") or "").strip()
    bhulekh_url = (os.environ.get("BHULEKH_API_URL") or saved.get("bhulekh_api_url") or "").strip()

    return {
        "anthropic_api_key": ant_key,
        "anthropic_model": ant_model or _DEFAULT_ANTHROPIC_MODEL,
        "anthropic_enabled": bool(ant_enabled and ant_key),
        "anthropic_vision_enabled": bool(ant_vision),
        "openai_api_key": oa_key,
        "openai_model": oa_model or _DEFAULT_OPENAI_MODEL,
        "openai_enabled": bool(oa_enabled and oa_key),
        "openai_vision_enabled": bool(oa_vision),
        "gemini_api_key": gem_key,
        "gemini_model": gem_model or _DEFAULT_GEMINI_MODEL,
        "gemini_enabled": bool(gem_enabled and gem_key),
        "gemini_vision_enabled": bool(gem_vision),
        "ai_extract_provider": ext_prov,
        "ai_review_provider": rev_prov,
        "ai_efficiency_mode": eff_mode,
        "serper_api_key": serper_key,
        "kyc_api_key": kyc_key,
        "kyc_api_url": kyc_url,
        "ecourts_api_key": ecourts_key,
        "ecourts_api_url": ecourts_url,
        "bhulekh_api_key": bhulekh_key,
        "bhulekh_api_url": bhulekh_url,
    }


def save_api_settings(updates: Dict[str, Any]) -> Dict[str, Any]:
    """Persist API settings safely without clobbering existing secrets when masked/empty placeholders arrive."""
    os.makedirs(os.path.dirname(_SETTINGS_PATH), exist_ok=True)
    current: Dict[str, Any] = {}
    if os.path.exists(_SETTINGS_PATH):
        try:
            with open(_SETTINGS_PATH, "r", encoding="utf-8") as f:
                raw = json.load(f)
                if isinstance(raw, dict):
                    current = raw
        except Exception:
            current = {}

    for key_field, clear_field in (
        ("anthropic_api_key", "clear_anthropic_key"),
        ("openai_api_key", "clear_openai_key"),
        ("gemini_api_key", "clear_gemini_key"),
        ("serper_api_key", "clear_serper_key"),
        ("kyc_api_key", "clear_kyc_key"),
        ("ecourts_api_key", "clear_ecourts_key"),
        ("bhulekh_api_key", "clear_bhulekh_key"),
    ):
        if updates.get(clear_field):
            current[key_field] = ""
        elif key_field in updates:
            cand = str(updates.get(key_field) or "").strip()
            if cand and "..." not in cand:
                current[key_field] = cand

    for mod_k in ("anthropic_model", "openai_model", "gemini_model"):
        if mod_k in updates and str(updates[mod_k]).strip():
            current[mod_k] = str(updates[mod_k]).strip()
    for bool_k in (
        "anthropic_enabled",
        "anthropic_vision_enabled",
        "openai_enabled",
        "openai_vision_enabled",
        "gemini_enabled",
        "gemini_vision_enabled",
    ):
        if bool_k in updates:
            current[bool_k] = bool(updates[bool_k])
    for route_k in ("ai_extract_provider", "ai_review_provider"):
        if route_k in updates:
            rv = str(updates[route_k] or "auto").strip().lower()
            current[route_k] = rv if rv in ("auto",) + _VALID_AI_PROVIDERS else "auto"
    if "ai_efficiency_mode" in updates:
        em = str(updates["ai_efficiency_mode"] or "smart").strip().lower()
        current["ai_efficiency_mode"] = em if em in _VALID_EFFICIENCY_MODES else "smart"
    for url_k in ("kyc_api_url", "ecourts_api_url", "bhulekh_api_url"):
        if url_k in updates:
            current[url_k] = str(updates[url_k] or "").strip()

    if updates.get("clear_ai_cache"):
        for fp_c in (_ai_cache_path(), _ai_stats_path()):
            try:
                if os.path.exists(fp_c):
                    os.remove(fp_c)
            except Exception:
                pass

    with open(_SETTINGS_PATH, "w", encoding="utf-8") as f:
        json.dump(current, f, indent=2)
    return get_masked_api_settings()


def get_masked_api_settings() -> Dict[str, Any]:
    """Return masked configuration summary safe for exposing to the UI."""
    cfg = load_api_settings()
    return {
        "anthropic_configured": bool(cfg["anthropic_api_key"]),
        "anthropic_enabled": bool(cfg["anthropic_enabled"]),
        "anthropic_vision_enabled": bool(cfg.get("anthropic_vision_enabled", True)),
        "anthropic_masked": mask_secret(cfg["anthropic_api_key"]),
        "anthropic_model": cfg["anthropic_model"],
        "openai_configured": bool(cfg["openai_api_key"]),
        "openai_enabled": bool(cfg["openai_enabled"]),
        "openai_vision_enabled": bool(cfg.get("openai_vision_enabled", True)),
        "openai_masked": mask_secret(cfg["openai_api_key"]),
        "openai_model": cfg["openai_model"],
        "gemini_configured": bool(cfg["gemini_api_key"]),
        "gemini_enabled": bool(cfg["gemini_enabled"]),
        "gemini_vision_enabled": bool(cfg.get("gemini_vision_enabled", True)),
        "gemini_masked": mask_secret(cfg["gemini_api_key"]),
        "gemini_model": cfg["gemini_model"],
        "ai_extract_provider": cfg.get("ai_extract_provider", "auto"),
        "ai_review_provider": cfg.get("ai_review_provider", "auto"),
        "ai_efficiency_mode": cfg.get("ai_efficiency_mode", "smart"),
        "ai_usage_stats": get_ai_usage_stats(),
        "serper_configured": bool(cfg["serper_api_key"]),
        "serper_masked": mask_secret(cfg["serper_api_key"]),
        "kyc_configured": bool(cfg["kyc_api_key"]),
        "kyc_masked": mask_secret(cfg["kyc_api_key"]),
        "kyc_api_url": cfg["kyc_api_url"],
        "ecourts_configured": bool(cfg["ecourts_api_key"] or cfg["ecourts_api_url"]),
        "ecourts_masked": mask_secret(cfg["ecourts_api_key"]),
        "ecourts_api_url": cfg["ecourts_api_url"],
        "bhulekh_configured": bool(cfg["bhulekh_api_key"] or cfg["bhulekh_api_url"]),
        "bhulekh_masked": mask_secret(cfg["bhulekh_api_key"]),
        "bhulekh_api_url": cfg["bhulekh_api_url"],
    }


def test_api_connections(settings: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """Verify connectivity/auth status of configured paid APIs without exposing raw secrets."""
    cfg = settings or load_api_settings()
    out: Dict[str, Any] = {}

    ant_key = (cfg.get("anthropic_api_key") or "").strip()
    if ant_key:
        try:
            r = requests.get(
                "https://api.anthropic.com/v1/models",
                headers={"x-api-key": ant_key, "anthropic-version": "2023-06-01"},
                timeout=10,
            )
            if r.status_code != 200:
                out["anthropic"] = {"configured": True, "ok": False, "message": f"Auth failed (HTTP {r.status_code})"}
            else:
                # Verify live credit balance via minimal 1-token /v1/messages call (since /v1/models passes at $0)
                rm = requests.post(
                    "https://api.anthropic.com/v1/messages",
                    headers={
                        "x-api-key": ant_key,
                        "anthropic-version": "2023-06-01",
                        "content-type": "application/json",
                    },
                    json={
                        "model": cfg.get("anthropic_model") or _DEFAULT_ANTHROPIC_MODEL,
                        "max_tokens": 1,
                        "messages": [{"role": "user", "content": "hi"}],
                    },
                    timeout=10,
                )
                if rm.status_code == 200:
                    out["anthropic"] = {"configured": True, "ok": True, "message": "Anthropic key active & funded"}
                else:
                    err_low = (rm.text or "").lower()
                    if any(k in err_low for k in ("credit", "balance", "funds", "billing")) or rm.status_code == 402:
                        msg_a = "Key valid, but Claude Console balance is $0 — Add funds to enable Claude"
                    else:
                        msg_a = f"Anthropic HTTP {rm.status_code}"
                    out["anthropic"] = {"configured": True, "ok": False, "message": msg_a}
        except Exception as exc:
            out["anthropic"] = {"configured": True, "ok": False, "message": _sanitize_secret(str(exc), ant_key)[:90]}
    else:
        out["anthropic"] = {"configured": False, "ok": False, "message": "Not set"}

    oa_key = (cfg.get("openai_api_key") or "").strip()
    oa_model = (cfg.get("openai_model") or _DEFAULT_OPENAI_MODEL).strip()
    if oa_key:
        try:
            payload_oa: Dict[str, Any] = {
                "model": oa_model,
                "messages": [{"role": "user", "content": "hi"}],
                "max_tokens": 5,
            }
            ro = requests.post(
                "https://api.openai.com/v1/chat/completions",
                headers={"Authorization": f"Bearer {oa_key}", "Content-Type": "application/json"},
                json=payload_oa,
                timeout=10,
            )
            if ro.status_code == 400 and "max_completion_tokens" in (ro.text or ""):
                payload_oa.pop("max_tokens", None)
                payload_oa["max_completion_tokens"] = 5
                ro = requests.post(
                    "https://api.openai.com/v1/chat/completions",
                    headers={"Authorization": f"Bearer {oa_key}", "Content-Type": "application/json"},
                    json=payload_oa,
                    timeout=10,
                )
            if ro.status_code == 200:
                out["openai"] = {"configured": True, "ok": True, "message": f"ChatGPT ({oa_model}) active & funded"}
            elif ro.status_code == 401:
                out["openai"] = {"configured": True, "ok": False, "message": "Invalid OpenAI API key (HTTP 401)"}
            else:
                err_o = (ro.text or "").lower()
                if any(k in err_o for k in ("insufficient_quota", "billing", "credit", "quota", "exceeded your current quota")):
                    msg_o = "OpenAI key valid, but quota/billing is $0 — Check OpenAI Billing"
                else:
                    msg_o = f"ChatGPT HTTP {ro.status_code}"
                out["openai"] = {"configured": True, "ok": False, "message": msg_o}
        except Exception as exc:
            out["openai"] = {"configured": True, "ok": False, "message": _sanitize_secret(str(exc), oa_key)[:90]}
    else:
        out["openai"] = {"configured": False, "ok": False, "message": "Not set"}

    gem_key = (cfg.get("gemini_api_key") or "").strip()
    gem_model = (cfg.get("gemini_model") or _DEFAULT_GEMINI_MODEL).strip()
    if gem_key:
        try:
            rg = requests.post(
                f"https://generativelanguage.googleapis.com/v1beta/models/{gem_model}:generateContent",
                headers={"x-goog-api-key": gem_key, "Content-Type": "application/json"},
                json={"contents": [{"parts": [{"text": "hi"}]}], "generationConfig": {"maxOutputTokens": 4}},
                timeout=10,
            )
            if rg.status_code == 200:
                out["gemini"] = {"configured": True, "ok": True, "message": f"Gemini ({gem_model}) active & ready"}
            else:
                err_g = (rg.text or "").lower()
                if rg.status_code in (400, 401, 403) and any(k in err_g for k in ("api_key_invalid", "api key not valid", "permission_denied", "unauthenticated")):
                    msg_g = "Invalid Gemini API key"
                elif rg.status_code == 429 or any(k in err_g for k in ("quota", "resource_exhausted", "billing")):
                    msg_g = "Gemini quota / billing limit reached"
                else:
                    msg_g = f"Gemini HTTP {rg.status_code}"
                out["gemini"] = {"configured": True, "ok": False, "message": msg_g}
        except Exception as exc:
            out["gemini"] = {"configured": True, "ok": False, "message": _sanitize_secret(str(exc), gem_key)[:90]}
    else:
        out["gemini"] = {"configured": False, "ok": False, "message": "Not set"}

    serp = (cfg.get("serper_api_key") or "").strip()
    if serp:
        try:
            r = requests.post(
                "https://google.serper.dev/search",
                headers={"X-API-KEY": serp, "Content-Type": "application/json"},
                json={"q": "MahaRERA Maharashtra", "gl": "in", "num": 1},
                timeout=10,
            )
            ok = r.status_code == 200
            out["serper"] = {"configured": True, "ok": ok, "message": "Serper search ready" if ok else f"HTTP {r.status_code}"}
        except Exception as exc:
            out["serper"] = {"configured": True, "ok": False, "message": str(exc)[:90]}
    else:
        out["serper"] = {"configured": False, "ok": False, "message": "Not set"}

    for name, url_k, key_k in (
        ("ecourts", "ecourts_api_url", "ecourts_api_key"),
        ("bhulekh", "bhulekh_api_url", "bhulekh_api_key"),
        ("kyc", "kyc_api_url", "kyc_api_key"),
    ):
        u = (cfg.get(url_k) or "").strip()
        k = (cfg.get(key_k) or "").strip()
        if not u and not k:
            out[name] = {"configured": False, "ok": False, "message": "Not set"}
        elif not u:
            out[name] = {"configured": True, "ok": True, "message": "API key saved (default/preset URL)"}
        else:
            out[name] = {"configured": True, "ok": u.startswith("http"), "message": f"Endpoint configured ({u.split('/')[2] if '://' in u else u})"}
    return out


def _extract_json_object(raw_text: str) -> Dict[str, Any]:
    """Parse JSON from raw or markdown-fenced LLM output safely."""
    txt = (raw_text or "").strip()
    if not txt:
        return {}
    fence = re.search(r"```(?:json)?\s*([\s\S]*?)```", txt, re.I)
    if fence:
        txt = fence.group(1).strip()
    try:
        parsed = json.loads(txt)
        return parsed if isinstance(parsed, dict) else {}
    except Exception:
        pass
    first = txt.find("{")
    last = txt.rfind("}")
    if first >= 0 and last > first:
        try:
            parsed = json.loads(txt[first : last + 1])
            return parsed if isinstance(parsed, dict) else {}
        except Exception:
            return {}
    return {}


def _select_high_signal_excerpt(raw_text: str, max_chars: int = 34000) -> str:
    """Pick highest-value pages (title, recitals, property schedule, GRAS receipts, signatures) within budget."""
    if not raw_text:
        return ""
    if len(raw_text) <= max_chars:
        return raw_text

    pages = re.split(r"(?=(?:---|===)\s*PAGE\s+\d+)", raw_text)
    if len(pages) <= 1:
        half = max_chars // 2
        return raw_text[:half] + "\n...\n" + raw_text[-half:]

    priority_kw = re.compile(
        r"(consideration|stamp\s*duty|challan|grn|mh0|schedule|carpet\s*area|sub-registrar|maharera|conveyance|lease\s*deed|commencement|occupancy|chain\s*of\s*title|recital|whereas|purchaser|promoter|vendor|power\s*of\s*attorney|index\s*ii|pan\s*no|aadhaar)",
        re.I,
    )
    chosen: List[Tuple[int, str]] = []
    used_indices = set()
    budget = 0

    # Always include first 5 pages and last 3 pages first
    front_back = list(range(min(5, len(pages)))) + list(range(max(5, len(pages) - 3), len(pages)))
    for idx in front_back:
        chunk = pages[idx][:5000]
        if budget + len(chunk) <= max_chars:
            chosen.append((idx, chunk))
            used_indices.add(idx)
            budget += len(chunk)

    scored = []
    for idx, ptxt in enumerate(pages):
        if idx in used_indices:
            continue
        hits = len(priority_kw.findall(ptxt))
        if hits > 0:
            scored.append((hits, idx, ptxt[:4000]))
    for _, idx, chunk in sorted(scored, key=lambda x: x[0], reverse=True):
        if budget + len(chunk) > max_chars:
            break
        chosen.append((idx, chunk))
        used_indices.add(idx)
        budget += len(chunk)

    return "\n".join(txt for _, txt in sorted(chosen, key=lambda x: x[0]))


def _detect_sparse_or_marathi_page_indices(raw_text: str, total_pages: int = 0) -> List[int]:
    """Find 0-based page indices whose OCR text is sparse, Marathi-heavy, or payment/schedule-dense."""
    if not raw_text:
        return []
    blocks = re.split(r"(?=(?:---|===)\s*PAGE\s+\d+)", raw_text)
    sparse: List[int] = []
    for blk in blocks:
        m_p = re.search(r"PAGE\s+(\d+)", blk)
        if not m_p:
            continue
        p0 = max(0, int(m_p.group(1)) - 1)
        body = blk.split("\n", 1)[1] if "\n" in blk else ""
        ascii_chars = len(re.findall(r"[A-Za-z0-9]", body))
        marathi_chars = len(re.findall(r"[\u0900-\u097F]", body))
        is_key_sched = bool(re.search(r"(?:index\s*ii|सूची|schedule\s+of\s+payment|receipt|challan|echallan|mtr\s*form|goshwara|defacement|suchi|पावती|गोशवारा)", body, re.I))
        if ascii_chars < 180 or marathi_chars > 40 or (is_key_sched and len(re.findall(r"\d{4,}", body)) == 0) or re.search(r"(?:mtr\s*form|echallan|defacement|goshwara|0?030046401)", body, re.I):
            if not total_pages or p0 < total_pages:
                sparse.append(p0)
    return sparse


def _render_key_pdf_pages_b64(
    pdf_path: str,
    max_images: int = 5,
    raw_text: str = "",
) -> List[str]:
    """Render first 2 + last registration page + highest-priority sparse/Marathi/schedule PDF pages to PNG base64."""
    if not pdf_path or not os.path.exists(pdf_path):
        return []
    images_b64: List[str] = []
    try:
        import pymupdf

        with pymupdf.open(pdf_path) as doc:
            n = len(doc)
            if n == 0:
                return []
            chosen: List[int] = [0]
            if n >= 2:
                chosen.append(1)
            if n >= 4 and (n - 1) not in chosen:
                chosen.append(n - 1)
            for sp_idx in _detect_sparse_or_marathi_page_indices(raw_text, total_pages=n):
                if sp_idx not in chosen:
                    chosen.append(sp_idx)
                if len(chosen) >= max_images:
                    break
            for idx in chosen[:max_images]:
                pix = doc[idx].get_pixmap(matrix=pymupdf.Matrix(1.6, 1.6), alpha=False)
                images_b64.append(base64.b64encode(pix.tobytes("png")).decode("ascii"))
    except Exception:
        return []
    return images_b64


def extract_scan_image_with_anthropic(
    img_path: str,
    fallback_ocr_text: str = "",
    settings: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Use Anthropic Claude Vision to read blurry, handwritten, or Marathi scanned PNG/JPG legal attachments."""
    cfg = settings or load_api_settings()
    api_key = (cfg.get("anthropic_api_key") or "").strip()
    if not api_key or not cfg.get("anthropic_enabled", True) or not cfg.get("anthropic_vision_enabled", True):
        return {"used": False}
    if not img_path or not os.path.exists(img_path):
        return {"used": False}

    ext = os.path.splitext(img_path)[1].lower()
    media_type = "image/jpeg" if ext in (".jpg", ".jpeg") else "image/png"
    try:
        with open(img_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("ascii")
    except Exception as exc:
        return {"used": False, "error": str(exc)}

    model = (cfg.get("anthropic_model") or _DEFAULT_ANTHROPIC_MODEL).strip()
    sys_prompt = (
        "You are an expert Maharashtra Legal Title Reader for scanned English & Marathi property records "
        "(Index-II / सूची क्र. २, GRAS e-Challan, 7/12 Extract, CC/OC Letters, Share Certificates, Receipts). "
        "Extract clean text and structured fields faithfully. Return strictly ONE JSON object."
    )
    usr_prompt = (
        f"Local OCR baseline:\n{(fallback_ocr_text or '')[:1200]}\n\n"
        "Return strict JSON:\n"
        '{"doc_type": str, "doc_no": str, "sro": str, "parties": [str], "flat_no": str, '
        '"consideration": float, "stamp_duty": float, "grn": str, "oc_date": str, '
        '"extracted_text": str, "confidence_pct": int}'
    )
    try:
        out, usage_meta = _call_anthropic_json(
            api_key,
            model,
            sys_prompt,
            [
                {"type": "image", "source": {"type": "base64", "media_type": media_type, "data": b64}},
                {"type": "text", "text": usr_prompt},
            ],
            max_tokens=1600,
        )
    except Exception as exc:
        return {"used": False, "error": str(exc)}

    if not out:
        return {"used": False, "usage": usage_meta}
    return {
        "used": True,
        "doc_type": str(out.get("doc_type") or ""),
        "doc_no": str(out.get("doc_no") or ""),
        "sro": str(out.get("sro") or ""),
        "parties": out.get("parties") or [],
        "flat_no": str(out.get("flat_no") or ""),
        "consideration": float(out.get("consideration") or 0.0),
        "stamp_duty": float(out.get("stamp_duty") or 0.0),
        "grn": str(out.get("grn") or ""),
        "oc_date": str(out.get("oc_date") or ""),
        "extracted_text": str(out.get("extracted_text") or ""),
        "confidence_pct": int(out.get("confidence_pct") or 90),
        "usage": usage_meta,
    }


def _provider_model_and_key(cfg: Dict[str, Any], provider: str) -> Tuple[str, str]:
    """Return (api_key, model) for one of 'anthropic', 'openai', or 'gemini'."""
    if provider == "openai":
        return (
            (cfg.get("openai_api_key") or "").strip(),
            (cfg.get("openai_model") or _DEFAULT_OPENAI_MODEL).strip() or _DEFAULT_OPENAI_MODEL,
        )
    if provider == "gemini":
        return (
            (cfg.get("gemini_api_key") or "").strip(),
            (cfg.get("gemini_model") or _DEFAULT_GEMINI_MODEL).strip() or _DEFAULT_GEMINI_MODEL,
        )
    return (
        (cfg.get("anthropic_api_key") or "").strip(),
        (cfg.get("anthropic_model") or _DEFAULT_ANTHROPIC_MODEL).strip() or _DEFAULT_ANTHROPIC_MODEL,
    )


def _is_provider_enabled(cfg: Dict[str, Any], provider: str, require_vision: bool = False) -> bool:
    """Return True if the given provider has a key configured and is enabled for the requested mode."""
    key, _ = _provider_model_and_key(cfg, provider)
    if not key:
        return False
    enabled_flag = cfg.get(f"{provider}_enabled")
    if enabled_flag is not None and not bool(enabled_flag):
        return False
    if require_vision:
        vis_flag = cfg.get(f"{provider}_vision_enabled")
        if vis_flag is not None and not bool(vis_flag):
            return False
    return True


def _resolve_ai_providers(
    cfg: Dict[str, Any],
    task: str = "extract",
    require_vision: bool = False,
    provider_override: Optional[str] = None,
    strict_provider: bool = False,
) -> List[str]:
    """Return ordered list of eligible AI providers ('anthropic', 'openai', 'gemini') for a task."""
    default_order = ("gemini", "openai", "anthropic") if task == "review" else ("anthropic", "openai", "gemini")
    pref = (
        provider_override
        or cfg.get("ai_review_provider" if task == "review" else "ai_extract_provider")
        or "auto"
    ).strip().lower()

    if strict_provider and pref in _VALID_AI_PROVIDERS:
        return [pref] if _is_provider_enabled(cfg, pref, require_vision=require_vision) else []

    ordered: List[str] = []
    if pref in _VALID_AI_PROVIDERS and _is_provider_enabled(cfg, pref, require_vision=require_vision):
        ordered.append(pref)
    for cand in default_order:
        if cand not in ordered and _is_provider_enabled(cfg, cand, require_vision=require_vision):
            ordered.append(cand)
    return ordered


def _call_anthropic_json(
    api_key: str,
    model: str,
    system_prompt: str,
    user_content: List[Dict[str, Any]],
    max_tokens: int = 2400,
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Invoke Anthropic Messages API over HTTPS and return (json_dict, usage_meta)."""
    headers = {
        "x-api-key": api_key,
        "anthropic-version": "2023-06-01",
        "content-type": "application/json",
    }
    payload = {
        "model": model,
        "max_tokens": max_tokens,
        "temperature": 0,
        "system": system_prompt,
        "messages": [{"role": "user", "content": user_content}],
    }
    resp = requests.post("https://api.anthropic.com/v1/messages", headers=headers, json=payload, timeout=55)
    if resp.status_code >= 400:
        raise RuntimeError(_sanitize_secret(f"Anthropic HTTP {resp.status_code}: {resp.text[:220]}", api_key))
    body = resp.json()
    text_blocks = [
        b.get("text", "")
        for b in (body.get("content") or [])
        if isinstance(b, dict) and b.get("type") == "text"
    ]
    joined_txt = "\n".join(text_blocks)
    parsed = _extract_json_object(joined_txt)
    usage = body.get("usage") or {}
    in_tok = int(usage.get("input_tokens") or 0)
    out_tok = int(usage.get("output_tokens") or 0)
    in_rate, out_rate = _ANTHROPIC_PRICING_PER_MTOK.get(model, (3.0, 15.0))
    est_usd = round((in_tok / 1_000_000.0) * in_rate + (out_tok / 1_000_000.0) * out_rate, 4)
    return parsed, {
        "provider": "anthropic",
        "model": model,
        "input_tokens": in_tok,
        "output_tokens": out_tok,
        "estimated_usd": est_usd,
    }


def _call_openai_json(
    api_key: str,
    model: str,
    system_prompt: str,
    prompt_text: str,
    images: Optional[List[Tuple[str, str]]] = None,
    max_tokens: int = 2400,
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Invoke OpenAI ChatGPT Chat Completions API over HTTPS and return (json_dict, usage_meta)."""
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }
    if images:
        user_msg: Any = [{"type": "text", "text": prompt_text}]
        for media_type, b64 in images:
            user_msg.append({"type": "image_url", "image_url": {"url": f"data:{media_type};base64,{b64}"}})
    else:
        user_msg = prompt_text

    payload: Dict[str, Any] = {
        "model": model,
        "temperature": 0,
        "max_tokens": max_tokens,
        "response_format": {"type": "json_object"},
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_msg},
        ],
    }
    resp = requests.post("https://api.openai.com/v1/chat/completions", headers=headers, json=payload, timeout=55)
    if resp.status_code == 400:
        low_err = (resp.text or "").lower()
        retried = False
        if "max_completion_tokens" in low_err:
            payload.pop("max_tokens", None)
            payload["max_completion_tokens"] = max_tokens
            retried = True
        if "response_format" in low_err:
            payload.pop("response_format", None)
            retried = True
        if "temperature" in low_err:
            payload.pop("temperature", None)
            retried = True
        if retried:
            resp = requests.post("https://api.openai.com/v1/chat/completions", headers=headers, json=payload, timeout=55)
    if resp.status_code >= 400:
        raise RuntimeError(_sanitize_secret(f"OpenAI HTTP {resp.status_code}: {resp.text[:220]}", api_key))
    body = resp.json()
    choices = body.get("choices") or []
    content_txt = ""
    if choices and isinstance(choices[0], dict):
        msg = choices[0].get("message") or {}
        content_txt = str(msg.get("content") or "")
    parsed = _extract_json_object(content_txt)
    usage = body.get("usage") or {}
    in_tok = int(usage.get("prompt_tokens") or 0)
    out_tok = int(usage.get("completion_tokens") or 0)
    in_rate, out_rate = _OPENAI_PRICING_PER_MTOK.get(model, (2.5, 10.0))
    est_usd = round((in_tok / 1_000_000.0) * in_rate + (out_tok / 1_000_000.0) * out_rate, 4)
    return parsed, {
        "provider": "openai",
        "model": model,
        "input_tokens": in_tok,
        "output_tokens": out_tok,
        "estimated_usd": est_usd,
    }


def _call_gemini_json(
    api_key: str,
    model: str,
    system_prompt: str,
    prompt_text: str,
    images: Optional[List[Tuple[str, str]]] = None,
    max_tokens: int = 2400,
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Invoke Google Gemini generateContent API over HTTPS and return (json_dict, usage_meta)."""
    headers = {
        "x-goog-api-key": api_key,
        "Content-Type": "application/json",
    }
    parts: List[Dict[str, Any]] = []
    for media_type, b64 in (images or []):
        parts.append({"inline_data": {"mime_type": media_type, "data": b64}})
    parts.append({"text": prompt_text})

    payload: Dict[str, Any] = {
        "system_instruction": {"parts": [{"text": system_prompt}]},
        "contents": [{"role": "user", "parts": parts}],
        "generationConfig": {
            "temperature": 0,
            "maxOutputTokens": max_tokens,
            "responseMimeType": "application/json",
        },
    }
    endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    resp = requests.post(endpoint, headers=headers, json=payload, timeout=55)
    if resp.status_code == 400 and "responseMimeType" in (resp.text or ""):
        payload["generationConfig"].pop("responseMimeType", None)
        resp = requests.post(endpoint, headers=headers, json=payload, timeout=55)
    if resp.status_code >= 400:
        raise RuntimeError(_sanitize_secret(f"Gemini HTTP {resp.status_code}: {resp.text[:220]}", api_key))
    body = resp.json()
    cands = body.get("candidates") or []
    txt_chunks: List[str] = []
    if cands and isinstance(cands[0], dict):
        content_obj = cands[0].get("content") or {}
        for part in (content_obj.get("parts") or []):
            if isinstance(part, dict) and part.get("text"):
                txt_chunks.append(str(part["text"]))
    parsed = _extract_json_object("\n".join(txt_chunks))
    usage = body.get("usageMetadata") or {}
    in_tok = int(usage.get("promptTokenCount") or 0)
    out_tok = int(usage.get("candidatesTokenCount") or 0)
    in_rate, out_rate = _GEMINI_PRICING_PER_MTOK.get(model, (0.3, 2.5))
    est_usd = round((in_tok / 1_000_000.0) * in_rate + (out_tok / 1_000_000.0) * out_rate, 4)
    return parsed, {
        "provider": "gemini",
        "model": model,
        "input_tokens": in_tok,
        "output_tokens": out_tok,
        "estimated_usd": est_usd,
    }


def _call_ai_for_task(
    cfg: Dict[str, Any],
    task: str,
    system_prompt: str,
    prompt_text: str,
    images: Optional[List[Tuple[str, str]]] = None,
    max_tokens: int = 2400,
    require_vision: bool = False,
    provider_override: Optional[str] = None,
    strict_provider: bool = False,
) -> Tuple[str, str, Dict[str, Any], Dict[str, Any]]:
    """Run JSON completion against resolved provider list with automatic failover across enabled keys."""
    providers = _resolve_ai_providers(
        cfg,
        task=task,
        require_vision=require_vision,
        provider_override=provider_override,
        strict_provider=strict_provider,
    )
    if not providers:
        label = _PROVIDER_LABELS.get((provider_override or "").lower(), "AI API")
        raise RuntimeError(f"{label} key not configured or disabled")

    errors: List[str] = []
    for prov in providers:
        key, model = _provider_model_and_key(cfg, prov)
        try:
            if prov == "anthropic":
                user_content: List[Dict[str, Any]] = [
                    {"type": "image", "source": {"type": "base64", "media_type": mt, "data": b64}}
                    for mt, b64 in (images or [])
                ]
                user_content.append({"type": "text", "text": prompt_text})
                out_json, usage_meta = _call_anthropic_json(key, model, system_prompt, user_content, max_tokens=max_tokens)
            elif prov == "openai":
                out_json, usage_meta = _call_openai_json(key, model, system_prompt, prompt_text, images=images, max_tokens=max_tokens)
            elif prov == "gemini":
                out_json, usage_meta = _call_gemini_json(key, model, system_prompt, prompt_text, images=images, max_tokens=max_tokens)
            else:
                continue
            usage_meta = dict(usage_meta or {})
            usage_meta.setdefault("provider", prov)
            usage_meta.setdefault("model", model)
            if out_json:
                return prov, model, out_json, usage_meta
            errors.append(f"{_PROVIDER_LABELS.get(prov, prov)} returned empty JSON")
        except Exception as exc:
            errors.append(_sanitize_secret(str(exc), key))
    raise RuntimeError(" | ".join(errors) if errors else "No enabled AI provider succeeded")


def extract_scan_image_with_ai(
    img_path: str,
    fallback_ocr_text: str = "",
    settings: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Use active Vision-capable LLM (Claude / ChatGPT / Gemini) to read blurry/handwritten/Marathi PNG/JPG scans."""
    cfg = settings or load_api_settings()
    eligible = _resolve_ai_providers(cfg, task="extract", require_vision=True)
    if not eligible:
        return {"used": False}
    if not img_path or not os.path.exists(img_path):
        return {"used": False}

    ext = os.path.splitext(img_path)[1].lower()
    media_type = "image/jpeg" if ext in (".jpg", ".jpeg") else "image/png"
    try:
        with open(img_path, "rb") as f:
            raw_bytes = f.read()
        b64 = base64.b64encode(raw_bytes).decode("ascii")
    except Exception as exc:
        return {"used": False, "error": str(exc)}

    img_sig = hashlib.sha256(raw_bytes).hexdigest()[:24]
    prov_sig = f"{eligible[0]}:{_provider_model_and_key(cfg, eligible[0])[1]}"
    c_key = f"img_vis:{img_sig}:{prov_sig}"
    cached_res = _read_ai_cache(c_key, max_age_sec=14 * 86400, settings_arg=settings)
    if cached_res and cached_res.get("used"):
        record_efficiency_event("cache_hit", settings_arg=settings)
        cached_res["cached"] = True
        return cached_res

    sys_prompt = (
        "You are an expert Maharashtra Legal Title Reader for scanned English & Marathi property records "
        "(Index-II / सूची क्र. २, GRAS e-Challan, 7/12 Extract, CC/OC Letters, Share Certificates, Receipts). "
        "Extract clean text and structured fields faithfully. Return strictly ONE JSON object."
    )
    usr_prompt = (
        f"Local OCR baseline:\n{(fallback_ocr_text or '')[:1200]}\n\n"
        "Return strict JSON:\n"
        '{"doc_type": str, "doc_no": str, "sro": str, "parties": [str], "flat_no": str, '
        '"consideration": float, "stamp_duty": float, "grn": str, "oc_date": str, '
        '"extracted_text": str, "confidence_pct": int}'
    )
    try:
        prov, model_used, out, usage_meta = _call_ai_for_task(
            cfg,
            task="extract",
            system_prompt=sys_prompt,
            prompt_text=usr_prompt,
            images=[(media_type, b64)],
            max_tokens=1600,
            require_vision=True,
        )
    except Exception as exc:
        return {"used": False, "error": str(exc)}

    if not out:
        return {"used": False, "usage": usage_meta}
    record_efficiency_event(
        "paid_call",
        provider=prov,
        usd=float((usage_meta or {}).get("estimated_usd") or 0.0),
        tokens_in=int((usage_meta or {}).get("input_tokens") or 0),
        tokens_out=int((usage_meta or {}).get("output_tokens") or 0),
        settings_arg=settings,
    )
    res_obj = {
        "used": True,
        "provider": _PROVIDER_LABELS.get(prov, prov),
        "model": model_used,
        "doc_type": str(out.get("doc_type") or ""),
        "doc_no": str(out.get("doc_no") or ""),
        "sro": str(out.get("sro") or ""),
        "parties": out.get("parties") or [],
        "flat_no": str(out.get("flat_no") or ""),
        "consideration": float(out.get("consideration") or 0.0),
        "stamp_duty": float(out.get("stamp_duty") or 0.0),
        "grn": str(out.get("grn") or ""),
        "oc_date": str(out.get("oc_date") or ""),
        "extracted_text": str(out.get("extracted_text") or ""),
        "confidence_pct": int(out.get("confidence_pct") or 90),
        "usage": usage_meta,
    }
    _write_ai_cache(c_key, res_obj, settings_arg=settings)
    return res_obj


def extract_scan_image_with_anthropic(
    img_path: str,
    fallback_ocr_text: str = "",
    settings: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Backwards-compatible entry point delegating to `extract_scan_image_with_ai`."""
    return extract_scan_image_with_ai(img_path, fallback_ocr_text=fallback_ocr_text, settings=settings)


def _assess_free_extraction_completeness(parsed: Dict[str, Any], raw_text: str) -> List[str]:
    """Return list of critical fields still missing/weak after Free OCR + Regex extraction."""
    def _has(v: Any) -> bool:
        return isinstance(v, str) and bool(v.strip()) and v.strip().lower() not in ("not detected", "n/a", "na", "unknown", "none")

    missing: List[str] = []
    if not _has(parsed.get("flat_no")) and not _has(parsed.get("plot_no")):
        missing.append("flat_no")
    if not _has(parsed.get("building_name")) and not _has(parsed.get("society_name")):
        missing.append("building_name")
    if not _has(parsed.get("doc_no")):
        missing.append("doc_no")
    if not _has(parsed.get("registration_date")):
        missing.append("registration_date")
    if float(parsed.get("consideration") or 0.0) <= 0:
        missing.append("consideration")
    if float(parsed.get("stamp_duty") or 0.0) <= 0:
        missing.append("stamp_duty")
    if not _has(parsed.get("gras_grn")) and re.search(r"(?:challan|echallan|mtr\s*form|grn|receipt|पावती|defacement)", raw_text or "", re.I):
        missing.append("gras_grn")
    if not parsed.get("purchasers_list"):
        missing.append("purchasers_list")
    if not _has(parsed.get("promoter_name")):
        missing.append("promoter_name")
    if len((raw_text or "").strip()) < 2200:
        missing.append("sparse_text")
    return missing


def _apply_ai_extract_to_parsed(parsed: Dict[str, Any], ai_out: Dict[str, Any]) -> Tuple[List[str], List[Dict[str, Any]]]:
    """Apply validated AI extraction repairs onto `parsed` in-place cleanly and return (repairs, ai_findings)."""
    repairs: List[str] = []

    def _is_good_str(v: Any) -> bool:
        return isinstance(v, str) and bool(v.strip()) and v.strip().lower() not in ("not detected", "n/a", "na", "unknown", "none")

    str_fields = (
        "flat_no", "floor", "building_name", "society_name", "plot_no", "sector_no",
        "node_village", "taluka", "district", "sub_registrar", "doc_no", "registration_date",
        "gras_grn", "gras_bank", "rera_no", "promoter_name", "promoter_pan",
    )
    for k in str_fields:
        nv = ai_out.get(k)
        if _is_good_str(nv):
            cur = str(parsed.get(k) or "").strip()
            if not _is_good_str(cur) or k in ("building_name", "society_name", "sub_registrar", "promoter_name"):
                if cur != nv.strip():
                    parsed[k] = nv.strip()
                    repairs.append(k)

    for num_k in ("carpet_area_sqmt", "consideration", "market_value", "stamp_duty", "registration_fee"):
        try:
            fval = float(ai_out.get(num_k) or 0.0)
        except Exception:
            fval = 0.0
        if fval > 0 and float(parsed.get(num_k) or 0.0) <= 0:
            parsed[num_k] = fval
            repairs.append(num_k)
            if num_k == "carpet_area_sqmt":
                parsed["carpet_area_sqft"] = round(fval * 10.7639, 2)

    ai_findings = list(ai_out.get("findings") or [])
    try:
        pay_tot = float(ai_out.get("payment_receipts_total") or 0.0)
        cons_tot = float(parsed.get("consideration") or 0.0)
        if pay_tot > 0 and cons_tot > 0:
            parsed["payment_receipts_total"] = pay_tot
            diff_p = cons_tot - pay_tot
            if diff_p > max(50000.0, cons_tot * 0.05):
                ai_findings.append({
                    "severity": "MEDIUM",
                    "category": "Payment Schedule Reconciliation",
                    "title": "Balance Consideration / Unpaid Receipt Portion",
                    "description": f"Agreement consideration Rs. {cons_tot:,.0f} vs recorded schedule/receipts Rs. {pay_tot:,.0f} (balance/loan portion Rs. {diff_p:,.0f} — verify Seller NOC/receipt upon disbursement).",
                })
    except Exception:
        pass

    for list_k in ("purchasers_list", "vendors_list"):
        nlist = [str(x).strip() for x in (ai_out.get(list_k) or []) if _is_good_str(x)]
        if nlist and (not parsed.get(list_k) or len(nlist) > len(parsed.get(list_k) or [])):
            parsed[list_k] = nlist
            repairs.append(list_k)

    if parsed.get("purchasers_list"):
        parsed["purchaser_1"] = parsed["purchasers_list"][0]
        if len(parsed["purchasers_list"]) > 1:
            parsed["purchaser_2"] = parsed["purchasers_list"][1]

    return repairs, ai_findings


def enhance_parsed_with_ai(
    pdf_path: str,
    raw_text: str,
    parsed: Dict[str, Any],
    total_pages: int = 0,
    settings: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Free-First + High-Accuracy AI Legal Extractor:
    - Always lets zero-cost PyMuPDF/Windows OCR & Regex extract everything first.
    - Respects `ai_efficiency_mode` ('smart' default, 'gaps_only', or 'full') to skip unneeded Vision
      and compact prompt excerpts when free extraction already succeeded, while targeting Vision &
      deep scrutiny strictly where accuracy gaps exist.
    - Caches results by content SHA-256 so repeated reloads / Step 14 rebuilds cost $0.
    """
    cfg = settings or load_api_settings()
    eligible = _resolve_ai_providers(cfg, task="extract", require_vision=False)
    if not eligible:
        return {"used": False, "reason": "No AI API key (Claude / ChatGPT / Gemini) configured"}

    eff_mode = str(cfg.get("ai_efficiency_mode") or "smart").strip().lower()
    if eff_mode not in _VALID_EFFICIENCY_MODES:
        eff_mode = "smart"

    missing_critical = _assess_free_extraction_completeness(parsed, raw_text)
    if eff_mode == "gaps_only" and not missing_critical:
        record_efficiency_event("skipped_free", vision_saved=5, settings_arg=settings)
        return {
            "used": False,
            "skipped_free": True,
            "efficiency_mode": eff_mode,
            "reason": "Covered 100% by Free OCR & Regex (gaps_only mode saved Pass 1 tokens)",
        }

    # Budget excerpt & Vision aggressively when free extraction already got core facts
    if eff_mode == "full":
        max_chars = 34000
    elif missing_critical:
        max_chars = 30000
    else:
        max_chars = 14000
    excerpt = _select_high_signal_excerpt(raw_text, max_chars=max_chars)

    sparse_pages = _detect_sparse_or_marathi_page_indices(raw_text, total_pages=total_pages)
    has_vision_ai = bool(_resolve_ai_providers(cfg, task="extract", require_vision=True))
    missing_for_vision = (
        len((raw_text or "").strip()) < 2200
        or float(parsed.get("consideration") or 0) <= 0
        or parsed.get("doc_no") in ("", "Not Detected", None)
        or not parsed.get("purchasers_list")
        or parsed.get("flat_no") in ("", "Not Detected", None)
        or (
            parsed.get("gras_grn") in ("", "Not Detected", None)
            and bool(re.search(r"(?:challan|echallan|mtr\s*form|grn|receipt|पावती|defacement)", raw_text or "", re.I))
        )
    )
    if eff_mode == "full":
        needs_vision = has_vision_ai and (missing_for_vision or bool(sparse_pages))
        max_imgs = 5
    else:
        # In smart & gaps_only, never burn costly Vision tokens if core fields are already cleanly read for free
        needs_vision = has_vision_ai and missing_for_vision
        max_imgs = 3

    vision_saved_cnt = 0
    if eff_mode != "full" and bool(sparse_pages) and not missing_for_vision:
        vision_saved_cnt = min(5, len(sparse_pages))

    seed_summary = {
        "flat_no": parsed.get("flat_no"),
        "floor": parsed.get("floor"),
        "building_name": parsed.get("building_name"),
        "society_name": parsed.get("society_name"),
        "plot_no": parsed.get("plot_no"),
        "sector_no": parsed.get("sector_no"),
        "node_village": parsed.get("node_village"),
        "taluka": parsed.get("taluka"),
        "district": parsed.get("district"),
        "sub_registrar": parsed.get("sub_registrar"),
        "carpet_area_sqmt": parsed.get("carpet_area_sqmt"),
        "doc_no": parsed.get("doc_no"),
        "registration_date": parsed.get("registration_date"),
        "gras_grn": parsed.get("gras_grn"),
        "gras_bank": parsed.get("gras_bank"),
        "consideration": parsed.get("consideration"),
        "stamp_duty": parsed.get("stamp_duty"),
        "registration_fee": parsed.get("registration_fee"),
        "rera_no": parsed.get("rera_no"),
        "promoter_name": parsed.get("promoter_name"),
        "purchasers_list": parsed.get("purchasers_list"),
        "vendors_list": parsed.get("vendors_list"),
    }

    prov_sig = f"{eligible[0]}:{_provider_model_and_key(cfg, eligible[0])[1]}"
    cache_payload_raw = f"{eff_mode}|{int(needs_vision)}|{prov_sig}|{json.dumps(seed_summary, sort_keys=True, ensure_ascii=False)}|{excerpt}"
    c_key = f"extract:{hashlib.sha256(cache_payload_raw.encode('utf-8', 'ignore')).hexdigest()[:28]}"
    cached_entry = _read_ai_cache(c_key, max_age_sec=14 * 86400, settings_arg=settings)
    if cached_entry and isinstance(cached_entry.get("ai_out"), dict):
        repairs, ai_findings = _apply_ai_extract_to_parsed(parsed, cached_entry["ai_out"])
        record_efficiency_event("cache_hit", vision_saved=vision_saved_cnt, settings_arg=settings)
        return {
            "used": True,
            "cached": True,
            "efficiency_mode": eff_mode,
            "provider": cached_entry.get("provider") or _PROVIDER_LABELS.get(eligible[0], eligible[0]),
            "vision_used": bool(cached_entry.get("vision_used")),
            "model": cached_entry.get("model") or _provider_model_and_key(cfg, eligible[0])[1],
            "confidence_pct": int(cached_entry["ai_out"].get("confidence_pct") or 92),
            "repairs_applied": repairs,
            "ai_devolution_chain": cached_entry["ai_out"].get("devolution_chain") or [],
            "ai_findings": ai_findings,
            "notes": str(cached_entry["ai_out"].get("notes") or ""),
            "usage": {"model": cached_entry.get("model"), "input_tokens": 0, "output_tokens": 0, "estimated_usd": 0.0, "cached": True},
        }

    img_tuples: List[Tuple[str, str]] = []
    if needs_vision and pdf_path:
        for b64 in _render_key_pdf_pages_b64(pdf_path, max_images=max_imgs, raw_text=raw_text):
            img_tuples.append(("image/png", b64))

    system_prompt = (
        "You are a senior Maharashtra High Court Real Estate Advocate & SBI Title Investigation Specialist. "
        "Verify and accurately extract property, registration, party, payment, and chain-of-title facts from the supplied "
        "Maharashtra sale agreement / conveyancing dossier. Repair obvious OCR errors (e.g., '80.00.000' -> 8000000), "
        "distinguish Purchasers vs Vendors/Promoters, distinguish Carpet Area vs Built-up Area, verify GRN / Document No., "
        "and check chain-of-title continuity (e.g. CIDCO Lease -> Builder -> Tripartite Agreement or Prior Chain Link Deeds) "
        "so genuine missing link deeds or payment gaps are flagged in 'findings'. "
        "Respond strictly with ONE valid JSON object — no prose outside JSON."
    )
    focus_hint = (
        f"PRIORITY MISSING/UNCERTAIN FIELDS TO RECOVER: {', '.join(missing_critical)}.\n"
        if missing_critical
        else "All core regex fields are populated; verify them against excerpt, detect payment/chain gaps, and avoid redundant guesses.\n"
    )
    instruction_text = (
        f"Total PDF pages: {total_pages}. {focus_hint}Regex-extracted baseline:\n{json.dumps(seed_summary, ensure_ascii=False)}\n\n"
        "Return strict JSON with keys:\n"
        "{\n"
        '  "flat_no": str, "floor": str, "building_name": str, "society_name": str,\n'
        '  "plot_no": str, "sector_no": str, "node_village": str, "taluka": str, "district": str, "sub_registrar": str,\n'
        '  "carpet_area_sqmt": float, "doc_no": str, "registration_date": str (DD/MM/YYYY),\n'
        '  "gras_grn": str, "gras_bank": str, "rera_no": str,\n'
        '  "consideration": float, "market_value": float, "stamp_duty": float, "registration_fee": float,\n'
        '  "payment_receipts_total": float (sum of cheques/RTGS/NEFT payments recorded in payment schedule or receipts; 0 if unclear),\n'
        '  "promoter_name": str, "promoter_pan": str,\n'
        '  "purchasers_list": [str], "vendors_list": [str],\n'
        '  "devolution_chain": [{"stage": int, "date": str, "doc_no": str, "title": str, "description": str}],\n'
        '  "findings": [{"severity": "HIGH|MEDIUM|INFO", "category": str, "title": str, "description": str}],\n'
        '  "confidence_pct": int,\n'
        '  "notes": str\n'
        "}\n\n"
        f"Document text excerpt:\n{excerpt}"
    )

    try:
        prov, model_used, ai_out, usage_meta = _call_ai_for_task(
            cfg,
            task="extract",
            system_prompt=system_prompt,
            prompt_text=instruction_text,
            images=img_tuples,
            max_tokens=2600,
            require_vision=bool(img_tuples),
        )
    except Exception as exc:
        return {"used": False, "error": str(exc)}

    if not ai_out:
        return {"used": False, "error": "AI returned empty JSON", "usage": usage_meta}

    record_efficiency_event(
        "paid_call",
        provider=prov,
        usd=float((usage_meta or {}).get("estimated_usd") or 0.0),
        tokens_in=int((usage_meta or {}).get("input_tokens") or 0),
        tokens_out=int((usage_meta or {}).get("output_tokens") or 0),
        vision_saved=vision_saved_cnt,
        settings_arg=settings,
    )
    prov_label = _PROVIDER_LABELS.get(prov, prov)
    _write_ai_cache(
        c_key,
        {"provider": prov_label, "model": model_used, "vision_used": bool(img_tuples), "ai_out": ai_out},
        settings_arg=settings,
    )

    repairs, ai_findings = _apply_ai_extract_to_parsed(parsed, ai_out)
    return {
        "used": True,
        "cached": False,
        "efficiency_mode": eff_mode,
        "provider": prov_label,
        "vision_used": bool(img_tuples),
        "model": model_used,
        "confidence_pct": int(ai_out.get("confidence_pct") or 92),
        "repairs_applied": repairs,
        "ai_devolution_chain": ai_out.get("devolution_chain") or [],
        "ai_findings": ai_findings,
        "notes": str(ai_out.get("notes") or ""),
        "usage": usage_meta,
    }


def enhance_parsed_with_anthropic(
    pdf_path: str,
    raw_text: str,
    parsed: Dict[str, Any],
    total_pages: int = 0,
    settings: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Backwards-compatible entry point delegating to `enhance_parsed_with_ai`."""
    return enhance_parsed_with_ai(pdf_path, raw_text, parsed, total_pages=total_pages, settings=settings)


_REVIEW_CHECK_NAMES: Dict[str, str] = {
    "anthropic": "Anthropic Claude AI Legal Cross-Audit",
    "openai": "OpenAI ChatGPT AI Draft Review & Cross-Audit",
    "gemini": "Google Gemini AI Draft Review & Cross-Audit",
}
_REVIEW_SOURCES: Dict[str, str] = {
    "anthropic": "api.anthropic.com",
    "openai": "api.openai.com",
    "gemini": "generativelanguage.googleapis.com",
}


def _apply_review_updates_to_data(
    data: TitleInvestigationData,
    prov: str,
    model_used: str,
    qa_out: Dict[str, Any],
    usage_meta: Dict[str, Any],
    apply_draft_updates: bool,
    cached: bool = False,
) -> Dict[str, Any]:
    """Build VerificationCheck/AuditFindings & apply draft refinements onto `data` cleanly."""
    verdict = str(qa_out.get("verdict") or "VERIFIED").upper()
    if verdict not in ("VERIFIED", "WARNING", "DISCREPANCY"):
        verdict = "VERIFIED"
    score = int(qa_out.get("accuracy_score") or 95)
    summary = str(qa_out.get("summary") or "Cross-audit and draft review completed across deed & live portal extracts.")
    cost_str = "cached $0.0000" if cached else f"${float((usage_meta or {}).get('estimated_usd') or 0.0):.4f}"
    prov_label = _PROVIDER_LABELS.get(prov, prov)
    chk = VerificationCheck(
        check_name=_REVIEW_CHECK_NAMES.get(prov, f"{prov_label} AI Draft Review & Cross-Audit"),
        source=f"{_REVIEW_SOURCES.get(prov, 'AI API')} ({model_used})",
        status=verdict,
        details=f"Accuracy Score: {score}/100 ({cost_str}). {summary}",
    )

    extra_findings: List[AuditFinding] = []
    for item in (qa_out.get("new_discrepancies") or []):
        if isinstance(item, dict) and item.get("title"):
            extra_findings.append(
                AuditFinding(
                    severity=str(item.get("severity") or "MEDIUM").upper(),
                    category=str(item.get("category") or "AI Legal Cross-Audit"),
                    title=str(item["title"]),
                    description=str(item.get("description") or item["title"]),
                    page_ref=f"{prov_label} QA Pass",
                )
            )

    flow_updated = False
    opinion_updated = False
    if apply_draft_updates:
        raw_flow = qa_out.get("polished_flow_of_title")
        if isinstance(raw_flow, list):
            clean_flow = [str(p).strip() for p in raw_flow if isinstance(p, str) and len(str(p).strip()) >= 25]
            if clean_flow:
                data.flow_of_title_paragraphs = clean_flow
                flow_updated = True

        fin_op = str(qa_out.get("final_title_opinion") or "").strip()
        if len(fin_op) >= 35:
            data.title_certificate_text = fin_op
            opinion_updated = True

        spec_conds = [str(s).strip() for s in (qa_out.get("special_conditions") or []) if isinstance(s, str) and len(str(s).strip()) >= 12]
        if spec_conds and not opinion_updated:
            cur_cert = (data.title_certificate_text or "").strip()
            cond_line = "Special Conditions: " + "; ".join(spec_conds[:4])
            if cond_line not in cur_cert:
                data.title_certificate_text = (cur_cert + "\n" + cond_line).strip()
                opinion_updated = True

        ref_missing = [str(m).strip() for m in (qa_out.get("missing_documents_refined") or []) if isinstance(m, str) and len(str(m).strip()) >= 4]
        if ref_missing:
            existing_low = {m.lower() for m in (data.missing_documents or [])}
            for item_m in ref_missing:
                if item_m.lower() not in existing_low:
                    data.missing_documents.append(item_m)
                    existing_low.add(item_m.lower())

    return {
        "used": True,
        "cached": cached,
        "provider": prov_label,
        "provider_key": prov,
        "model": model_used,
        "verdict": verdict,
        "score": score,
        "summary": summary,
        "check": chk,
        "findings": extra_findings,
        "flow_updated": flow_updated,
        "opinion_updated": opinion_updated,
        "usage": usage_meta,
    }


def review_and_finalize_draft_with_ai(
    data: TitleInvestigationData,
    settings: Optional[Dict[str, Any]] = None,
    provider_override: Optional[str] = None,
    strict_provider: bool = False,
    apply_draft_updates: bool = True,
    force_refresh: bool = False,
) -> Dict[str, Any]:
    """
    Review & finalize the complete Title Investigation draft using configured AI
    (Google Gemini, OpenAI ChatGPT, or Anthropic Claude). Performs cross-audit consistency
    checks AND optionally refines Flow of Title paragraphs, Final Title Opinion, Special
    Conditions, and Missing Documents before Word (.docx) / HTML generation.
    Caches responses by complete digest hash so identical case reviews cost $0.
    """
    cfg = settings or load_api_settings()
    eligible = _resolve_ai_providers(
        cfg,
        task="review",
        require_vision=False,
        provider_override=provider_override,
        strict_provider=strict_provider,
    )
    if not eligible:
        label = _PROVIDER_LABELS.get((provider_override or "").lower(), "AI Provider")
        return {
            "used": False,
            "check": None,
            "findings": [],
            "flow_updated": False,
            "opinion_updated": False,
            "error": f"{label} key not configured or disabled in AI & API Keys",
        }

    flow_seed = list(data.flow_of_title_paragraphs or []) or [
        st.description for st in (data.devolution_chain or [])
    ]
    non_ai_checks = [
        {"name": c.check_name, "status": c.status, "details": c.details[:200]}
        for c in (data.verification_checks or [])
        if "ai legal cross-audit" not in (c.check_name or "").lower()
        and "ai draft review" not in (c.check_name or "").lower()
    ]
    digest = {
        "purchasers": [p.name for p in data.purchasers],
        "promoter": data.promoter.name,
        "property": {
            "flat": data.property.flat_no,
            "building": data.society_name or data.property.building_name,
            "plot": data.property.plot_no,
            "sector": data.property.sector_no,
            "node": data.property.node_village,
            "taluka": data.property.taluka,
            "district": data.property.district,
            "carpet_sqmt": data.property.carpet_area_sqmt,
        },
        "registration": {
            "doc_no": data.registration.document_no,
            "date": data.registration.registration_date,
            "consideration": data.registration.consideration_amount,
            "stamp_duty": data.registration.stamp_duty_paid,
            "grn": data.registration.gras_challan_grn,
        },
        "checks": non_ai_checks,
        "live_igr_extracts": (data.live_igr_extracts or [])[:2],
        "existing_findings": [f.title for f in (data.audit_findings or [])],
        "current_flow_of_title": [p[:600] for p in flow_seed[:10]],
        "current_title_opinion": (data.title_certificate_text or "")[:1500],
        "missing_documents": list(data.missing_documents or []),
    }

    digest_str = json.dumps(digest, sort_keys=True, ensure_ascii=False)
    prov_sig = f"{eligible[0]}:{_provider_model_and_key(cfg, eligible[0])[1]}"
    c_key = f"review:{hashlib.sha256((prov_sig + '|' + str(int(apply_draft_updates)) + '|' + digest_str).encode('utf-8', 'ignore')).hexdigest()[:28]}"
    if not force_refresh:
        cached_rv = _read_ai_cache(c_key, max_age_sec=7 * 86400, settings_arg=settings)
        if cached_rv and isinstance(cached_rv.get("qa_out"), dict):
            record_efficiency_event("cache_hit", settings_arg=settings)
            return _apply_review_updates_to_data(
                data,
                cached_rv.get("prov") or eligible[0],
                cached_rv.get("model") or _provider_model_and_key(cfg, eligible[0])[1],
                cached_rv["qa_out"],
                {"provider": cached_rv.get("prov"), "model": cached_rv.get("model"), "input_tokens": 0, "output_tokens": 0, "estimated_usd": 0.0, "cached": True},
                apply_draft_updates=apply_draft_updates,
                cached=True,
            )

    sys_prompt = (
        "You are a senior SBI/LIC Panel Real Estate Advocate reviewing and finalizing a Bank Title Investigation Report draft. "
        "1) Cross-check consistency across property description, consideration, Stamp Duty, IGR Index-II extract, "
        "NOI/mortgage status, and RERA/CC/OC status. "
        "2) Review 'current_flow_of_title' and 'current_title_opinion' to refine legal clarity, grammar, and chronological precision "
        "WITHOUT changing, inventing, or dropping any Document No., date, flat/plot number, party name, or Rupee figure. "
        "If portals remain PENDING_CAPTCHA or discrepancies exist, explicitly reflect those conditions in 'final_title_opinion'. "
        "Respond strictly with one JSON object."
    )
    usr_prompt = (
        "Return strict JSON:\n"
        '{"verdict": "VERIFIED|WARNING|DISCREPANCY", "accuracy_score": int, '
        '"summary": str, "new_discrepancies": [{"severity":"HIGH|MEDIUM","category":str,"title":str,"description":str}], '
        '"polished_flow_of_title": [str], "final_title_opinion": str, '
        '"missing_documents_refined": [str], "special_conditions": [str]}\n\n'
        f"Case & Draft Digest:\n{json.dumps(digest, ensure_ascii=False)}"
    )

    try:
        prov, model_used, qa_out, usage_meta = _call_ai_for_task(
            cfg,
            task="review",
            system_prompt=sys_prompt,
            prompt_text=usr_prompt,
            images=None,
            max_tokens=1800,
            provider_override=provider_override,
            strict_provider=strict_provider,
        )
    except Exception as exc:
        first_p = eligible[0]
        _, first_m = _provider_model_and_key(cfg, first_p)
        chk = VerificationCheck(
            check_name=_REVIEW_CHECK_NAMES.get(first_p, "AI Draft Review & Cross-Audit"),
            source=f"{_REVIEW_SOURCES.get(first_p, 'AI API')} ({first_m})",
            status="WARNING",
            details=f"{_PROVIDER_LABELS.get(first_p, first_p)} QA request skipped ({str(exc)[:110]}).",
        )
        return {
            "used": False,
            "provider": _PROVIDER_LABELS.get(first_p, first_p),
            "model": first_m,
            "check": chk,
            "findings": [],
            "flow_updated": False,
            "opinion_updated": False,
            "error": str(exc),
        }

    record_efficiency_event(
        "paid_call",
        provider=prov,
        usd=float((usage_meta or {}).get("estimated_usd") or 0.0),
        tokens_in=int((usage_meta or {}).get("input_tokens") or 0),
        tokens_out=int((usage_meta or {}).get("output_tokens") or 0),
        settings_arg=settings,
    )
    _write_ai_cache(c_key, {"prov": prov, "model": model_used, "qa_out": qa_out}, settings_arg=settings)
    return _apply_review_updates_to_data(
        data, prov, model_used, qa_out, usage_meta, apply_draft_updates=apply_draft_updates, cached=False
    )


def audit_final_report_with_anthropic(
    data: TitleInvestigationData,
    settings: Optional[Dict[str, Any]] = None,
) -> Optional[Tuple[VerificationCheck, List[AuditFinding]]]:
    """
    Second-pass cross-audit & draft finalizing hook using active configured AI
    (Google Gemini, OpenAI ChatGPT, or Anthropic Claude). Preserves `(check, findings)` tuple API.
    """
    res = review_and_finalize_draft_with_ai(data, settings=settings, apply_draft_updates=True)
    chk = res.get("check")
    if chk is None:
        return None
    return chk, list(res.get("findings") or [])


def query_serper_litigation_news(data: TitleInvestigationData, settings: Optional[Dict[str, Any]] = None) -> Optional[VerificationCheck]:
    """Optional paid Google Serper search for builder/society litigation, NCLT, or RERA complaints (24h cached by project/promoter)."""
    cfg = settings or load_api_settings()
    key = (cfg.get("serper_api_key") or "").strip()
    if not key:
        return None
    terms = " ".join(
        t for t in (data.society_name or data.property.building_name, data.promoter.name, data.property.node_village)
        if t and t != "Not Detected"
    ).strip()
    if not terms:
        return None
    c_key = f"serper:{hashlib.sha256(terms.lower().encode('utf-8')).hexdigest()[:24]}"
    cached_s = _read_ai_cache(c_key, max_age_sec=86400, settings_arg=settings)
    if cached_s and isinstance(cached_s.get("check"), dict):
        record_efficiency_event("cache_hit", settings_arg=settings)
        return VerificationCheck(**cached_s["check"])
    try:
        r = requests.post(
            "https://google.serper.dev/search",
            headers={"X-API-KEY": key, "Content-Type": "application/json"},
            json={"q": f"{terms} RERA complaint OR NCLT OR fraud OR stay order", "gl": "in", "num": 5},
            timeout=12,
        )
        r.raise_for_status()
        org = r.json().get("organic") or []
        hits = [
            f"{item.get('title', '')[:65]} ({item.get('link', '')})"
            for item in org
            if any(k in f"{item.get('title', '')} {item.get('snippet', '')}".lower() for k in ("nclt", "fraud", "stay", "arrest", "default", "penalty", "complaint"))
        ]
        if hits:
            chk = VerificationCheck(
                check_name="Promoter Web Litigation & News Screening",
                source="google.serper.dev (Live Web Search)",
                status="WARNING",
                details=f"Found {len(hits)} adverse news/complaint hit(s): {'; '.join(hits[:2])}",
                evidence_url=org[0].get("link") if org else None,
            )
        else:
            chk = VerificationCheck(
                check_name="Promoter Web Litigation & News Screening",
                source="google.serper.dev (Live Web Search)",
                status="VERIFIED",
                details=f"Screened top Google results for '{terms}': No NCLT, stay order, or fraud reports found.",
            )
        record_efficiency_event("paid_call", provider="serper", usd=0.001, settings_arg=settings)
        _write_ai_cache(c_key, {"check": chk.model_dump()}, settings_arg=settings)
        return chk
    except Exception as exc:
        return VerificationCheck(
            check_name="Promoter Web Litigation & News Screening",
            source="google.serper.dev",
            status="WARNING",
            details=f"Serper API lookup note: {str(exc)[:110]}",
        )


def query_promoter_kyc_api(data: TitleInvestigationData, settings: Optional[Dict[str, Any]] = None) -> Optional[VerificationCheck]:
    """Optional paid Promoter PAN / Corporate MCA KYC verification endpoint (24h cached by PAN+name)."""
    cfg = settings or load_api_settings()
    key = (cfg.get("kyc_api_key") or "").strip()
    url = (cfg.get("kyc_api_url") or "").strip()
    pan = (data.promoter.pan or "").strip()
    if not key or not url or not pan or pan == "Not Detected":
        return None
    c_key = f"kyc:{pan.upper()}:{(data.promoter.name or '').strip().lower()[:60]}"
    cached_k = _read_ai_cache(c_key, max_age_sec=86400, settings_arg=settings)
    if cached_k and isinstance(cached_k.get("check"), dict):
        record_efficiency_event("cache_hit", settings_arg=settings)
        return VerificationCheck(**cached_k["check"])
    try:
        r = requests.post(
            url,
            headers={"Authorization": f"Bearer {key}", "x-api-key": key, "Content-Type": "application/json"},
            json={"pan": pan, "id_number": pan, "name": data.promoter.name},
            timeout=12,
        )
        r.raise_for_status()
        res = r.json() if r.content else {}
        inner = res.get("data") if isinstance(res.get("data"), dict) else res
        comp_status = str(inner.get("company_status") or inner.get("status") or "").strip().upper()
        adverse_kyc = any(k in comp_status for k in ("STRUCK", "DORMANT", "CIRP", "LIQUIDAT", "DISSOLVED", "INACTIVE", "BLACKLIST"))
        valid = bool(res.get("valid", res.get("success", r.status_code == 200))) and not adverse_kyc
        entity_name = str(inner.get("full_name") or inner.get("company_name") or data.promoter.name).strip()
        status_note = comp_status or ("Active & Matched" if valid else "Mismatch / Inactive")
        chk = VerificationCheck(
            check_name="Paid Corporate / PAN Live KYC Registry",
            source=url.split("/")[2] if "://" in url else "KYC API",
            status="DISCREPANCY" if adverse_kyc else ("VERIFIED" if valid else "DISCREPANCY"),
            details=f"Live PAN/MCA registry check for {pan} ({entity_name}): {status_note}.",
        )
        record_efficiency_event("paid_call", provider="kyc", settings_arg=settings)
        _write_ai_cache(c_key, {"check": chk.model_dump()}, settings_arg=settings)
        return chk
    except Exception as exc:
        return VerificationCheck(
            check_name="Paid Corporate / PAN Live KYC Registry",
            source="Configured KYC API",
            status="WARNING",
            details=f"KYC API note: {str(exc)[:110]}",
        )


def query_ecourts_api(data: TitleInvestigationData, settings: Optional[Dict[str, Any]] = None) -> Optional[VerificationCheck]:
    """Optional paid eCourts REST connector (e.g. eCourtsIndia / Surepass) replacing manual eCourts CAPTCHA."""
    cfg = settings or load_api_settings()
    key = (cfg.get("ecourts_api_key") or "").strip()
    url = (cfg.get("ecourts_api_url") or "").strip()
    if not key and not url:
        return None
    endpoint = url or "https://apis.ecourtsindia.com/api/v1/search"
    party_names = [p.name for p in (data.purchasers or []) if p.name and p.name != "Not Detected"]
    if data.promoter and data.promoter.name and data.promoter.name != "Not Detected":
        party_names.append(data.promoter.name)
    if not party_names:
        return None

    host = endpoint.split("/")[2] if "://" in endpoint else "eCourts API"
    try:
        r = requests.post(
            endpoint,
            headers={"Authorization": f"Bearer {key}", "x-api-key": key, "Content-Type": "application/json"},
            json={
                "state": "Maharashtra",
                "district": data.property.district or "",
                "party_name": party_names[0],
                "party_names": party_names[:4],
                "query": " ".join(party_names[:2]),
            },
            timeout=15,
        )
        r.raise_for_status()
        res = r.json() if r.content else {}
        inner = res.get("data") if isinstance(res.get("data"), dict) else res
        cases = inner.get("cases") or inner.get("results") or []
        total_cases = int(inner.get("total_cases") or inner.get("total") or len(cases))
        if total_cases > 0 or cases:
            sample = ", ".join(str(c.get("cnr") or c.get("case_no") or c.get("title") or "Case")[:38] for c in cases[:2]) if isinstance(cases, list) else ""
            return VerificationCheck(
                check_name="eCourts District Court Litigation Search",
                source=f"{host} (Automated REST API)",
                status="WARNING",
                details=f"Found {total_cases} court record(s) for '{party_names[0]}' in {data.property.district} ({sample}). Verify whether related to suit property.",
                evidence_url="https://services.ecourts.gov.in/ecourtindia_v6/?p=casestatus/index",
            )
        return VerificationCheck(
            check_name="eCourts District Court Litigation Search",
            source=f"{host} (Automated REST API)",
            status="VERIFIED",
            details=f"0 adverse pending/disposed district court cases found via API for {', '.join(party_names[:2])} ({data.property.district or 'Maharashtra'}).",
            evidence_url="https://services.ecourts.gov.in/ecourtindia_v6/?p=casestatus/index",
        )
    except Exception as exc:
        return VerificationCheck(
            check_name="eCourts District Court Litigation Search",
            source=host,
            status="PENDING_CAPTCHA",
            details=f"eCourts API fallback ({str(exc)[:85]}) — check manually on eCourts portal if required.",
            evidence_url="https://services.ecourts.gov.in/ecourtindia_v6/?p=casestatus/index",
        )


def query_bhulekh_api(data: TitleInvestigationData, settings: Optional[Dict[str, Any]] = None) -> Optional[VerificationCheck]:
    """Optional paid Maharashtra 7/12 & Property Card REST connector (Surepass / Gridlines) replacing Mobile OTP."""
    cfg = settings or load_api_settings()
    key = (cfg.get("bhulekh_api_key") or "").strip()
    url = (cfg.get("bhulekh_api_url") or "").strip()
    if not key and not url:
        return None
    if not url:
        return None

    host = url.split("/")[2] if "://" in url else "MahaBhulekh API"
    try:
        r = requests.post(
            url,
            headers={"Authorization": f"Bearer {key}", "x-api-key": key, "Content-Type": "application/json"},
            json={
                "state": "Maharashtra",
                "district": data.property.district or "",
                "taluka": data.property.taluka or "",
                "village": data.property.node_village or "",
                "survey_no": data.property.plot_no or "",
                "plot_no": data.property.plot_no or "",
                "cts_no": data.property.plot_no or "",
            },
            timeout=15,
        )
        r.raise_for_status()
        res = r.json() if r.content else {}
        inner = res.get("data") if isinstance(res.get("data"), dict) else res
        charges = str(inner.get("encumbrances") or inner.get("boja") or inner.get("charges") or "").strip()
        owners = inner.get("owners") or inner.get("kabjedar") or []
        owner_str = ", ".join(str(o) for o in owners[:3]) if isinstance(owners, list) else str(owners or "")
        has_adverse_boja = bool(charges and charges.lower() not in ("nil", "none", "no", "clear", "निरंक", "0"))
        if has_adverse_boja:
            return VerificationCheck(
                check_name="MahaBhulekh Property Card / 7/12 Extract",
                source=f"{host} (Automated 7/12 API)",
                status="DISCREPANCY",
                details=f"7/12 / Property Card API returned existing Other Rights / Boja charge on Plot {data.property.plot_no}: {charges[:140]}. Owners: {owner_str or 'Recorded'}.",
                evidence_url="https://digitalsatbara.mahabhumi.gov.in/",
            )
        return VerificationCheck(
            check_name="MahaBhulekh Property Card / 7/12 Extract",
            source=f"{host} (Automated 7/12 API)",
            status="VERIFIED",
            details=f"7/12 / Property Card verified cleanly via API for Plot {data.property.plot_no}, {data.property.node_village} (Boja: Clear; Holders: {owner_str or data.promoter.name}).",
            evidence_url="https://digitalsatbara.mahabhumi.gov.in/",
        )
    except Exception as exc:
        return VerificationCheck(
            check_name="MahaBhulekh Property Card / 7/12 Extract",
            source=host,
            status="PENDING_CAPTCHA",
            details=f"MahaBhulekh API fallback ({str(exc)[:85]}) — check manually with Mobile OTP if required.",
            evidence_url="https://digitalsatbara.mahabhumi.gov.in/",
        )
