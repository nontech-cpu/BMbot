"""
Upstash Redis REST Storage Client for WTBC Beyond Marketing LLP GST Invoice Bot.

Uses `wtbc:*` namespace so it can safely share an Upstash Redis DB or run on its own dedicated DB.
Stores:
- `wtbc:counter:INV:<FY>` -> atomic sequential invoice number per Financial Year (`WTBC/26-27/001`, auto-rolls Apr 1)
- `wtbc:session:<user_id>` -> conversation draft(s) & batch queue (TTL 24h)
- `wtbc:recent_invoices` -> last 100 finalized GST invoices (TTL 90 days)
- `wtbc:upd:<update_id>` -> Telegram webhook idempotency lock (TTL 120s)
- `wtbc:sheet_url` -> cached Google Sheet URL created on first run
"""

from __future__ import annotations

import json
import os
import re
from datetime import datetime, timedelta, timezone
from typing import Any

import httpx

IST = timezone(timedelta(hours=5, minutes=30))
_MEM_STORE: dict[str, Any] = {}


def _upstash_configured() -> bool:
    return bool(
        os.getenv("UPSTASH_REDIS_REST_URL", "").strip()
        and os.getenv("UPSTASH_REDIS_REST_TOKEN", "").strip()
    )


def _redis_cmd(*args: Any) -> Any:
    url = os.getenv("UPSTASH_REDIS_REST_URL", "").strip().rstrip("/")
    token = os.getenv("UPSTASH_REDIS_REST_TOKEN", "").strip()
    resp = httpx.post(
        url,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        },
        json=list(args),
        timeout=15.0,
    )
    resp.raise_for_status()
    data = resp.json()
    if "error" in data and data["error"]:
        raise RuntimeError(f"Upstash Redis error: {data['error']}")
    return data.get("result")


def get_json(key: str) -> Any | None:
    if not _upstash_configured():
        raw = _MEM_STORE.get(key)
        return json.loads(raw) if isinstance(raw, str) else raw
    raw = _redis_cmd("GET", key)
    if not raw:
        return None
    return json.loads(raw)


def set_json(key: str, value: Any, ttl_sec: int | None = None) -> None:
    payload = json.dumps(value, ensure_ascii=False)
    if not _upstash_configured():
        _MEM_STORE[key] = payload
        return
    if ttl_sec:
        _redis_cmd("SET", key, payload, "EX", int(ttl_sec))
    else:
        _redis_cmd("SET", key, payload)


def delete_key(key: str) -> None:
    if not _upstash_configured():
        _MEM_STORE.pop(key, None)
        return
    _redis_cmd("DEL", key)


def get_str(key: str) -> str | None:
    if not _upstash_configured():
        val = _MEM_STORE.get(key)
        return str(val) if val is not None else None
    val = _redis_cmd("GET", key)
    return str(val) if val is not None else None


def set_str(key: str, value: str) -> None:
    if not _upstash_configured():
        _MEM_STORE[key] = value
        return
    _redis_cmd("SET", key, value)


def get_financial_year(now: datetime | None = None) -> str:
    """Indian Financial Year (Apr 1 – Mar 31): Dec 2026 -> '26-27', Apr 2027 -> '27-28'."""
    dt = now or datetime.now(IST)
    start_yr = dt.year if dt.month >= 4 else (dt.year - 1)
    return f"{start_yr % 100:02d}-{(start_yr + 1) % 100:02d}"


def make_invoice_no(now: datetime | None = None) -> str:
    """Generates exact template format `WTBC/<FY>/<SEQ>` (e.g. `WTBC/26-27/001`, auto-rolls Apr 1)."""
    dt = now or datetime.now(IST)
    fy = get_financial_year(dt)
    key = f"wtbc:counter:INV:{fy}"
    if not _upstash_configured():
        nxt = int(_MEM_STORE.get(key, 0)) + 1
        _MEM_STORE[key] = nxt
    else:
        nxt = int(_redis_cmd("INCR", key))
    return f"WTBC/{fy}/{nxt:03d}"


def safe_pdf_filename(invoice_no: str, client_name: str = "") -> str:
    """OS/Telegram-safe filename keeping clean `_` separators while PDF prints exact `WTBC/26-27/001`."""
    clean_inv = str(invoice_no or "WTBC").replace("/", "_")
    clean_inv = re.sub(r'[<>:"\\|?*]+', "_", clean_inv).strip(" .-_") or "WTBC"
    safe_client = re.sub(r"[^A-Za-z0-9_-]+", "_", str(client_name or "Client")).strip("_")[:28]
    return f"{clean_inv}_{safe_client}.pdf" if safe_client else f"{clean_inv}.pdf"


def get_user_session(user_id: int) -> dict[str, Any]:
    sess = get_json(f"wtbc:session:{user_id}")
    return sess if isinstance(sess, dict) else {}


def save_user_session(user_id: int, session_data: dict[str, Any]) -> None:
    if isinstance(session_data.get("batch_queue"), list) and isinstance(session_data.get("draft"), dict):
        q = session_data["batch_queue"]
        idx = int(session_data.get("active_idx") or 0)
        if 0 <= idx < len(q):
            q[idx] = session_data["draft"]
    set_json(f"wtbc:session:{user_id}", session_data, ttl_sec=86400)


def clear_user_session(user_id: int) -> None:
    delete_key(f"wtbc:session:{user_id}")


def claim_update_id(update_id: int | str | None) -> bool:
    """Atomic idempotency lock for Telegram webhook retries (TTL 120s)."""
    if update_id is None:
        return True
    key = f"wtbc:upd:{update_id}"
    if not _upstash_configured():
        if key in _MEM_STORE:
            return False
        _MEM_STORE[key] = "1"
        return True
    res = _redis_cmd("SET", key, "1", "NX", "EX", 120)
    return bool(res == "OK" or res is True)


def save_recent_invoice(draft: dict[str, Any]) -> None:
    """Stores last 100 finalized GST invoices in Redis (90 days) for quick recall & revision."""
    client = str(draft.get("client_name") or "").strip()
    inv_no = str(draft.get("invoice_no") or "").strip()
    if not client or not draft.get("services"):
        return

    entry = dict(draft)
    entry["services"] = [dict(s) for s in draft.get("services", [])]
    entry["saved_at"] = datetime.now(IST).isoformat()

    existing = get_json("wtbc:recent_invoices")
    records: list[dict[str, Any]] = list(existing) if isinstance(existing, list) else []
    base_no = inv_no.split("-R")[0].lower() if inv_no else ""
    records = [
        r for r in records
        if not (base_no and str(r.get("invoice_no") or "").split("-R")[0].lower() == base_no)
    ]
    records.insert(0, entry)
    set_json("wtbc:recent_invoices", records[:100], ttl_sec=7776000)


def find_invoices_for_client(query: str, limit: int = 8) -> list[dict[str, Any]]:
    q = " ".join((query or "").lower().split())
    if not q:
        return []
    records = get_json("wtbc:recent_invoices")
    if not isinstance(records, list):
        return []

    q_clean = re.sub(r"[^a-z0-9\s]+", " ", q).strip()
    q_toks = [t for t in q_clean.split() if len(t) >= 2 and t not in {"pvt", "ltd", "llp", "limited", "private"}]
    exact, sub, tok = [], [], []
    for r in records:
        cl = " ".join(str(r.get("client_name") or "").lower().split())
        cl_clean = re.sub(r"[^a-z0-9\s]+", " ", cl).strip()
        inv = str(r.get("invoice_no") or "").lower()
        if q == cl or q == inv or (q_clean and q_clean == cl_clean):
            exact.append(r)
        elif len(q) >= 3 and (q in cl or cl in q or (q_clean and q_clean in cl_clean)):
            sub.append(r)
        elif q_toks and all(t in cl_clean for t in q_toks):
            tok.append(r)
    return (exact + sub + tok)[:limit]
