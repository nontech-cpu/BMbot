"""
WTBC Beyond Marketing LLP — AI Engine:
1. Voice STT: Gemini 3.5 Flash-Lite primary -> Groq whisper-large-v3 emergency fallback
2. Tool-Calling Brain: Gemini native function calling -> Groq Qwen/OSS automatic fallback
3. Universal Multimodal Extractor: Handwritten notes, photos, PDF, Excel (.xlsx/.xls), CSV & text slips
"""

from __future__ import annotations

import base64
import csv
import io
import json
import os
import re
from datetime import datetime
from typing import Any, Callable

import httpx

from lib.agent_tools import TOOL_SPECS, evaluate_invoice_completeness, is_asr_noise, normalize_date_ddmmyyyy
from lib.storage import IST

MAX_VOICE_SECONDS = int(os.getenv("MAX_VOICE_SECONDS", "120") or "120")
MAX_VOICE_BYTES = 2 * 1024 * 1024
MAX_DOC_BYTES = 8 * 1024 * 1024

GEMINI_MODELS = ("gemini-3.5-flash-lite",)
GEMINI_BASE_URL = "https://generativelanguage.googleapis.com/v1beta/models"
GROQ_STT_URL = "https://api.groq.com/openai/v1/audio/transcriptions"
GROQ_CHAT_URL = "https://api.groq.com/openai/v1/chat/completions"
GROQ_STT_MODELS = ("whisper-large-v3", "whisper-large-v3-turbo")
GROQ_CHAT_MODELS = ("qwen/qwen3.8-27b", "openai/gpt-oss-20b")

_AGENT_SYSTEM_PROMPT = (
    "You are the GST Tax Invoice Assistant for WTBC BEYOND MARKETING LLP (Jodhpur, Rajasthan - GSTIN 08AAFFW7928N1ZB).\n"
    "RULES:\n"
    "1. Understand natural Hindi, Hinglish, and English commands from the manager. Call tools directly.\n"
    "2. Supplier State is Rajasthan (08). Intra-state (Rajasthan/08) = CGST + SGST; Inter-state = IGST (computed automatically by tools).\n"
    "3. If CTX.state_name == 'COMPLETED' and the user asks to create a NEW/another bill or invoice (e.g. 'ek bill banana hai', 'naya bill', 'marketing aur AI automation ka bill') WITHOUT naming the previous client or saying edit/revise/update/change/show/regenerate, call `start_new_invoice` FIRST, then capture any services/client details mentioned.\n"
    "4. Call `update_invoice_info` for client name, billing address, GSTIN (or 'unregistered'), state/place of supply, delivery location, invoice date, date of supply, reverse charge, service period.\n"
    "5. Call `add_services` even when the manager omits a service's price — pass `amount: 0` so the bot remembers the service & SAC code and asks for the price. SAC codes are auto-mapped from CBIC catalog (digital marketing/ads/brand mgmt -> 998361, AI automation/AI dev/web dev/app dev -> 998314, UI/UX/graphic/logo design -> 998391, SEO/IT consulting -> 998313, hosting -> 998315, video production -> 999612). Pass `explicit_sac` ONLY if manager stated a SAC number.\n"
    "6. Call `set_discount_and_tax` for discounts (flat INR or %), custom GST rate, cess, or GST-inclusive flag.\n"
    "7. Call `skip_optional_fields` when manager says skip/baad mein/not needed for optional address, GSTIN, or service period.\n"
    "8. If manager describes 2+ clients in ONE voice/text message, call `upsert_multiple_invoices`.\n"
    "9. For editing existing saved client invoices -> call `load_client_invoice`.\n"
    "10. For SAC lookup only -> call `lookup_sac_code`. For preview -> `show_invoice`. For final PDF -> apply edits FIRST + `generate_pdf_and_update_sheet` (ONLY when all required fields are present: client_name, services, amount>0, place_of_supply/state).\n"
    "11. NEVER invent prices, GSTINs, addresses, states, or totals. Ask concisely in Hinglish for missing details."
)

_OFF_TOPIC_RE = re.compile(
    r"\b(weather|mausam|joke|chutkula|shayari|poem|cricket|ipl|score|movie|recipe|horoscope|astrology)\b",
    re.IGNORECASE,
)
_DOMAIN_RE = re.compile(
    r"\b(invoice|bill|tax|gst|cgst|sgst|igst|sac|client|gstin|pdf|sheet|discount|marketing|digital|seo|"
    r"ai|automation|bot|web|website|ui|ux|design|logo|video|hosting|consulting|amount|rs|inr|rupees|"
    r"supply|period|rajasthan|jodhpur|jaipur|mumbai|delhi|generate|banao|dikhao|show|update|change|add|remove)\b",
    re.IGNORECASE,
)


def is_obvious_off_topic(text: str) -> bool:
    t = (text or "").strip()
    return bool(t and _OFF_TOPIC_RE.search(t) and not _DOMAIN_RE.search(t))


def compact_context(
    draft: dict[str, Any] | None,
    history: list[dict[str, str]] | None,
    state: str | None = None,
    batch_queue: list[dict[str, Any]] | None = None,
) -> str:
    d = draft or {}
    snap: dict[str, Any] = {}
    for k in (
        "invoice_no", "invoice_date", "date_of_supply", "reverse_charge",
        "service_period", "place_of_supply", "client_name", "client_address",
        "client_gstin", "client_state", "delivery_location", "gst_rate",
        "discount", "discount_percent", "tax_inclusive",
    ):
        if d.get(k) not in (None, "", 0, 0.0, False):
            snap[k] = d[k]
    if d.get("services"):
        snap["services"] = [
            f"{i+1}. {s.get('description')} [SAC {s.get('sac')}] ₹{s.get('amount')}"
            for i, s in enumerate(d["services"])
        ]
    comp = evaluate_invoice_completeness(d)
    ctx: dict[str, Any] = {
        "today": datetime.now(IST).strftime("%d/%m/%Y"),
        "state_name": state or "IDLE",
        "draft": snap,
        "missing_required": comp["required_missing"],
        "pending_amounts": comp["pending_amount_services"],
        "missing_optional": comp["optional_missing"],
    }
    if comp["warnings"]:
        ctx["warnings"] = comp["warnings"]
    if batch_queue and len(batch_queue) > 1:
        ctx["batch"] = [
            {"idx": i + 1, "client": b.get("client_name"), "services": len(b.get("services") or [])}
            for i, b in enumerate(batch_queue)
        ]
    if history:
        ctx["recent"] = [{"u": str(h.get("u", ""))[:120], "b": str(h.get("b", ""))[:140]} for h in history[-4:]]
    return json.dumps(ctx, ensure_ascii=False, separators=(",", ":"))


def _http_client(timeout: float = 16.0) -> httpx.Client:
    if os.name == "nt":
        return httpx.Client(transport=httpx.HTTPTransport(local_address="0.0.0.0"), timeout=timeout)
    return httpx.Client(timeout=timeout)


def _to_gemini_schema(schema: dict[str, Any]) -> dict[str, Any]:
    out: dict[str, Any] = {}
    for k, v in schema.items():
        if k == "type" and isinstance(v, str):
            out[k] = v.upper()
        elif k == "properties" and isinstance(v, dict):
            out[k] = {pk: _to_gemini_schema(pv) for pk, pv in v.items()}
        elif k == "items" and isinstance(v, dict):
            out[k] = _to_gemini_schema(v)
        else:
            out[k] = v
    return out


_GEMINI_TOOLS = [
    {
        "functionDeclarations": [
            {"name": t["name"], "description": t["description"], "parameters": _to_gemini_schema(t["parameters"])}
            for t in TOOL_SPECS
        ]
    }
]
_GROQ_TOOLS = [{"type": "function", "function": t} for t in TOOL_SPECS]


def transcribe_voice(audio_bytes: bytes, mime_type: str = "audio/ogg") -> tuple[str, str]:
    gemini_key = os.getenv("GEMINI_API_KEY", "").strip()
    groq_key = os.getenv("GROQ_API_KEY", "").strip()
    errs: list[str] = []

    if gemini_key and "PASTE" not in gemini_key:
        try:
            prompt = (
                "Transcribe this Indian Hindi/Hinglish/English voice note verbatim in Roman script for a GST Tax Invoice bot "
                "(common terms: WTBC, invoice, GST, GSTIN, CGST, SGST, IGST, SAC, digital marketing, advertising, brand management, "
                "AI automation, AI developer, web development, UI/UX design, graphic design, SEO, service period, date of supply, "
                "place of supply, reverse charge, Rajasthan, Jodhpur, Jaipur, Maharashtra, Delhi, discount, inclusive, PDF). "
                "Output ONLY spoken words:"
            )
            payload = {
                "contents": [{
                    "role": "user",
                    "parts": [
                        {"text": prompt},
                        {"inlineData": {"mimeType": mime_type or "audio/ogg", "data": base64.b64encode(audio_bytes).decode("ascii")}},
                    ],
                }],
                "generationConfig": {"temperature": 0.0, "maxOutputTokens": 200},
            }
            with _http_client(14.0) as c:
                for m in GEMINI_MODELS:
                    r = c.post(f"{GEMINI_BASE_URL}/{m}:generateContent?key={gemini_key}", json=payload)
                    if r.status_code in (400, 404, 503):
                        continue
                    r.raise_for_status()
                    parts = r.json()["candidates"][0]["content"]["parts"]
                    txt = " ".join(p.get("text", "") for p in parts if "text" in p and not p.get("thought")).strip()
                    return txt.strip('"\' '), "gemini_stt"
        except Exception as exc:
            errs.append(f"gem_stt:{exc}")

    if groq_key and "PASTE" not in groq_key:
        with _http_client(18.0) as c:
            for stt_m in GROQ_STT_MODELS:
                try:
                    ext = "wav" if "wav" in (mime_type or "").lower() else "ogg"
                    r = c.post(
                        GROQ_STT_URL,
                        headers={"Authorization": f"Bearer {groq_key}"},
                        data={"model": stt_m, "temperature": "0", "response_format": "json"},
                        files={"file": (f"voice.{ext}", audio_bytes, "audio/ogg")},
                    )
                    if r.status_code in (400, 404, 503):
                        continue
                    r.raise_for_status()
                    txt = (r.json().get("text") or "").strip()
                    if txt:
                        return txt, "groq_stt"
                except Exception as exc:
                    errs.append(f"groq_stt:{exc}")
    raise RuntimeError(" | ".join(errs) or "No STT API keys configured")


def _needs_round2(tools: list[str], results: list[dict[str, Any]]) -> bool:
    return (
        "lookup_sac_code" in tools
        or "load_client_invoice" in tools
        or any(r.get("ok") is False for r in results)
    )


def _run_gemini_agent(api_key: str, ctx_json: str, user_text: str, tool_exec: Callable[[str, dict[str, Any]], dict[str, Any]]) -> dict[str, Any]:
    contents: list[dict[str, Any]] = [{"role": "user", "parts": [{"text": f"CTX:{ctx_json}\nUSER:{user_text[:900]}"}]}]
    executed: list[str] = []
    final_reply = ""
    with _http_client(16.0) as c:
        for _ in range(3):
            payload = {
                "systemInstruction": {"parts": [{"text": _AGENT_SYSTEM_PROMPT}]},
                "contents": contents,
                "tools": _GEMINI_TOOLS,
                "generationConfig": {"temperature": 0.0, "maxOutputTokens": 500, "thinkingConfig": {"thinkingLevel": "low"}},
            }
            resp = None
            for m in GEMINI_MODELS:
                r = c.post(f"{GEMINI_BASE_URL}/{m}:generateContent?key={api_key}", json=payload)
                if r.status_code in (400, 404, 503):
                    continue
                r.raise_for_status()
                resp = r
                break
            if resp is None:
                raise RuntimeError("Gemini agent unavailable")
            content_obj = (resp.json().get("candidates") or [{}])[0].get("content") or {}
            parts = content_obj.get("parts") or []
            fn_calls = [p["functionCall"] for p in parts if "functionCall" in p]
            txt_parts = [p["text"] for p in parts if "text" in p and not p.get("thought")]
            if txt_parts:
                final_reply = " ".join(txt_parts).strip()
            if not fn_calls:
                break
            contents.append(content_obj)
            fn_resps, r_tools, r_res = [], [], []
            for fc in fn_calls:
                res = tool_exec(fc["name"], fc.get("args") or {})
                executed.append(fc["name"])
                r_tools.append(fc["name"])
                r_res.append(res)
                fn_resps.append({"functionResponse": {"name": fc["name"], "response": {"result": res}}})
            if not _needs_round2(r_tools, r_res):
                break
            contents.append({"role": "user", "parts": fn_resps})
    return {"ok": True, "provider": "gemini", "tools": executed, "reply": final_reply}


def _run_groq_agent(api_key: str, ctx_json: str, user_text: str, tool_exec: Callable[[str, dict[str, Any]], dict[str, Any]]) -> dict[str, Any]:
    messages: list[dict[str, Any]] = [
        {"role": "system", "content": _AGENT_SYSTEM_PROMPT},
        {"role": "user", "content": f"CTX:{ctx_json}\nUSER:{user_text[:900]}"},
    ]
    executed: list[str] = []
    final_reply = ""
    with _http_client(18.0) as c:
        for _ in range(3):
            msg_out = None
            for m in GROQ_CHAT_MODELS:
                r = c.post(
                    GROQ_CHAT_URL,
                    headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
                    json={"model": m, "temperature": 0.0, "max_tokens": 500, "tools": _GROQ_TOOLS, "messages": messages},
                )
                if r.status_code in (400, 404):
                    continue
                r.raise_for_status()
                msg_out = r.json()["choices"][0]["message"]
                break
            if msg_out is None:
                raise RuntimeError("Groq agent unavailable")
            t_calls = msg_out.get("tool_calls") or []
            if msg_out.get("content"):
                final_reply = str(msg_out["content"]).strip()
            if not t_calls:
                break
            messages.append(msg_out)
            r_tools, r_res = [], []
            for tc in t_calls:
                fn = tc.get("function") or {}
                raw_a = fn.get("arguments") or "{}"
                args = json.loads(raw_a) if isinstance(raw_a, str) else dict(raw_a)
                res = tool_exec(fn.get("name", ""), args)
                executed.append(fn.get("name", ""))
                r_tools.append(fn.get("name", ""))
                r_res.append(res)
                messages.append({"role": "tool", "tool_call_id": tc.get("id", fn.get("name")), "content": json.dumps(res, ensure_ascii=False)})
            if not _needs_round2(r_tools, r_res):
                break
    return {"ok": True, "provider": "groq", "tools": executed, "reply": final_reply}


def run_invoice_agent(
    draft: dict[str, Any] | None,
    history: list[dict[str, str]] | None,
    tool_executor: Callable[[str, dict[str, Any]], dict[str, Any]],
    text: str | None = None,
    audio_bytes: bytes | None = None,
    mime_type: str = "audio/ogg",
    state: str | None = None,
    batch_queue: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    transcript = (text or "").strip()
    if audio_bytes is not None:
        try:
            transcript, _ = transcribe_voice(audio_bytes, mime_type=mime_type)
        except Exception as exc:
            return {"ok": False, "reason": "stt_failed", "error": str(exc), "transcript": ""}
        if is_asr_noise(transcript):
            return {"ok": True, "provider": "noise_filter", "transcript": "", "tools": [], "reply": "", "noise_rejected": True}

    if not transcript:
        return {"ok": True, "provider": "noise_filter", "transcript": "", "tools": [], "reply": "", "noise_rejected": True}

    if (not draft or not (draft.get("client_name") or draft.get("services"))) and is_obvious_off_topic(transcript):
        return {
            "ok": True,
            "provider": "tier0_guard",
            "transcript": transcript,
            "tools": [],
            "reply": "Sirf WTBC Beyond Marketing LLP GST Tax Invoice, SAC codes, ya PDF/Sheet ke liye message karein.",
        }

    ctx_json = compact_context(draft, history, state=state, batch_queue=batch_queue)
    gem = os.getenv("GEMINI_API_KEY", "").strip()
    groq = os.getenv("GROQ_API_KEY", "").strip()
    errs = []
    if gem and "PASTE" not in gem:
        try:
            res = _run_gemini_agent(gem, ctx_json, transcript, tool_executor)
            res["transcript"] = transcript
            return res
        except Exception as exc:
            errs.append(f"gem:{exc}")
    if groq and "PASTE" not in groq:
        try:
            res = _run_groq_agent(groq, ctx_json, transcript, tool_executor)
            res["transcript"] = transcript
            return res
        except Exception as exc:
            errs.append(f"groq:{exc}")
    if not gem and not groq:
        return {"ok": False, "reason": "no_keys", "error": "No AI keys configured", "transcript": transcript}
    return {"ok": False, "reason": "all_failed", "error": " | ".join(errs), "transcript": transcript}


# ---------------------------------------------------------------------------
# Multimodal Document / Image / PDF / Excel Extractor (with Mandatory Review)
# ---------------------------------------------------------------------------

_EXTRACTION_PROMPT = (
    "Extract GST service invoice details accurately from this image, handwritten note, PDF, Excel sheet, or text.\n"
    "Return ONLY valid JSON matching:\n"
    "{\n"
    '  "insights_summary": "1-2 line summary of uploaded document",\n'
    '  "warnings": ["Any illegible handwriting, missing price, missing GSTIN, or uncertainty"],\n'
    '  "invoices": [\n'
    "    {\n"
    '      "client_name": "Legal name",\n'
    '      "client_address": "Full address with PIN if present",\n'
    '      "client_gstin": "GSTIN if present else empty",\n'
    '      "client_state": "State name/code if present",\n'
    '      "place_of_supply": "State name/code if present",\n'
    '      "delivery_location": "If different else empty",\n'
    '      "invoice_date": "DD/MM/YYYY if present else empty",\n'
    '      "date_of_supply": "DD/MM/YYYY if present else empty",\n'
    '      "service_period": "e.g. Dec 2026 if present else empty",\n'
    '      "reverse_charge": "No",\n'
    '      "discount_inr": 0,\n'
    '      "gst_rate": 18,\n'
    '      "services": [\n'
    '        {"description": "Exact service description", "amount": 25000, "explicit_sac": null}\n'
    "      ]\n"
    "    }\n"
    "  ]\n"
    "}"
)


def _parse_tabular_text(raw_bytes: bytes, filename: str = "", mime_type: str = "") -> str:
    fn = (filename or "").lower()
    mt = (mime_type or "").lower()
    if fn.endswith((".xlsx", ".xlsm")) or "spreadsheetml" in mt:
        import openpyxl

        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
        parts = []
        for sname in wb.sheetnames[:8]:
            ws = wb[sname]
            parts.append(f"### SHEET: {sname}")
            for ri, row in enumerate(ws.iter_rows(values_only=True)):
                if ri >= 120:
                    break
                cells = [str(c).strip() if c is not None else "" for c in row[:16]]
                if any(cells):
                    parts.append(" | ".join(cells))
        wb.close()
        return "\n".join(parts)[:22000]
    if fn.endswith(".xls") or mt == "application/vnd.ms-excel":
        import xlrd

        bk = xlrd.open_workbook(file_contents=raw_bytes)
        parts = []
        for sh in bk.sheets()[:8]:
            parts.append(f"### SHEET: {sh.name}")
            for r in range(min(sh.nrows, 120)):
                cells = [str(sh.cell_value(r, c)).strip() for c in range(min(sh.ncols, 16))]
                if any(cells):
                    parts.append(" | ".join(cells))
        return "\n".join(parts)[:22000]
    if fn.endswith((".csv", ".tsv")) or "csv" in mt:
        delim = "\t" if fn.endswith(".tsv") else ","
        rd = csv.reader(io.StringIO(raw_bytes.decode("utf-8", errors="replace")), delimiter=delim)
        return "\n".join(" | ".join(x.strip() for x in r[:16]) for i, r in enumerate(rd) if i < 150 and any(r))[:22000]
    return raw_bytes.decode("utf-8", errors="replace")[:22000]


def _call_gemini_json(api_key: str, parts: list[dict[str, Any]]) -> dict[str, Any]:
    payload = {
        "contents": [{"role": "user", "parts": parts}],
        "generationConfig": {"temperature": 0.0, "maxOutputTokens": 2048, "responseMimeType": "application/json", "thinkingConfig": {"thinkingLevel": "low"}},
    }
    with _http_client(28.0) as c:
        for m in GEMINI_MODELS:
            r = c.post(f"{GEMINI_BASE_URL}/{m}:generateContent?key={api_key}", json=payload)
            if r.status_code in (400, 404, 503):
                continue
            r.raise_for_status()
            out_p = r.json()["candidates"][0]["content"]["parts"]
            txt = "".join(p.get("text", "") for p in out_p if "text" in p and not p.get("thought")).strip()
            txt = re.sub(r"^```json\s*|\s*```$", "", txt, flags=re.IGNORECASE | re.DOTALL).strip()
            return json.loads(txt)
    raise RuntimeError("Gemini JSON unavailable")


def extract_invoice_document(raw_bytes: bytes, mime_type: str = "", filename: str = "", caption: str = "") -> dict[str, Any]:
    gem = os.getenv("GEMINI_API_KEY", "").strip()
    fn = (filename or "").lower()
    mt = (mime_type or "").lower()
    is_vision = mt.startswith("image/") or mt == "application/pdf" or fn.endswith((".jpg", ".jpeg", ".png", ".webp", ".pdf"))
    cap = f"\nCaption: {caption.strip()}" if caption.strip() else ""
    if is_vision:
        if not gem or "PASTE" in gem:
            return {"ok": False, "error": "GEMINI_API_KEY image/PDF extraction ke liye required hai."}
        eff_mime = mt or ("application/pdf" if fn.endswith(".pdf") else "image/jpeg")
        raw = _call_gemini_json(gem, [{"text": _EXTRACTION_PROMPT + cap}, {"inlineData": {"mimeType": eff_mime, "data": base64.b64encode(raw_bytes).decode("ascii")}}])
    else:
        txt = _parse_tabular_text(raw_bytes, filename=filename, mime_type=mime_type)
        if not txt.strip():
            return {"ok": False, "error": "File mein readable content nahi mila."}
        if not gem or "PASTE" in gem:
            return {"ok": False, "error": "GEMINI_API_KEY required hai."}
        raw = _call_gemini_json(gem, [{"text": _EXTRACTION_PROMPT + cap + "\n\nCONTENT:\n" + txt}])

    for inv in raw.get("invoices") or []:
        if inv.get("invoice_date"):
            inv["invoice_date"] = normalize_date_ddmmyyyy(inv["invoice_date"]) or inv["invoice_date"]
        if inv.get("date_of_supply"):
            inv["date_of_supply"] = normalize_date_ddmmyyyy(inv["date_of_supply"]) or inv["date_of_supply"]
    return {"ok": True, **raw}


def apply_extraction_correction(extracted: dict[str, Any], correction: str) -> dict[str, Any]:
    gem = os.getenv("GEMINI_API_KEY", "").strip()
    if not gem or "PASTE" in gem:
        return {"ok": False, "error": "GEMINI_API_KEY required."}
    prompt = (
        "Update the extracted GST invoice JSON strictly per the manager's correction. "
        "Keep all untouched fields/items unchanged. Output ONLY valid JSON in the exact same schema.\n\n"
        f"CURRENT_JSON:\n{json.dumps(extracted, ensure_ascii=False)}\n\nCORRECTION:\n{correction.strip()}"
    )
    return {"ok": True, **_call_gemini_json(gem, [{"text": prompt}])}
