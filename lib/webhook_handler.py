"""
WTBC BEYOND MARKETING LLP — Vercel Serverless Telegram Webhook Handler.

Features:
- Whitelisted access control via ALLOWED_USER_IDS
- Exact GST Tax Invoice PDF matching `WTBC Beyond Marketing LLP GST Tax Invoice (Word).docx`
- Invoice No format: `WTBC/<FY>/<SEQ>` (auto-updates Indian Financial Year every April 1)
- Verified CBIC SAC auto-mapping per service (Digital Marketing, AI Automation, Web Dev, UI/UX, etc.)
- Accurate CGST+SGST (Intra-State RJ/08) vs IGST (Inter-State) + Cess + Discounts
- Voice Notes, Photo/Handwritten/PDF/Excel extraction + Owner confirmation & correction loop
- Multi-invoice batching + Auto Google Sheets logging & 90-day record recall
"""

from __future__ import annotations

import copy
import os
import re
from datetime import datetime
from typing import Any

from lib import telegram_api as tg
from lib.agent_tools import (
    InvoiceToolSession,
    ensure_batch_queue,
    evaluate_invoice_completeness,
    is_asr_noise,
    new_empty_invoice_draft,
    normalize_date_ddmmyyyy,
)
from lib.ai_router import (
    MAX_DOC_BYTES,
    MAX_VOICE_BYTES,
    MAX_VOICE_SECONDS,
    apply_extraction_correction,
    extract_invoice_document,
    run_invoice_agent,
    transcribe_voice,
)
from lib.gst_engine import (
    compute_gst_totals,
    format_inr,
    lookup_sac_for_service,
    search_sac_catalog,
)
from lib.pdf_invoice import generate_invoice_pdf_bytes
from lib.sheets_client import (
    ensure_local_sheet_bytes,
    ensure_sheet_created,
    get_cached_sheet_url,
    log_batch_invoices_to_sheet,
    log_invoice_to_sheet,
    sheets_configured,
)
from lib.storage import (
    IST,
    claim_update_id,
    clear_user_session,
    get_user_session,
    make_invoice_no,
    safe_pdf_filename,
    save_recent_invoice,
    save_user_session,
)


def get_allowed_user_ids() -> set[int]:
    raw = os.getenv("ALLOWED_USER_IDS", "")
    return {int(p.strip()) for p in raw.split(",") if p.strip().isdigit()}


def is_authorized(user_id: int | None) -> bool:
    return user_id is not None and user_id in get_allowed_user_ids()


def _md(val: Any) -> str:
    return str(val or "").replace("_", "\\_").replace("*", "\\*").replace("`", "\\`").replace("[", "\\[")


def _next_rev(inv_no: str) -> str:
    m = re.fullmatch(r"^(.*)-R(\d+)$", str(inv_no or "").strip())
    return f"{m.group(1)}-R{int(m.group(2)) + 1}" if m else f"{inv_no}-R1"


def _assign_invoice_no(draft: dict[str, Any]) -> str:
    cur = str(draft.get("invoice_no") or "")
    valid_fmt = bool(re.match(r"^WTBC/\d{2}-\d{2}/\d+", cur, re.IGNORECASE))
    if not cur or not valid_fmt:
        draft.pop("_is_revision", None)
        draft["invoice_no"] = make_invoice_no()
    elif draft.pop("_is_revision", False):
        draft["invoice_no"] = _next_rev(cur)
    return draft["invoice_no"]


_REQUIRED_LABELS = {
    "client_name": "Client / Legal Name",
    "services": "Service description(s) (e.g. Digital Marketing, AI Automation)",
    "service_amount": "Taxable Amount (₹) for pending service(s)",
    "place_of_supply": "Client State / Place of Supply (CGST+SGST vs IGST ke liye)",
}
_OPTIONAL_LABELS = {
    "client_address": "Billing Address",
    "client_gstin": "GSTIN (ya 'unregistered')",
    "service_period": "Service Period (e.g. Dec 2026)",
}

_NEW_BILL_INTENT_RE = re.compile(
    r"\b(?:new|fresh|naya|nayi|ek\s+aur|another|ek)\s+(?:gst\s+)?(?:tax\s+)?(?:bill|invoice)\b"
    r"|\b(?:bill|invoice)\s+(?:banana|banao|banani|create|make|start)\b",
    re.IGNORECASE,
)
_EDIT_PREV_RE = re.compile(
    r"\b(?:edit|update|change|revise|revision|fix|correct|regenerate|re-?generate|reissue|dubara|wapas|"
    r"same|iska|iskaa|is\s+bill|is\s+invoice|ye\s+bill|ye\s+invoice|pichla|previous|last|"
    r"discount|gst\s*rate|gstin|address|period|remove|delete|hatao|show|dikhao|bhejo|download)\b",
    re.IGNORECASE,
)


def _looks_like_fresh_bill_intent(text: str, prev_client: str = "") -> bool:
    t = (text or "").strip()
    if not t or not _NEW_BILL_INTENT_RE.search(t):
        return False
    if _EDIT_PREV_RE.search(t):
        return False
    pc = (prev_client or "").strip().lower()
    if pc:
        tokens = [w for w in re.split(r"[^a-z0-9]+", pc) if len(w) >= 4 and w not in {"pvt", "ltd", "llp", "inc", "tech", "media", "private", "limited", "solutions"}]
        tl = t.lower()
        if pc in tl or any(tok in tl for tok in tokens):
            return False
    return True


def _push_history(sess: dict[str, Any], user_text: str, bot_text: str) -> None:
    hist = list(sess.get("history") or [])
    hist.append({"u": str(user_text or "")[:140], "b": str(bot_text or "")[:180]})
    sess["history"] = hist[-6:]


def _format_intake_card(draft: dict[str, Any], comp: dict[str, Any]) -> str:
    lines = ["📝 *NEW GST TAX INVOICE — DETAILS REQUIRED*", "━━━━━━━━━━━━━━━━━━━━━━"]

    captured: list[str] = []
    if draft.get("client_name"):
        captured.append(f"👤 Client: *{_md(draft['client_name'])}*")
    if draft.get("place_of_supply") or draft.get("client_state"):
        captured.append(f"📍 Place of Supply: `{_md(draft.get('place_of_supply') or draft.get('client_state'))}`")
    if draft.get("client_address"):
        captured.append(f"🏢 Address: {_md(draft['client_address'])}")
    if draft.get("client_gstin"):
        captured.append(f"🏛 GSTIN: `{_md(draft['client_gstin'])}`")
    if draft.get("service_period"):
        captured.append(f"🗓 Period: `{_md(draft['service_period'])}`")
    svcs = draft.get("services") or []
    if svcs:
        captured.append("🧩 *Services:*")
        for i, s in enumerate(svcs, start=1):
            amt = float(s.get("amount") or 0)
            amt_txt = f"`{format_inr(amt)}`" if amt > 0 else "⏳ _amount pending_"
            captured.append(f"  {i}. {_md(s.get('description'))} [SAC `{s.get('sac')}`] — {amt_txt}")
    if float(draft.get("discount_percent") or 0) > 0:
        captured.append(f"🏷 Discount: `{draft['discount_percent']:g}%`")
    elif float(draft.get("discount") or 0) > 0:
        captured.append(f"🏷 Discount: `{format_inr(float(draft['discount']))}`")

    if captured:
        lines.append("*✅ Captured so far:*")
        lines.extend(captured)
        lines.append("")

    if comp["warnings"]:
        lines.append("*⚠️ Check / Warnings:*")
        for w in comp["warnings"][:4]:
            lines.append(f"• {_md(w)}")
        lines.append("")

    if comp["required_missing"]:
        lines.append("*📋 Zaroori Details (PDF se pehle required):*")
        for k in comp["required_missing"]:
            if k == "service_amount" and comp["pending_amount_services"]:
                names = ", ".join(_md(n) for n in comp["pending_amount_services"])
                lines.append(f"• *Taxable Amount (₹):* {names}")
            else:
                lines.append(f"• {_REQUIRED_LABELS[k]}")
        lines.append("")

    if comp["optional_missing"]:
        opt_txt = ", ".join(_OPTIONAL_LABELS[k] for k in comp["optional_missing"])
        lines.append(f"ℹ️ *Optional (skip kar sakte ho):* {opt_txt}")

    lines.extend([
        "━━━━━━━━━━━━━━━━━━━━━━",
        "Voice ya text mein missing details ek saath bhej dein 👇",
    ])
    return "\n".join(lines)


def _intake_keyboard(sess: dict[str, Any]) -> dict[str, Any]:
    rows: list[list[dict[str, str]]] = []
    if sess.get("prev_draft"):
        pc = str((sess["prev_draft"] or {}).get("client_name") or "Previous")[:20]
        rows.append([{"text": f"🔄 Load Previous ({pc})", "callback_data": "inv:load_prev"}])
    rows.append([{"text": "❌ Cancel", "callback_data": "inv:cancel"}])
    return {"inline_keyboard": rows}


def _send_intake(chat_id: int, sess: dict[str, Any], comp: dict[str, Any], message_id: int | None = None) -> None:
    txt = _format_intake_card(sess["draft"], comp)
    kb = _intake_keyboard(sess)
    if message_id is not None:
        tg.edit_message_text(chat_id, message_id, txt, reply_markup=kb)
    else:
        tg.send_message(chat_id, txt, reply_markup=kb)


def _format_summary(draft: dict[str, Any]) -> str:
    totals = compute_gst_totals(draft)
    comp = evaluate_invoice_completeness(draft)
    pos = draft.get("place_of_supply") or f"Rajasthan / {totals['place_of_supply_code']}"
    inv_no_lbl = draft.get("invoice_no") or "(auto: WTBC/FY/ID)"
    lines = [
        "🧾 *GST TAX INVOICE SUMMARY*",
        "━━━━━━━━━━━━━━━━━━━━━━",
        f"🔢 *Invoice No:* `{inv_no_lbl}`",
        f"📅 *Invoice Date:* `{draft.get('invoice_date') or '-'}` | *Supply Date:* `{draft.get('date_of_supply') or '-'}`",
        f"🔄 *Reverse Charge:* `{draft.get('reverse_charge') or 'No'}` | *Period:* `{_md(draft.get('service_period') or 'N/A')}`",
        f"📍 *Place of Supply:* `{_md(pos)}`",
        "",
        f"👤 *Client:* *{_md(draft.get('client_name') or '-')}*",
        f"🏢 *Address:* {_md(draft.get('client_address') or '-')}",
        f"🏛 *GSTIN:* `{_md(draft.get('client_gstin') or 'Unregistered / N.A.')}`",
        "",
        "*Services & Verified SAC:*",
    ]
    svcs = draft.get("services") or []
    if not svcs:
        lines.append("_No services added yet._")
    else:
        for i, s in enumerate(svcs, start=1):
            lines.append(f"{i}. *{_md(s['description'])}*\n    SAC: `{s['sac']}` | Amount: `{format_inr(float(s['amount']))}`")

    lines.extend([
        "",
        f"Gross Service Value: `{format_inr(totals['gross'])}`",
        f"Less Discount: `{format_inr(totals['discount'])}`",
        f"Net Taxable Value: `{format_inr(totals['net_taxable'])}`",
    ])
    if totals["reverse_charge"]:
        lines.append("Tax: `Reverse Charge (Payable by Recipient)`")
    elif totals["is_intra_state"]:
        lines.append(f"CGST @ `{totals['cgst_rate']:g}%`: `{format_inr(totals['cgst'])}`")
        lines.append(f"SGST @ `{totals['sgst_rate']:g}%`: `{format_inr(totals['sgst'])}`")
        lines.append("IGST: `N.A.`")
    else:
        lines.append("CGST / SGST: `N.A.`")
        lines.append(f"IGST @ `{totals['igst_rate']:g}%`: `{format_inr(totals['igst'])}`")
    if totals["cess"] > 0:
        lines.append(f"Cess: `{format_inr(totals['cess'])}`")

    mode_tag = " _(Inclusive mode)_" if totals["tax_inclusive"] else ""
    lines.extend([
        f"💰 *GRAND TOTAL: {format_inr(totals['grand_total'])}*{mode_tag}",
        f"📝 _{totals['amount_in_words']}_",
    ])
    if comp["warnings"]:
        lines.append("")
        for w in comp["warnings"][:3]:
            lines.append(f"⚠️ _{_md(w)}_")
    if comp["optional_missing"]:
        opt_names = ", ".join(_OPTIONAL_LABELS[k].split(" (")[0] for k in comp["optional_missing"])
        lines.append(f"\nℹ️ *Optional missing:* {opt_names} — add karein ya Skip dabayein.")
    lines.extend([
        "━━━━━━━━━━━━━━━━━━━━━━",
        "Details check karein — edit bol/likh sakte hain ya PDF generate karein:",
    ])
    return "\n".join(lines)


def _summary_keyboard(draft: dict[str, Any] | None = None) -> dict[str, Any]:
    rows: list[list[dict[str, str]]] = [
        [{"text": "✅ Confirm & Generate Tax Invoice PDF", "callback_data": "inv:generate"}],
        [
            {"text": "➕ Add Service", "callback_data": "inv:add_service"},
            {"text": "💰 Discount / GST Rate", "callback_data": "inv:charges"},
        ],
        [
            {"text": "🔄 Toggle Inclusive/Exclusive", "callback_data": "inv:toggle_inc"},
            {"text": "📝 Edit Client / Dates", "callback_data": "inv:edit_info"},
        ],
    ]
    if draft and evaluate_invoice_completeness(draft)["optional_missing"]:
        rows.append([
            {"text": "⏭ Skip Optional", "callback_data": "inv:skip_opt"},
            {"text": "❌ Cancel", "callback_data": "inv:cancel"},
        ])
    else:
        rows.append([{"text": "❌ Cancel", "callback_data": "inv:cancel"}])
    return {"inline_keyboard": rows}


def _send_summary(chat_id: int, draft: dict[str, Any], message_id: int | None = None) -> None:
    txt = _format_summary(draft)
    kb = _summary_keyboard(draft)
    if message_id is not None:
        tg.edit_message_text(chat_id, message_id, txt, reply_markup=kb)
    else:
        tg.send_message(chat_id, txt, reply_markup=kb)


def _send_batch_summary(chat_id: int, user_id: int, sess: dict[str, Any], message_id: int | None = None) -> None:
    q = ensure_batch_queue(sess)
    sess["state"] = "BATCH_CONFIRM"
    save_user_session(user_id, sess)
    lines = [f"📦 *MULTI-INVOICE BATCH ({len(q)} GST Invoices)*", "━━━━━━━━━━━━━━━━━━━━━━"]
    kb: list[list[dict[str, str]]] = [[{"text": f"✅ Generate All {len(q)} PDFs & Sheet", "callback_data": "batch:gen_all"}]]
    grand = 0.0
    for i, d in enumerate(q):
        t = compute_gst_totals(d)
        grand += t["grand_total"]
        cl = d.get("client_name") or f"Client #{i+1}"
        lines.append(f"{i+1}. *{_md(cl)}* — `{len(d.get('services') or [])}` service(s) → *{format_inr(t['grand_total'])}*")
        kb.append([
            {"text": f"✏️ Edit #{i+1} ({cl[:18]})", "callback_data": f"batch:edit:{i}"},
            {"text": f"📄 Only #{i+1}", "callback_data": f"batch:only:{i}"},
        ])
    lines.extend(["━━━━━━━━━━━━━━━━━━━━━━", f"💰 *COMBINED TOTAL: {format_inr(grand)}*"])
    kb.append([{"text": "❌ Cancel All", "callback_data": "inv:cancel"}])
    if message_id is not None:
        tg.edit_message_text(chat_id, message_id, "\n".join(lines), reply_markup={"inline_keyboard": kb})
    else:
        tg.send_message(chat_id, "\n".join(lines), reply_markup={"inline_keyboard": kb})


def _execute_pdf_and_sheet(chat_id: int, user_id: int, user: dict[str, Any], draft: dict[str, Any], msg_id: int | None = None) -> None:
    comp = evaluate_invoice_completeness(draft)
    if not comp["ready_for_pdf"]:
        sess = get_user_session(user_id) or {"batch_queue": [draft], "active_idx": 0, "draft": draft, "history": []}
        sess["draft"] = draft
        sess["state"] = "COLLECTING"
        save_user_session(user_id, sess)
        _send_intake(chat_id, sess, comp, message_id=msg_id)
        return
    try:
        txt = "⏳ WTBC GST Tax Invoice PDF generate aur Google Sheet update ho rahi hai..."
        if msg_id is not None:
            tg.edit_message_text(chat_id, msg_id, txt, parse_mode="")
        else:
            tg.send_message(chat_id, txt, parse_mode="")
    except Exception:
        pass

    _assign_invoice_no(draft)
    pdf_bytes = generate_invoice_pdf_bytes(draft)
    filename = safe_pdf_filename(draft["invoice_no"], draft.get("client_name") or "Client")
    totals = compute_gst_totals(draft)
    created_by = f"{user.get('first_name', '')} ({user_id})".strip()

    sheet_status = ""
    kb_rows: list[list[dict[str, str]]] = []
    try:
        sres = log_invoice_to_sheet(draft, created_by=created_by)
        if sres.get("ok") and sres.get("sheet_url"):
            s_url = sres["sheet_url"]
            tag = "🆕 Google Sheet auto-created & invoice logged!" if sres.get("created_now") else "📊 Google Sheet updated!"
            sheet_status = f"\n{tag}\n{s_url}"
            kb_rows.append([{"text": "📊 Open Google Sheet", "url": s_url}])
        elif sres.get("ok") and sres.get("local_path"):
            sheet_status = "\n📊 Saved locally (local_invoices_preview.xlsx — /sheet bhejein)"
        elif sres.get("error"):
            sheet_status = f"\n⚠️ Sheet error: {sres['error']}"
    except Exception as exc:
        sheet_status = f"\n⚠️ Sheet failed: {exc}"

    kb_rows.append([
        {"text": "✏️ Edit / Revise This", "callback_data": "inv:revise"},
        {"text": "🆕 New Invoice", "callback_data": "inv:new"},
    ])
    tax_line = (
        f"CGST {totals['cgst_rate']:g}% + SGST {totals['sgst_rate']:g}%: {format_inr(totals['total_tax'])}"
        if totals["is_intra_state"]
        else f"IGST {totals['igst_rate']:g}%: {format_inr(totals['total_tax'])}"
    )
    tg.send_document(
        chat_id,
        filename,
        pdf_bytes,
        caption=(
            f"✅ TAX INVOICE Ready: {draft['invoice_no']}\n"
            f"Client: {draft.get('client_name') or '-'}\n"
            f"Net Taxable: {format_inr(totals['net_taxable'])}\n"
            f"{tax_line}\n"
            f"Grand Total: {format_inr(totals['grand_total'])}"
            f"{sheet_status}"
        ),
        parse_mode="",
        reply_markup={"inline_keyboard": kb_rows},
    )
    save_recent_invoice(draft)
    save_user_session(user_id, {"state": "COMPLETED", "batch_queue": [draft], "active_idx": 0, "draft": draft, "history": []})


def _execute_batch_pdfs(chat_id: int, user_id: int, user: dict[str, Any], queue: list[dict[str, Any]], msg_id: int | None = None) -> None:
    not_ready = [
        (i, d, evaluate_invoice_completeness(d))
        for i, d in enumerate(queue)
        if not evaluate_invoice_completeness(d)["ready_for_pdf"]
    ]
    if not_ready:
        i0, d0, comp0 = not_ready[0]
        sess = get_user_session(user_id) or {"batch_queue": queue, "active_idx": i0, "draft": d0, "history": []}
        sess["batch_queue"] = queue
        sess["active_idx"] = i0
        sess["draft"] = d0
        sess["state"] = "COLLECTING"
        save_user_session(user_id, sess)
        tg.send_message(chat_id, f"⚠️ Invoice #{i0+1} ({_md(d0.get('client_name') or 'Pending')}) abhi incomplete hai — pehle required details fill karein:")
        _send_intake(chat_id, sess, comp0)
        return
    valid = [d for d in queue if d.get("services")]
    if not valid:
        tg.send_message(chat_id, "⚠️ Kisi bhi invoice mein services nahi hain.")
        return
    try:
        m = f"⏳ {len(valid)} WTBC GST Invoice PDFs generate ho rahi hain..."
        if msg_id is not None:
            tg.edit_message_text(chat_id, msg_id, m, parse_mode="")
        else:
            tg.send_message(chat_id, m, parse_mode="")
    except Exception:
        pass

    pdfs = []
    for d in valid:
        _assign_invoice_no(d)
        pdfs.append((d, generate_invoice_pdf_bytes(d), safe_pdf_filename(d["invoice_no"], d.get("client_name") or "Client")))

    created_by = f"{user.get('first_name', '')} ({user_id})".strip()
    sheet_url, sheet_note = "", ""
    try:
        sres = log_batch_invoices_to_sheet(valid, created_by=created_by)
        if sres.get("ok") and sres.get("sheet_url"):
            sheet_url = sres["sheet_url"]
            sheet_note = f"\n📊 Google Sheet updated ({len(valid)} invoices logged!)\n{sheet_url}"
        elif sres.get("ok") and sres.get("local_path"):
            sheet_note = f"\n📊 Local Sheet updated ({len(valid)} invoices)"
        elif sres.get("error"):
            sheet_note = f"\n⚠️ Sheet error: {sres['error']}"
    except Exception as exc:
        sheet_note = f"\n⚠️ Sheet failed: {exc}"

    for i, (d, pb, fn) in enumerate(pdfs):
        t = compute_gst_totals(d)
        save_recent_invoice(d)
        kb = []
        if i == len(pdfs) - 1:
            if sheet_url:
                kb.append([{"text": "📊 Open Google Sheet", "url": sheet_url}])
            kb.append([{"text": "🆕 New Invoice", "callback_data": "inv:new"}])
        tg.send_document(
            chat_id, fn, pb,
            caption=f"✅ [{i+1}/{len(pdfs)}] {d['invoice_no']} — {d.get('client_name')}\nGrand Total: {format_inr(t['grand_total'])}{sheet_note if i == len(pdfs)-1 else ''}",
            parse_mode="",
            reply_markup={"inline_keyboard": kb} if kb else None,
        )
    save_user_session(user_id, {"state": "COMPLETED", "batch_queue": valid, "active_idx": 0, "draft": valid[0], "history": []})


def _prompt_extraction_confirm(chat_id: int, user_id: int, sess: dict[str, Any], extracted: dict[str, Any]) -> None:
    sess["extracted_pending"] = extracted
    sess["state"] = "WAIT_DOC_CONFIRM"
    save_user_session(user_id, sess)
    lines = [
        "📄 *UPLOADED DOCUMENT INSIGHTS*",
        "━━━━━━━━━━━━━━━━━━━━━━",
        f"💡 {_md(extracted.get('insights_summary') or 'Invoice details extracted.')}",
    ]
    for w in (extracted.get("warnings") or [])[:4]:
        lines.append(f"⚠️ _{_md(w)}_")
    for idx, inv in enumerate(extracted.get("invoices") or [], start=1):
        lines.append(f"\n*[{idx}] {_md(inv.get('client_name') or 'Client')}*")
        if inv.get("client_gstin"):
            lines.append(f"   GSTIN: `{inv['client_gstin']}` | PoS: `{_md(inv.get('place_of_supply') or inv.get('client_state') or '-')}`")
        for si, s in enumerate(inv.get("services") or [], start=1):
            sac = lookup_sac_for_service(s.get("description", ""), explicit_sac=s.get("explicit_sac"))["sac"]
            lines.append(f"  {si}. {_md(s.get('description'))} [SAC `{sac}`] — `₹{s.get('amount', 0)}`")
    lines.extend(["━━━━━━━━━━━━━━━━━━━━━━", "Correction ho toh *voice/text* bhejein, ya neeche *Confirm* dabayein:"])
    kb = {"inline_keyboard": [[{"text": "✅ Confirm & Prepare Invoice(s)", "callback_data": "ext:confirm"}], [{"text": "❌ Discard", "callback_data": "ext:cancel"}]]}
    tg.send_message(chat_id, "\n".join(lines), reply_markup=kb)


def _promote_extracted(chat_id: int, user_id: int, sess: dict[str, Any]) -> None:
    ext = sess.get("extracted_pending") or {}
    invs = ext.get("invoices") or []
    sess["extracted_pending"] = None
    if not invs:
        sess["state"] = None
        save_user_session(user_id, sess)
        tg.send_message(chat_id, "⚠️ Koi invoice data nahi mila.")
        return
    ts = InvoiceToolSession(sess)
    ts.execute("upsert_multiple_invoices", {"invoices": invs})
    q = ensure_batch_queue(sess)
    if len(q) > 1:
        _send_batch_summary(chat_id, user_id, sess)
    else:
        comp = evaluate_invoice_completeness(sess["draft"])
        if not comp["ready_for_pdf"]:
            sess["state"] = "COLLECTING"
            save_user_session(user_id, sess)
            _send_intake(chat_id, sess, comp)
        else:
            sess["state"] = "CONFIRM"
            save_user_session(user_id, sess)
            _send_summary(chat_id, sess["draft"])


def _run_agent_turn(chat_id: int, user_id: int, user: dict[str, Any], sess: dict[str, Any], text: str | None = None, audio_bytes: bytes | None = None, mime_type: str = "audio/ogg") -> None:
    ensure_batch_queue(sess)
    heard_raw = ""
    is_voice = audio_bytes is not None
    if is_voice:
        try:
            heard_raw, _ = transcribe_voice(audio_bytes, mime_type=mime_type)
        except Exception:
            tg.send_message(chat_id, "⚠️ AI service abhi busy hai ya STT keys missing hain. Dubara bolein ya type karein.")
            return
        if is_asr_noise(heard_raw):
            tg.send_message(chat_id, "⚠️ Voice clear nahi sunai di. Dubara bolein ya type karein.")
            return
        text_in = heard_raw.strip()
    else:
        text_in = (text or "").strip()

    # Deterministic auto-fresh guard: COMPLETED + new bill request (without editing/naming previous client)
    if sess.get("state") == "COMPLETED":
        prev_client = str((sess.get("draft") or {}).get("client_name") or "")
        if _looks_like_fresh_bill_intent(text_in, prev_client):
            sess["prev_draft"] = copy.deepcopy(sess.get("draft"))
            fresh = new_empty_invoice_draft()
            sess["batch_queue"] = [fresh]
            sess["active_idx"] = 0
            sess["draft"] = fresh
            sess["state"] = "COLLECTING"
            sess["history"] = []

    ts = InvoiceToolSession(sess)
    res = run_invoice_agent(
        draft=sess["draft"], history=sess.get("history"), tool_executor=ts.execute,
        text=text_in, audio_bytes=None, mime_type=mime_type,
        state=sess.get("state"), batch_queue=sess.get("batch_queue"),
    )
    if not res.get("ok"):
        tg.send_message(chat_id, "⚠️ AI service abhi busy hai ya API keys missing hain. `/new` se step-by-step banayein.")
        return
    if res.get("noise_rejected"):
        tg.send_message(chat_id, "⚠️ Voice clear nahi sunai di. Dubara bolein ya type karein.")
        return

    transcript = str(res.get("transcript") or text_in or "").strip()
    heard = f"🎤 *Suna:* _{_md(transcript)}_\n" if (is_voice and transcript) else ""
    upd_line = f"✅ *Updated:* {_md(', '.join(ts.updates[:6]))}" if ts.updates else ""

    if res.get("provider") == "tier0_guard" and not ts.mutated:
        tg.send_message(chat_id, f"{heard}{res.get('reply')}")
        return

    if ts.ui.get("generate_batch"):
        if heard or upd_line:
            tg.send_message(chat_id, f"{heard}{upd_line}".strip())
        _execute_batch_pdfs(chat_id, user_id, user, ensure_batch_queue(sess))
        return
    if ts.ui.get("generate_pdf"):
        if heard or upd_line:
            tg.send_message(chat_id, f"{heard}{upd_line}".strip())
        _execute_pdf_and_sheet(chat_id, user_id, user, sess["draft"])
        return
    if ts.ui.get("show_batch") or (len(ensure_batch_queue(sess)) > 1 and ts.mutated):
        _push_history(sess, transcript, f"Showed batch ({len(ensure_batch_queue(sess))} invoices)")
        _send_batch_summary(chat_id, user_id, sess)
        return
    if ts.ui.get("sac_results") and not ts.mutated:
        sr = ts.ui["sac_results"]
        lines = [f"{heard}🔍 *SAC Codes for `{_md(sr['query'])}`:*"]
        for r in sr["results"][:8]:
            lines.append(f"• *{_md(r['label'])}* → SAC `{r['sac']}` (`{r['gst_rate']:g}% GST`)")
        _push_history(sess, transcript, f"Listed SAC codes for {sr['query']}")
        save_user_session(user_id, sess)
        tg.send_message(chat_id, "\n".join(lines))
        return

    comp = evaluate_invoice_completeness(sess["draft"])

    # If required fields are still missing after reset/mutation/show_intake -> Smart Intake Card (never dump stale/incomplete invoice!)
    if ts.ui.get("show_intake") or ts.ui.get("reset") or (ts.mutated and not comp["ready_for_pdf"]):
        sess["state"] = "COLLECTING"
        _push_history(sess, transcript, f"Asked missing required: {comp['required_missing']} pending={comp['pending_amount_services']}")
        save_user_session(user_id, sess)
        if heard or upd_line:
            tg.send_message(chat_id, f"{heard}{upd_line}".strip())
        _send_intake(chat_id, sess, comp)
        return

    if res.get("reply") and not ts.updates:
        if not comp["ready_for_pdf"] and sess.get("state") != "COMPLETED":
            sess["state"] = "COLLECTING"
        _push_history(sess, transcript, res["reply"])
        save_user_session(user_id, sess)
        tg.send_message(chat_id, f"{heard}{_md(res['reply'])}")
        return

    # Prevent blank 'Updated:' / stale COMPLETED fall-through
    if not ts.updates and not res.get("reply"):
        if sess.get("state") == "COLLECTING" or not comp["ready_for_pdf"]:
            sess["state"] = "COLLECTING"
            _push_history(sess, transcript, f"Re-prompted missing: {comp['required_missing']}")
            save_user_session(user_id, sess)
            if heard:
                tg.send_message(chat_id, heard.strip())
            _send_intake(chat_id, sess, comp)
            return
        _push_history(sess, transcript, "No change detected")
        save_user_session(user_id, sess)
        msg_no_chg = f"{heard}ℹ️ Kuch change nahi hua. Edit karne ke liye specific change bolein (e.g. 'discount 5000 karo'), ya naya banane ke liye `/new` likhein."
        tg.send_message(chat_id, msg_no_chg)
        return

    sess["state"] = "CONFIRM"
    _push_history(sess, transcript, f"Updated: {', '.join(ts.updates[:4])}; opt_missing={comp['optional_missing']}")
    save_user_session(user_id, sess)
    if heard or upd_line:
        tg.send_message(chat_id, f"{heard}{upd_line}".strip())
    _send_summary(chat_id, sess["draft"])


def _handle_doc_or_photo(msg: dict[str, Any]) -> None:
    user = msg.get("from") or {}
    user_id = user.get("id")
    chat_id = (msg.get("chat") or {}).get("id")
    if not chat_id:
        return
    if not is_authorized(user_id):
        tg.send_message(chat_id, "Access Denied: Authorized WTBC Beyond Marketing LLP staff only.")
        return
    caption = (msg.get("caption") or "").strip()
    if msg.get("photo"):
        file_id, filename, mime_type, size = msg["photo"][-1]["file_id"], "photo.jpg", "image/jpeg", int(msg["photo"][-1].get("file_size") or 0)
    else:
        doc = msg["document"]
        file_id, filename, mime_type, size = doc["file_id"], doc.get("file_name") or "file", doc.get("mime_type") or "", int(doc.get("file_size") or 0)
    if size > MAX_DOC_BYTES:
        tg.send_message(chat_id, "⚠️ File 8 MB se badi hai. Chhoti file bhejein.")
        return
    tg.send_message(chat_id, "🔍 File read karke GST invoice details extract ho rahi hain...", parse_mode="")
    raw, _ = tg.download_file_bytes(file_id)
    ext = extract_invoice_document(raw, mime_type=mime_type, filename=filename, caption=caption)
    if not ext.get("ok"):
        tg.send_message(chat_id, f"⚠️ Extract error: `{ext.get('error')}`")
        return
    sess = get_user_session(user_id) or {"state": None, "draft": new_empty_invoice_draft(), "history": []}
    _prompt_extraction_confirm(chat_id, user_id, sess, ext)


def _handle_message(msg: dict[str, Any]) -> None:
    if msg.get("photo") or msg.get("document"):
        _handle_doc_or_photo(msg)
        return

    user = msg.get("from") or {}
    user_id = user.get("id")
    chat_id = (msg.get("chat") or {}).get("id")
    if not chat_id:
        return
    if not is_authorized(user_id):
        tg.send_message(chat_id, "Access Denied: Authorized WTBC Beyond Marketing LLP staff only.")
        return

    sess = get_user_session(user_id) or {"state": None, "draft": new_empty_invoice_draft(), "history": []}
    ensure_batch_queue(sess)

    # Voice note
    if msg.get("voice") or msg.get("audio"):
        v = msg.get("voice") or msg.get("audio")
        if int(v.get("duration") or 0) > MAX_VOICE_SECONDS or int(v.get("file_size") or 0) > MAX_VOICE_BYTES:
            tg.send_message(chat_id, f"⚠️ Voice note max `{MAX_VOICE_SECONDS} sec` (2 MB).")
            return
        audio_bytes, _ = tg.download_file_bytes(v["file_id"])
        if sess.get("state") == "WAIT_DOC_CONFIRM":
            tr, _ = transcribe_voice(audio_bytes, mime_type=v.get("mime_type") or "audio/ogg")
            if tr.lower().strip(" .!") in {"ok", "confirm", "haan", "yes", "sahi hai"}:
                _promote_extracted(chat_id, user_id, sess)
            else:
                upd = apply_extraction_correction(sess.get("extracted_pending") or {}, tr)
                _prompt_extraction_confirm(chat_id, user_id, sess, upd)
            return
        _run_agent_turn(chat_id, user_id, user, sess, audio_bytes=audio_bytes, mime_type=v.get("mime_type") or "audio/ogg")
        return

    text = (msg.get("text") or "").strip()
    if not text:
        return
    cmd = text.split()[0].lower().split("@")[0] if text.startswith("/") else ""

    if cmd in {"/start", "/help"}:
        s_url = get_cached_sheet_url() or "_Pehle invoice par auto-create hogi_"
        tg.send_message(
            chat_id,
            "🏢 *WTBC BEYOND MARKETING LLP — GST Tax Invoice Bot*\n\n"
            f"Google Sheet: {s_url}\n\n"
            "*Voice / Text / Photo / PDF / Excel:*\n"
            "Seedha Hindi ya English mein client details + service + price bolein/likhein — SAC code, GST (CGST+SGST ya IGST), aur exact Tax Invoice PDF automatically ready ho jayega!\n\n"
            "*Commands:*\n"
            "• `/new` — Naya GST Tax Invoice shuru karein\n"
            "• `/sac <service>` — Verified CBIC SAC code dekhein (e.g. `/sac ai automation`)\n"
            "• `/sheet` — Google Sheet link dekhein\n"
            "• `/status` — System status\n"
            "• `/cancel` — Draft cancel karein",
        )
        return

    if cmd == "/status":
        tg.send_message(
            chat_id,
            "📊 *WTBC Bot Status*\n"
            f"• Authorized Users: `{len(get_allowed_user_ids())}`\n"
            f"• Supplier State: `Rajasthan / 08`\n"
            f"• Invoice Format: `WTBC/<FY>/<SEQ>`\n"
            f"• Google Sheet: {get_cached_sheet_url() or 'Not created yet (/sheet)'}",
        )
        return

    if cmd == "/sac":
        q = text[len(text.split()[0]):].strip()
        hits = search_sac_catalog(q)
        if not hits:
            tg.send_message(chat_id, f"Koi SAC match nahi mila for `{_md(q)}`.")
            return
        lines = [f"📚 *SAC Codes{f' ({_md(q)})' if q else ''}:*"]
        for h in hits[:12]:
            lines.append(f"• *{_md(h['label'])}* → `{h['sac']}` (`{h['gst_rate']:g}%`)")
        tg.send_message(chat_id, "\n".join(lines))
        return

    if cmd == "/sheet":
        if not sheets_configured():
            b, _ = ensure_local_sheet_bytes()
            tg.send_document(chat_id, "WTBC_Invoices_Preview.xlsx", b, caption="📊 Local WTBC Invoices Sheet Preview", parse_mode="")
            return
        res = ensure_sheet_created()
        if res.get("ok") and res.get("sheet_url"):
            u = res["sheet_url"]
            tg.send_message(chat_id, f"📊 *WTBC Google Sheet Ready:*\n{u}", parse_mode="", reply_markup={"inline_keyboard": [[{"text": "📊 Open Google Sheet", "url": u}]]})
        else:
            tg.send_message(chat_id, f"❌ Sheet error: {res.get('error')}", parse_mode="")
        return

    if cmd == "/cancel":
        clear_user_session(user_id)
        tg.send_message(chat_id, "❌ Draft cancelled. Naya banane ke liye `/new` likhein.")
        return

    if cmd == "/new":
        d = new_empty_invoice_draft()
        prev = sess.get("draft") if (sess.get("draft") or {}).get("client_name") else sess.get("prev_draft")
        new_sess = {"state": "COLLECTING", "batch_queue": [d], "active_idx": 0, "draft": d, "prev_draft": prev, "history": []}
        save_user_session(user_id, new_sess)
        _send_intake(chat_id, new_sess, evaluate_invoice_completeness(d))
        return

    st = sess.get("state")
    if st == "WAIT_DOC_CONFIRM":
        if text.lower().strip(" .!") in {"ok", "okay", "confirm", "haan", "yes", "sahi hai"}:
            _promote_extracted(chat_id, user_id, sess)
        elif text.lower() in {"cancel", "discard"}:
            sess["extracted_pending"] = None
            sess["state"] = None
            save_user_session(user_id, sess)
            tg.send_message(chat_id, "❌ Upload discarded.")
        else:
            upd = apply_extraction_correction(sess.get("extracted_pending") or {}, text)
            _prompt_extraction_confirm(chat_id, user_id, sess, upd)
        return

    if st == "WAIT_ADD_SERVICE":
        parts = [p.strip() for p in text.split("|")]
        if len(parts) >= 2:
            desc = parts[0]
            amt = float(re.sub(r"[^\d.]", "", parts[1]) or 0)
            exp_sac = parts[2] if len(parts) >= 3 else None
            si = lookup_sac_for_service(desc, explicit_sac=exp_sac)
            sess["draft"].setdefault("services", []).append({"description": desc, "sac": si["sac"], "sac_description": si["sac_description"], "amount": amt})
            comp = evaluate_invoice_completeness(sess["draft"])
            sess["state"] = "CONFIRM" if comp["ready_for_pdf"] else "COLLECTING"
            save_user_session(user_id, sess)
            if comp["ready_for_pdf"]:
                _send_summary(chat_id, sess["draft"])
            else:
                _send_intake(chat_id, sess, comp)
            return
        sess["state"] = "COLLECTING" if not evaluate_invoice_completeness(sess["draft"])["ready_for_pdf"] else "CONFIRM"
        save_user_session(user_id, sess)

    if st == "WAIT_CHARGES":
        low = text.lower()
        d = sess["draft"]
        if "%" in low:
            m = re.search(r"(\d+(?:\.\d+)?)\s*%", low)
            if m:
                if "gst" in low:
                    d["gst_rate"] = float(m.group(1))
                else:
                    d["discount_percent"] = float(m.group(1))
                    d["discount"] = 0.0
        else:
            m = re.search(r"(\d+(?:\.\d+)?)", low)
            if m:
                if "gst" in low:
                    d["gst_rate"] = float(m.group(1))
                else:
                    d["discount_percent"] = 0.0
                    d["discount"] = float(m.group(1))
        sess["state"] = "CONFIRM"
        save_user_session(user_id, sess)
        _send_summary(chat_id, d)
        return

    _run_agent_turn(chat_id, user_id, user, sess, text=text)


def _handle_callback(cb: dict[str, Any]) -> None:
    user = cb.get("from") or {}
    user_id = user.get("id")
    msg = cb.get("message") or {}
    chat_id = (msg.get("chat") or {}).get("id")
    msg_id = msg.get("message_id")
    data = cb.get("data") or ""
    if not is_authorized(user_id):
        tg.answer_callback_query(cb["id"], "Access Denied", show_alert=True)
        return
    tg.answer_callback_query(cb["id"])
    sess = get_user_session(user_id) or {"state": "CONFIRM", "draft": new_empty_invoice_draft()}
    q = ensure_batch_queue(sess)
    d = sess["draft"]

    if data == "ext:confirm":
        _promote_extracted(chat_id, user_id, sess)
    elif data == "ext:cancel":
        sess["extracted_pending"] = None
        sess["state"] = None
        save_user_session(user_id, sess)
        tg.edit_message_text(chat_id, msg_id, "❌ Upload discarded.")
    elif data == "batch:gen_all":
        _execute_batch_pdfs(chat_id, user_id, user, q, msg_id=msg_id)
    elif data.startswith("batch:edit:"):
        idx = int(data.split(":")[2])
        if 0 <= idx < len(q):
            sess["active_idx"], sess["draft"], sess["state"] = idx, q[idx], "CONFIRM"
            save_user_session(user_id, sess)
            _send_summary(chat_id, q[idx])
    elif data.startswith("batch:only:"):
        idx = int(data.split(":")[2])
        if 0 <= idx < len(q):
            _execute_pdf_and_sheet(chat_id, user_id, user, q[idx], msg_id=msg_id)
    elif data == "inv:generate":
        _execute_pdf_and_sheet(chat_id, user_id, user, d, msg_id=msg_id)
    elif data == "inv:add_service":
        sess["state"] = "WAIT_ADD_SERVICE"
        save_user_session(user_id, sess)
        tg.send_message(chat_id, "Format: `Service Description | Amount | Optional SAC`\n_(Example: `AI Automation Agent | 45000`)_")
    elif data == "inv:charges":
        sess["state"] = "WAIT_CHARGES"
        save_user_session(user_id, sess)
        tg.send_message(chat_id, "Discount ya GST rate likhein:\n_(Example: `5000`, `10%`, ya `GST 18%`)_")
    elif data == "inv:toggle_inc":
        d["tax_inclusive"] = not bool(d.get("tax_inclusive"))
        save_user_session(user_id, sess)
        _send_summary(chat_id, d, message_id=msg_id)
    elif data == "inv:edit_info":
        tg.send_message(chat_id, "Seedha voice/text se edit bhejein, e.g.:\n`Client address Plot 12 Malviya Nagar Jaipur, GSTIN 08..., Service Period Dec 2026`")
    elif data == "inv:revise":
        if d.get("invoice_no"):
            d["_is_revision"] = True
        sess["state"] = "CONFIRM"
        save_user_session(user_id, sess)
        _send_summary(chat_id, d)
    elif data == "inv:skip_opt":
        skipped = list(d.get("skipped_optional") or [])
        for fk in ("client_address", "client_gstin", "service_period"):
            if fk not in skipped and not str(d.get(fk) or "").strip():
                skipped.append(fk)
                if fk == "client_gstin":
                    d["client_gstin"] = "Unregistered / N.A."
        d["skipped_optional"] = skipped
        save_user_session(user_id, sess)
        _send_summary(chat_id, d, message_id=msg_id)
    elif data == "inv:load_prev":
        prev = sess.get("prev_draft")
        if prev:
            sess["batch_queue"] = [prev]
            sess["active_idx"] = 0
            sess["draft"] = prev
            sess["state"] = "CONFIRM"
            save_user_session(user_id, sess)
            _send_summary(chat_id, prev, message_id=msg_id)
        else:
            tg.send_message(chat_id, "⚠️ Koi previous invoice available nahi hai.")
    elif data == "inv:new":
        fresh = new_empty_invoice_draft()
        prev = d if d.get("client_name") else sess.get("prev_draft")
        new_sess = {"state": "COLLECTING", "batch_queue": [fresh], "active_idx": 0, "draft": fresh, "prev_draft": prev, "history": []}
        save_user_session(user_id, new_sess)
        _send_intake(chat_id, new_sess, evaluate_invoice_completeness(fresh))
    elif data == "inv:cancel":
        clear_user_session(user_id)
        tg.edit_message_text(chat_id, msg_id, "❌ Draft cancelled. `/new` se naya shuru karein.")


def process_telegram_update(update: dict[str, Any]) -> None:
    if not claim_update_id(update.get("update_id")):
        return
    if "message" in update:
        _handle_message(update["message"])
    elif "callback_query" in update:
        _handle_callback(update["callback_query"])
