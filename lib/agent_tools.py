"""
Deterministic Business Tools & Tool Declarations for WTBC Beyond Marketing LLP GST Invoice Agent.

The LLM can NEVER invent SAC codes, GST rates, state codes, or totals — all mapping & math
happens strictly inside `lib/gst_engine.py`.
"""

from __future__ import annotations

import copy
import re
from datetime import datetime, timedelta
from typing import Any

from lib.gst_engine import (
    clean_gstin,
    compute_gst_totals,
    detect_gstin_state_mismatch,
    format_inr,
    format_state_display,
    is_unregistered_marker,
    is_valid_gstin,
    lookup_sac_for_service,
    resolve_state_and_code,
    search_sac_catalog,
)
from lib.sheets_client import lookup_invoices_from_sheet
from lib.storage import IST, find_invoices_for_client

_MONTH_RE = (
    r"jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|"
    r"aug(?:ust)?|sep(?:t|tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?"
)
_ASR_NOISE = {"you", "you.", "thank you", "thank you.", "thanks", "thanks.", "hmm", "uh", "um", "oh", "ah", "ok."}


def is_asr_noise(text: str | None) -> bool:
    s = (text or "").strip().lower()
    if not s or s in _ASR_NOISE:
        return True
    return len(re.sub(r"[^a-z0-9]", "", s)) < 2


def normalize_date_ddmmyyyy(raw: str | None) -> str | None:
    s = (raw or "").strip()
    if not s:
        return None
    low = s.lower()
    if re.fullmatch(r"\s*(?:today|aaj)\s*", low):
        return datetime.now(IST).strftime("%d/%m/%Y")
    if re.fullmatch(r"\s*(?:yesterday|kal)\s*", low):
        return (datetime.now(IST) - timedelta(days=1)).strftime("%d/%m/%Y")
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", s):
        try:
            return datetime.strptime(s, "%Y-%m-%d").strftime("%d/%m/%Y")
        except ValueError:
            pass
    cleaned = re.sub(r"\b(\d{1,2})(?:st|nd|rd|th|\.|,)+\s*", r"\1 ", s, flags=re.IGNORECASE)
    cleaned = re.sub(r"\bsept\b", "Sep", cleaned.replace(",", " "), flags=re.IGNORECASE)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .-/")
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%y", "%d-%m-%y", "%d %b %Y", "%d %B %Y", "%d-%b-%Y", "%d-%B-%Y"):
        try:
            return datetime.strptime(cleaned, fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    m_named = re.search(rf"\b(\d{{1,2}})(?:st|nd|rd|th|\.)?\s+(?:of\s+)?({_MONTH_RE})(?:\s*,?\s*(\d{{4}}))?\b", s, re.IGNORECASE)
    if m_named:
        yr = m_named.group(3) or str(datetime.now(IST).year)
        try:
            return datetime.strptime(f"{int(m_named.group(1))} {m_named.group(2)} {yr}", "%d %B %Y").strftime("%d/%m/%Y")
        except ValueError:
            try:
                return datetime.strptime(f"{int(m_named.group(1))} {m_named.group(2)} {yr}", "%d %b %Y").strftime("%d/%m/%Y")
            except ValueError:
                pass
    return s


def new_empty_invoice_draft() -> dict[str, Any]:
    today = datetime.now(IST).strftime("%d/%m/%Y")
    return {
        "invoice_no": "",
        "invoice_date": today,
        "date_of_supply": today,
        "reverse_charge": "No",
        "service_period": "",
        "place_of_supply": "",
        "place_of_supply_code": "",
        "client_name": "",
        "client_address": "",
        "client_gstin": "",
        "client_state": "",
        "client_state_code": "",
        "delivery_location": "",
        "services": [],  # list of {description, sac, sac_description, amount}
        "discount": 0.0,
        "discount_percent": 0.0,
        "gst_rate": 18.0,
        "cess_rate": 0.0,
        "cess_amount": 0.0,
        "tax_inclusive": False,
        "skipped_fields": [],
        "skipped_optional": [],
        "validation_warnings": [],
    }


def ensure_batch_queue(sess: dict[str, Any]) -> list[dict[str, Any]]:
    q = sess.get("batch_queue")
    if not isinstance(q, list) or not q:
        single = sess.get("draft")
        if not isinstance(single, dict):
            single = new_empty_invoice_draft()
        q = [single]
        sess["batch_queue"] = q
        sess["active_idx"] = 0
    idx = int(sess.get("active_idx") or 0)
    if idx < 0 or idx >= len(q):
        idx = 0
    sess["active_idx"] = idx
    sess["draft"] = q[idx]
    return q


def evaluate_invoice_completeness(draft: dict[str, Any]) -> dict[str, Any]:
    """
    3-tier systematic GST Tax Invoice completeness check:
    - required_missing: blocks PDF generation (client_name, services, service_amount, place_of_supply)
    - optional_missing: asked once as recommended reminder, skippable (client_address, client_gstin, service_period)
    - warnings: GSTIN format errors or GSTIN-vs-state mismatches
    """
    required_missing: list[str] = []
    if not str(draft.get("client_name") or "").strip():
        required_missing.append("client_name")

    svcs = draft.get("services") or []
    pending_amt_svcs: list[str] = []
    if not svcs:
        required_missing.append("services")
    else:
        for s in svcs:
            if float(s.get("amount") or 0) <= 0:
                pending_amt_svcs.append(str(s.get("description") or "Service").strip())
        if pending_amt_svcs:
            required_missing.append("service_amount")

    raw_gstin = str(draft.get("client_gstin") or "").strip()
    valid_gstin = raw_gstin if is_valid_gstin(raw_gstin) else None
    _, pos_code = resolve_state_and_code(
        state_input=draft.get("place_of_supply") or draft.get("client_state"),
        gstin=valid_gstin,
        address=draft.get("client_address"),
    )
    if not pos_code:
        required_missing.append("place_of_supply")

    skipped = {str(x).strip().lower() for x in (draft.get("skipped_optional") or [])}
    optional_missing: list[str] = []
    if "client_address" not in skipped and not str(draft.get("client_address") or "").strip():
        optional_missing.append("client_address")
    if "client_gstin" not in skipped and not raw_gstin:
        optional_missing.append("client_gstin")
    if "service_period" not in skipped and not str(draft.get("service_period") or "").strip():
        optional_missing.append("service_period")

    return {
        "ready_for_pdf": not required_missing,
        "required_missing": required_missing,
        "pending_amount_services": pending_amt_svcs,
        "optional_missing": optional_missing,
        "warnings": list(draft.get("validation_warnings") or []),
    }


def missing_required_fields(draft: dict[str, Any]) -> list[str]:
    return evaluate_invoice_completeness(draft)["required_missing"]


TOOL_SPECS: list[dict[str, Any]] = [
    {
        "name": "update_invoice_info",
        "description": "Set or update WTBC Tax Invoice particulars & Bill To / Recipient details: invoice_date, date_of_supply, reverse_charge ('Yes'/'No'), service_period, place_of_supply, client_name, client_address, client_gstin, client_state, delivery_location. Pass target_client if editing one invoice in a multi-invoice batch.",
        "parameters": {
            "type": "object",
            "properties": {
                "target_client": {"type": "string"},
                "invoice_date": {"type": "string", "description": "DD/MM/YYYY or 'today'"},
                "date_of_supply": {"type": "string", "description": "DD/MM/YYYY or 'today'"},
                "reverse_charge": {"type": "string", "description": "'Yes' or 'No'"},
                "service_period": {"type": "string", "description": "e.g. '01 Dec 2026 to 31 Dec 2026' or 'December 2026'"},
                "place_of_supply": {"type": "string", "description": "State name or code e.g. 'Rajasthan' or 'Maharashtra / 27'"},
                "client_name": {"type": "string"},
                "client_address": {"type": "string"},
                "client_gstin": {"type": "string"},
                "client_state": {"type": "string"},
                "delivery_location": {"type": "string"},
            },
        },
    },
    {
        "name": "add_services",
        "description": "Add 1 or more services to the invoice. If the manager mentioned service(s) WITHOUT stating their price yet, pass amount=0 so the bot remembers the services & SAC codes and asks for the amounts. SAC code is auto-mapped from CBIC catalog (digital marketing/ads/brand mgmt -> 998361, AI automation/AI dev/web dev -> 998314, UI/UX & graphic design -> 998391, SEO/IT consulting -> 998313, hosting -> 998315, video production -> 999612). Pass explicit_sac only if manager specified a custom SAC.",
        "parameters": {
            "type": "object",
            "properties": {
                "target_client": {"type": "string"},
                "services": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "description": {"type": "string", "description": "Actual service supplied"},
                            "amount": {"type": "number", "description": "Taxable value (INR) entered by manager, or 0 if not yet given"},
                            "explicit_sac": {"type": "string", "description": "Optional explicit 4/6-digit SAC override"},
                        },
                        "required": ["description"],
                    },
                },
            },
            "required": ["services"],
        },
    },
    {
        "name": "skip_optional_fields",
        "description": "Mark optional/recommended invoice fields as skipped when manager says 'skip', 'baad mein', 'nahi chahiye', or 'unregistered' for address/GSTIN/service period.",
        "parameters": {
            "type": "object",
            "properties": {
                "fields": {
                    "type": "array",
                    "items": {"type": "string", "enum": ["client_address", "client_gstin", "service_period"]},
                    "description": "Specific optional fields to skip; omit/empty to skip all remaining optional fields.",
                },
            },
        },
    },
    {
        "name": "modify_or_remove_services",
        "description": "Edit service description, SAC code, taxable amount, or delete a service line by 1-based index OR name.",
        "parameters": {
            "type": "object",
            "properties": {
                "target_client": {"type": "string"},
                "changes": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "index": {"type": "integer"},
                            "match_text": {"type": "string"},
                            "new_description": {"type": "string"},
                            "new_amount": {"type": "number"},
                            "new_sac": {"type": "string"},
                            "remove": {"type": "boolean"},
                        },
                    },
                },
            },
            "required": ["changes"],
        },
    },
    {
        "name": "set_discount_and_tax",
        "description": "Set discount (flat INR or %), custom GST rate (default 18%, or 0/5/12/28), cess (rate % or flat INR), or tax_inclusive flag (true if manager gave GST-inclusive final amounts).",
        "parameters": {
            "type": "object",
            "properties": {
                "target_client": {"type": "string"},
                "discount_inr": {"type": "number"},
                "discount_percent": {"type": "number"},
                "gst_rate": {"type": "number"},
                "cess_rate": {"type": "number"},
                "cess_amount": {"type": "number"},
                "tax_inclusive": {"type": "boolean"},
            },
        },
    },
    {
        "name": "upsert_multiple_invoices",
        "description": "Create 2 or more independent WTBC GST Tax Invoices from a single voice note or message describing multiple clients.",
        "parameters": {
            "type": "object",
            "properties": {
                "shared_service_period": {"type": "string"},
                "shared_invoice_date": {"type": "string"},
                "invoices": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "client_name": {"type": "string"},
                            "client_address": {"type": "string"},
                            "client_gstin": {"type": "string"},
                            "client_state": {"type": "string"},
                            "place_of_supply": {"type": "string"},
                            "service_period": {"type": "string"},
                            "date_of_supply": {"type": "string"},
                            "discount_inr": {"type": "number"},
                            "discount_percent": {"type": "number"},
                            "gst_rate": {"type": "number"},
                            "tax_inclusive": {"type": "boolean"},
                            "services": {
                                "type": "array",
                                "items": {
                                    "type": "object",
                                    "properties": {
                                        "description": {"type": "string"},
                                        "amount": {"type": "number"},
                                        "explicit_sac": {"type": "string"},
                                    },
                                    "required": ["description", "amount"],
                                },
                            },
                        },
                        "required": ["client_name", "services"],
                    },
                },
            },
            "required": ["invoices"],
        },
    },
    {
        "name": "lookup_sac_code",
        "description": "Look up verified CBIC Indian GST SAC codes for any marketing, AI, web dev, or design service WITHOUT modifying the active invoice.",
        "parameters": {
            "type": "object",
            "properties": {"query": {"type": "string"}},
            "required": ["query"],
        },
    },
    {
        "name": "load_client_invoice",
        "description": "Fetch an existing client's previously issued WTBC GST invoice from Redis or Google Sheets so it can be viewed, revised, or re-issued.",
        "parameters": {
            "type": "object",
            "properties": {"client_name": {"type": "string"}},
            "required": ["client_name"],
        },
    },
    {
        "name": "show_invoice",
        "description": "Show the current live GST Tax Invoice summary card with SAC codes, taxable values, CGST/SGST or IGST breakup, grand total, and edit buttons.",
        "parameters": {"type": "object", "properties": {}},
    },
    {
        "name": "generate_pdf_and_update_sheet",
        "description": "Generate and send the final WTBC Beyond Marketing LLP GST Tax Invoice PDF(s) and log to Google Sheet ONLY when required fields (client_name, services, amount>0, place_of_supply/state) are complete. Pass scope='all' for multi-invoice batches.",
        "parameters": {
            "type": "object",
            "properties": {"scope": {"type": "string", "description": "'active' or 'all'"}},
        },
    },
    {
        "name": "start_new_invoice",
        "description": "Clear draft ONLY when user explicitly says 'new invoice', 'start fresh', 'reset', or '/new'.",
        "parameters": {"type": "object", "properties": {}},
    },
]


class InvoiceToolSession:
    def __init__(self, sess: dict[str, Any]):
        self.sess = sess
        ensure_batch_queue(self.sess)
        self.updates: list[str] = []
        self.ui: dict[str, Any] = {
            "show_summary": False,
            "show_intake": False,
            "show_batch": False,
            "generate_pdf": False,
            "generate_batch": False,
            "reset": False,
            "sac_results": None,
        }
        self.mutated = False

    @property
    def batch_queue(self) -> list[dict[str, Any]]:
        return ensure_batch_queue(self.sess)

    @property
    def draft(self) -> dict[str, Any]:
        q = self.batch_queue
        return q[int(self.sess.get("active_idx") or 0)]

    def _resolve_target(self, args: dict[str, Any] | None = None) -> dict[str, Any]:
        q = self.batch_queue
        tc = str((args or {}).get("target_client") or "").strip().lower()
        if tc and len(q) > 1:
            for i, d in enumerate(q):
                cn = str(d.get("client_name") or "").lower()
                if tc == cn or tc in cn or cn in tc:
                    self.sess["active_idx"] = i
                    self.sess["draft"] = q[i]
                    return q[i]
        return self.draft

    def _mark_revision_if_completed(self, d: dict[str, Any]) -> None:
        if self.sess.get("state") == "COMPLETED":
            if d.get("invoice_no"):
                d["_is_revision"] = True
            self.sess["state"] = "CONFIRM"

    def _sync_state_fields(self, d: dict[str, Any]) -> None:
        raw_gstin = str(d.get("client_gstin") or "").strip()
        valid_g = raw_gstin if is_valid_gstin(raw_gstin) else None
        sn, sc = resolve_state_and_code(
            state_input=d.get("client_state"),
            gstin=valid_g,
            address=d.get("client_address"),
        )
        if sc:
            d["client_state"] = sn
            d["client_state_code"] = sc
        pn, pc = resolve_state_and_code(
            state_input=d.get("place_of_supply") or sn,
            gstin=valid_g,
            address=d.get("client_address"),
        )
        if pc:
            d["place_of_supply"] = format_state_display(pn, pc)
            d["place_of_supply_code"] = pc
        # Re-evaluate mismatch warning (keep non-mismatch format warnings intact)
        kept = [w for w in (d.get("validation_warnings") or []) if "match nahi kar rahe" not in w]
        mm = detect_gstin_state_mismatch(valid_g, d.get("client_state") or d.get("place_of_supply"), d.get("client_address"))
        if mm:
            kept.append(mm)
        d["validation_warnings"] = kept

    def execute(self, name: str, args: dict[str, Any] | None) -> dict[str, Any]:
        args = args or {}
        if name == "update_invoice_info":
            return self._update_info(args)
        if name == "add_services":
            return self._add_services(args)
        if name == "skip_optional_fields":
            return self._skip_optional(args)
        if name == "modify_or_remove_services":
            return self._modify_services(args)
        if name == "set_discount_and_tax":
            return self._set_charges(args)
        if name == "upsert_multiple_invoices":
            return self._upsert_batch(args)
        if name == "lookup_sac_code":
            hits = search_sac_catalog(str(args.get("query") or ""))
            self.ui["sac_results"] = {"query": args.get("query", ""), "results": hits}
            return {"ok": True, "results": [{"label": h["label"], "sac": h["sac"], "gst_rate": h["gst_rate"]} for h in hits[:8]]}
        if name == "load_client_invoice":
            return self._load_client(args)
        if name == "show_invoice":
            comp = evaluate_invoice_completeness(self.draft)
            if len(self.batch_queue) > 1:
                self.ui["show_batch"] = True
            elif not comp["ready_for_pdf"]:
                self.ui["show_intake"] = True
            else:
                self.ui["show_summary"] = True
            return {"ok": True, "totals": compute_gst_totals(self.draft), "completeness": comp}
        if name == "generate_pdf_and_update_sheet":
            return self._generate(args)
        if name == "start_new_invoice":
            return self._start_new()
        return {"ok": False, "error": f"Unknown tool: {name}"}

    def _skip_optional(self, args: dict[str, Any]) -> dict[str, Any]:
        d = self._resolve_target(args)
        allowed = ["client_address", "client_gstin", "service_period"]
        req = args.get("fields") or allowed
        skipped = list(d.get("skipped_optional") or [])
        added_lbls = []
        for f in req:
            fk = str(f).strip().lower()
            if fk in allowed and fk not in skipped:
                skipped.append(fk)
                if fk == "client_gstin" and not str(d.get("client_gstin") or "").strip():
                    d["client_gstin"] = "Unregistered / N.A."
                added_lbls.append(fk.replace("client_", "").replace("_", " ").title())
        d["skipped_optional"] = skipped
        if added_lbls:
            self.updates.append(f"Skipped optional: {', '.join(added_lbls)}")
            self.mutated = True
        return {"ok": True, "skipped": skipped, "completeness": evaluate_invoice_completeness(d)}

    def _update_info(self, args: dict[str, Any]) -> dict[str, Any]:
        d = self._resolve_target(args)
        self._mark_revision_if_completed(d)
        changed: dict[str, Any] = {}
        skipped = list(d.get("skipped_optional") or [])
        warnings = [w for w in (d.get("validation_warnings") or []) if "GSTIN format" not in w]
        d["validation_warnings"] = warnings

        for fld, lbl in [
            ("client_name", "Client"),
            ("client_address", "Address"),
            ("client_gstin", "GSTIN"),
            ("client_state", "State"),
            ("place_of_supply", "Place of Supply"),
            ("delivery_location", "Delivery"),
            ("service_period", "Period"),
        ]:
            val = args.get(fld)
            if not (isinstance(val, str) and val.strip() and not is_asr_noise(val)):
                continue
            if fld == "client_gstin":
                if is_unregistered_marker(val):
                    d["client_gstin"] = "Unregistered / N.A."
                    changed["client_gstin"] = "Unregistered / N.A."
                    self.updates.append("GSTIN: Unregistered / N.A.")
                    self.mutated = True
                    if "client_gstin" in skipped:
                        skipped.remove("client_gstin")
                else:
                    cg = clean_gstin(val)
                    if is_valid_gstin(cg):
                        d["client_gstin"] = cg
                        changed["client_gstin"] = cg
                        self.updates.append(f"GSTIN: {cg}")
                        self.mutated = True
                        if "client_gstin" in skipped:
                            skipped.remove("client_gstin")
                    else:
                        msg = f"GSTIN format '{cg or val.strip()}' invalid hai (15 chars, e.g. 27AAACS1234F1Z5) — check karke dubara bolein ya 'unregistered' bolein."
                        d["validation_warnings"].append(msg)
                        self.updates.append(f"⚠️ Invalid GSTIN: {val.strip()}")
                        self.mutated = True
                continue
            clean = val.strip()
            d[fld] = clean
            changed[fld] = clean
            self.updates.append(f"{lbl}: {clean}")
            self.mutated = True
            if fld in skipped:
                skipped.remove(fld)

        d["skipped_optional"] = skipped
        for dt_fld, lbl in [("invoice_date", "Invoice Date"), ("date_of_supply", "Date of Supply")]:
            raw_d = args.get(dt_fld)
            if isinstance(raw_d, str) and raw_d.strip():
                nd = normalize_date_ddmmyyyy(raw_d)
                if nd:
                    d[dt_fld] = nd
                    changed[dt_fld] = nd
                    self.updates.append(f"{lbl}: {nd}")
                    self.mutated = True

        rc = args.get("reverse_charge")
        if isinstance(rc, str) and rc.strip():
            norm_rc = "Yes" if rc.strip().lower() in {"yes", "y", "true", "haan"} else "No"
            d["reverse_charge"] = norm_rc
            changed["reverse_charge"] = norm_rc
            self.updates.append(f"Reverse Charge: {norm_rc}")
            self.mutated = True

        self._sync_state_fields(d)
        return {"ok": True, "changed": changed, "totals": compute_gst_totals(d), "completeness": evaluate_invoice_completeness(d)}

    def _add_services(self, args: dict[str, Any]) -> dict[str, Any]:
        d = self._resolve_target(args)
        self._mark_revision_if_completed(d)
        added = []
        existing = d.setdefault("services", [])
        for s in args.get("services") or []:
            desc = str(s.get("description") or "").strip()
            if not desc:
                continue
            try:
                amt = round(max(0.0, float(s.get("amount") or 0)), 2)
            except (TypeError, ValueError):
                amt = 0.0
            sac_info = lookup_sac_for_service(desc, explicit_sac=s.get("explicit_sac"))
            # If matching service already exists with amount=0 and new amount>0, fill it in-place instead of duplicating
            matched_pending = None
            if amt > 0:
                desc_low = desc.lower()
                for ex_row in existing:
                    if float(ex_row.get("amount") or 0) <= 0:
                        el = str(ex_row.get("description") or "").lower()
                        if desc_low == el or desc_low in el or el in desc_low or ex_row.get("sac") == sac_info["sac"]:
                            matched_pending = ex_row
                            break
            if matched_pending is not None:
                matched_pending["amount"] = amt
                if len(desc) > len(str(matched_pending.get("description") or "")):
                    matched_pending["description"] = desc
                self.updates.append(f"Updated {matched_pending['description']} = {format_inr(amt)}")
                added.append(matched_pending)
                self.mutated = True
                continue
            # Avoid duplicate zero-amount entry on repeat mention
            if amt <= 0 and any(str(ex.get("description") or "").lower() == desc.lower() and float(ex.get("amount") or 0) <= 0 for ex in existing):
                continue
            row = {
                "description": desc,
                "sac": sac_info["sac"],
                "sac_description": sac_info["sac_description"],
                "amount": amt,
            }
            existing.append(row)
            lbl = f"{format_inr(amt)}" if amt > 0 else "amount pending"
            self.updates.append(f"+ {desc} [SAC {row['sac']}] ({lbl})")
            added.append(row)
            self.mutated = True
        return {"ok": True, "added": added, "totals": compute_gst_totals(d), "completeness": evaluate_invoice_completeness(d)}

    def _modify_services(self, args: dict[str, Any]) -> dict[str, Any]:
        d = self._resolve_target(args)
        self._mark_revision_if_completed(d)
        svcs = d.get("services", [])
        to_rm: set[int] = set()
        msgs = []
        for ch in args.get("changes") or []:
            idxs = []
            if ch.get("index") is not None:
                i0 = int(ch["index"]) - 1
                if 0 <= i0 < len(svcs):
                    idxs.append(i0)
            elif ch.get("match_text"):
                mt = str(ch["match_text"]).lower().strip()
                idxs = [i for i, s in enumerate(svcs) if mt in s["description"].lower()]
            for i0 in idxs:
                if ch.get("remove"):
                    to_rm.add(i0)
                    msgs.append(f"Removed {svcs[i0]['description']}")
                else:
                    if ch.get("new_description"):
                        nd = str(ch["new_description"]).strip()
                        svcs[i0]["description"] = nd
                        if not ch.get("new_sac"):
                            si = lookup_sac_for_service(nd)
                            svcs[i0]["sac"] = si["sac"]
                            svcs[i0]["sac_description"] = si["sac_description"]
                    if ch.get("new_sac"):
                        si = lookup_sac_for_service(svcs[i0]["description"], explicit_sac=str(ch["new_sac"]))
                        svcs[i0]["sac"] = si["sac"]
                        svcs[i0]["sac_description"] = si["sac_description"]
                    if ch.get("new_amount") is not None:
                        svcs[i0]["amount"] = round(max(0.0, float(ch["new_amount"])), 2)
                    msgs.append(f"Updated {svcs[i0]['description']}")
                self.mutated = True
        if to_rm:
            d["services"] = [s for i, s in enumerate(svcs) if i not in to_rm]
        self.updates.extend(msgs)
        return {"ok": bool(msgs), "changed": msgs, "totals": compute_gst_totals(d)}

    def _set_charges(self, args: dict[str, Any]) -> dict[str, Any]:
        d = self._resolve_target(args)
        self._mark_revision_if_completed(d)
        if args.get("discount_percent") is not None:
            d["discount_percent"] = max(0.0, float(args["discount_percent"]))
            d["discount"] = 0.0
            self.updates.append(f"Discount: {d['discount_percent']:g}%")
            self.mutated = True
        elif args.get("discount_inr") is not None:
            d["discount_percent"] = 0.0
            d["discount"] = max(0.0, float(args["discount_inr"]))
            self.updates.append(f"Discount: {format_inr(d['discount'])}")
            self.mutated = True
        if args.get("gst_rate") is not None:
            d["gst_rate"] = max(0.0, min(28.0, float(args["gst_rate"])))
            self.updates.append(f"GST Rate: {d['gst_rate']:g}%")
            self.mutated = True
        if args.get("cess_rate") is not None:
            d["cess_rate"] = max(0.0, float(args["cess_rate"]))
            self.updates.append(f"Cess: {d['cess_rate']:g}%")
            self.mutated = True
        if args.get("cess_amount") is not None:
            d["cess_amount"] = max(0.0, float(args["cess_amount"]))
            self.updates.append(f"Cess: {format_inr(d['cess_amount'])}")
            self.mutated = True
        if args.get("tax_inclusive") is not None:
            d["tax_inclusive"] = bool(args["tax_inclusive"])
            self.updates.append("Tax mode: Inclusive" if d["tax_inclusive"] else "Tax mode: Exclusive")
            self.mutated = True
        return {"ok": True, "totals": compute_gst_totals(d)}

    def _upsert_batch(self, args: dict[str, Any]) -> dict[str, Any]:
        inv_list = args.get("invoices") or []
        if not inv_list:
            return {"ok": False, "error": "invoices list required"}
        sh_period = str(args.get("shared_service_period") or "").strip()
        sh_date = normalize_date_ddmmyyyy(args.get("shared_invoice_date")) or datetime.now(IST).strftime("%d/%m/%Y")

        new_q: list[dict[str, Any]] = []
        for spec in inv_list:
            d = new_empty_invoice_draft()
            d["invoice_date"] = sh_date
            d["date_of_supply"] = normalize_date_ddmmyyyy(spec.get("date_of_supply")) or sh_date
            d["service_period"] = str(spec.get("service_period") or sh_period or "").strip()
            for k in ("client_name", "client_address", "client_state", "place_of_supply"):
                if spec.get(k):
                    d[k] = str(spec[k]).strip()
            raw_g = str(spec.get("client_gstin") or "").strip()
            if raw_g:
                if is_unregistered_marker(raw_g):
                    d["client_gstin"] = "Unregistered / N.A."
                elif is_valid_gstin(raw_g):
                    d["client_gstin"] = clean_gstin(raw_g)
                else:
                    d["validation_warnings"].append(
                        f"GSTIN format '{clean_gstin(raw_g) or raw_g}' invalid hai (15 chars, e.g. 27AAACS1234F1Z5) — check karke dubara bolein ya 'unregistered' bolein."
                    )
            if spec.get("discount_percent") is not None:
                d["discount_percent"] = max(0.0, float(spec["discount_percent"]))
            elif spec.get("discount_inr") is not None:
                d["discount"] = max(0.0, float(spec["discount_inr"]))
            if spec.get("gst_rate") is not None:
                d["gst_rate"] = max(0.0, min(28.0, float(spec["gst_rate"])))
            if spec.get("tax_inclusive") is not None:
                d["tax_inclusive"] = bool(spec["tax_inclusive"])
            self._sync_state_fields(d)
            for s in spec.get("services") or []:
                desc = str(s.get("description") or "").strip()
                if not desc:
                    continue
                si = lookup_sac_for_service(desc, explicit_sac=s.get("explicit_sac"))
                d["services"].append({
                    "description": desc,
                    "sac": si["sac"],
                    "sac_description": si["sac_description"],
                    "amount": round(max(0.0, float(s.get("amount") or 0)), 2),
                })
            new_q.append(d)

        self.sess["batch_queue"] = new_q
        self.sess["active_idx"] = 0
        self.sess["draft"] = new_q[0]
        self.mutated = True
        if len(new_q) > 1:
            self.ui["show_batch"] = True
        self.updates.append(f"Prepared {len(new_q)} invoice(s)")
        return {"ok": True, "count": len(new_q)}

    def _load_client(self, args: dict[str, Any]) -> dict[str, Any]:
        cq = str(args.get("client_name") or "").strip()
        hits = find_invoices_for_client(cq, limit=5) + lookup_invoices_from_sheet(cq, limit=5)
        if not hits:
            return {"ok": False, "found": False, "client_query": cq}
        found = hits[0]
        d = new_empty_invoice_draft()
        for k, v in found.items():
            if k in d and v is not None:
                d[k] = v
        d["services"] = [
            {
                "description": s.get("description", ""),
                "sac": s.get("sac") or lookup_sac_for_service(s.get("description", ""))["sac"],
                "sac_description": s.get("sac_description", ""),
                "amount": float(s.get("amount") or 0),
            }
            for s in (found.get("services") or [])
        ]
        d["_is_revision"] = bool(d.get("invoice_no"))
        self._sync_state_fields(d)
        self.sess["batch_queue"] = [d]
        self.sess["active_idx"] = 0
        self.sess["draft"] = d
        self.sess["state"] = "CONFIRM"
        self.ui["show_summary"] = True
        self.mutated = True
        self.updates.append(f"Loaded {d['client_name']} ({d.get('invoice_no')})")
        return {"ok": True, "found": True, "invoice_no": d.get("invoice_no"), "totals": compute_gst_totals(d)}

    def _generate(self, args: dict[str, Any]) -> dict[str, Any]:
        scope = str(args.get("scope") or "active").lower()
        q = self.batch_queue
        if scope == "all" or len(q) > 1:
            not_ready = [
                f"{d.get('client_name') or f'#{i+1}'} ({', '.join(evaluate_invoice_completeness(d)['required_missing'])})"
                for i, d in enumerate(q)
                if not evaluate_invoice_completeness(d)["ready_for_pdf"]
            ]
            if not_ready:
                self.ui["show_intake"] = True
                return {"ok": False, "ready": False, "not_ready": not_ready}
            self.ui["generate_batch"] = True
            return {"ok": True, "ready": True, "count": len(q)}
        d = self.draft
        comp = evaluate_invoice_completeness(d)
        if not comp["ready_for_pdf"]:
            self.ui["show_intake"] = True
            return {"ok": False, "ready": False, "missing": comp["required_missing"], "pending_amount_services": comp["pending_amount_services"]}
        self.ui["generate_pdf"] = True
        return {"ok": True, "ready": True, "totals": compute_gst_totals(d)}

    def _start_new(self) -> dict[str, Any]:
        old = self.sess.get("draft") or {}
        if old.get("client_name") or old.get("services"):
            self.sess["prev_draft"] = copy.deepcopy(old)
        fresh = new_empty_invoice_draft()
        self.sess["batch_queue"] = [fresh]
        self.sess["active_idx"] = 0
        self.sess["draft"] = fresh
        self.sess["state"] = None
        self.sess["extracted_pending"] = None
        self.sess["history"] = []
        self.updates = ["Started fresh tax invoice"]
        self.ui["reset"] = True
        self.mutated = True
        return {"ok": True, "reset": True}
