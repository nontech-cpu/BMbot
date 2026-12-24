"""
WTBC Beyond Marketing LLP — Deterministic GST Calculation, SAC Mapping & Indian State Engine.

Zero hallucinated tax rates or SAC codes:
- Verified CBIC SAC lookup loaded from `data/sac_catalog.json`
- Supplier State locked to Rajasthan (08) from GSTIN `08AAFFW7928N1ZB`
- Auto-detects Intra-State (CGST + SGST) vs Inter-State (IGST) from Recipient State / GSTIN
- Accurate INR Indian numbering + Amount in Words (including paise!)
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parent.parent
SAC_CATALOG_PATH = BASE_DIR / "data" / "sac_catalog.json"

_CATALOG_CACHE: dict[str, Any] | None = None


def load_sac_catalog() -> dict[str, Any]:
    global _CATALOG_CACHE
    if _CATALOG_CACHE is None:
        _CATALOG_CACHE = json.loads(SAC_CATALOG_PATH.read_text(encoding="utf-8"))
    return _CATALOG_CACHE


def get_supplier_info() -> dict[str, Any]:
    return load_sac_catalog()["supplier"]


def get_services_catalog() -> list[dict[str, Any]]:
    return load_sac_catalog()["services"]


_GSTIN_RE = re.compile(r"^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z][1-9A-Z]Z[0-9A-Z]$")
_UNREGISTERED_MARKERS = {
    "unregistered", "unreg", "na", "n/a", "none", "no", "no gst",
    "no gstin", "nahi", "nahi hai", "nil", "not registered", "skip",
}


def clean_gstin(raw: str | None) -> str:
    return re.sub(r"[^A-Za-z0-9]", "", str(raw or "")).upper()


def is_unregistered_marker(raw: str | None) -> bool:
    s = re.sub(r"\s+", " ", str(raw or "").strip().lower()).strip(" .")
    return s in _UNREGISTERED_MARKERS or s == "unregistered / n.a."


def is_valid_gstin(raw: str | None) -> bool:
    g = clean_gstin(raw)
    if not g or not _GSTIN_RE.match(g):
        return False
    states: dict[str, str] = load_sac_catalog()["states"]
    return g[:2] in states


def detect_gstin_state_mismatch(
    gstin: str | None,
    state_input: str | None = None,
    address: str | None = None,
) -> str | None:
    """
    Returns a warning message if a valid GSTIN's first 2 digits disagree
    with the explicitly supplied state name/code or address.
    """
    g = clean_gstin(gstin)
    if not is_valid_gstin(g):
        return None
    states: dict[str, str] = load_sac_catalog()["states"]
    g_code = g[:2]
    g_name = states[g_code]

    if str(state_input or "").strip():
        sn, sc = resolve_state_and_code(state_input=state_input, gstin=None, address=None)
        if sc and sc != g_code:
            return f"GSTIN state ({g_name} / {g_code}) aur State ({sn} / {sc}) match nahi kar rahe — please confirm karein."
    if str(address or "").strip():
        an, ac = resolve_state_and_code(state_input=None, gstin=None, address=address)
        if ac and ac != g_code:
            return f"GSTIN state ({g_name} / {g_code}) aur Address state ({an} / {ac}) match nahi kar rahe — please confirm karein."
    return None


def resolve_state_and_code(
    state_input: str | None = None,
    gstin: str | None = None,
    address: str | None = None,
) -> tuple[str, str]:
    """
    Resolves `(state_name, state_code)` from explicit GSTIN prefix, state name/code, or billing address.
    Returns `("", "")` if undetermined.
    """
    states: dict[str, str] = load_sac_catalog()["states"]

    # 1. GSTIN first 2 digits are authoritative under Indian GST law
    g = re.sub(r"[^A-Za-z0-9]", "", str(gstin or "")).upper()
    if len(g) >= 2 and g[:2] in states:
        return states[g[:2]], g[:2]

    # 2. Explicit state name or code input
    raw = str(state_input or "").strip()
    if raw:
        m_code = re.search(r"\b(\d{2})\b", raw)
        if m_code and m_code.group(1) in states:
            c = m_code.group(1)
            return states[c], c
        low = re.sub(r"[^a-z\s]", " ", raw.lower()).strip()
        aliases = {
            "rj": "08", "raj": "08", "jaipur": "08", "jodhpur": "08", "udaipur": "08",
            "mh": "27", "mumbai": "27", "pune": "27",
            "dl": "07", "new delhi": "07", "ncr": "07",
            "ka": "29", "bengaluru": "29", "bangalore": "29",
            "gj": "24", "ahmedabad": "24", "surat": "24",
            "hr": "06", "gurgaon": "06", "gurugram": "06",
            "up": "09", "noida": "09", "lucknow": "09",
            "tn": "33", "chennai": "33",
            "ts": "36", "tg": "36", "hyderabad": "36",
            "wb": "19", "kolkata": "19",
            "mp": "23", "indore": "23", "bhopal": "23",
            "pb": "03", "chandigarh": "04",
            "uk": "05", "dehradun": "05",
            "kl": "32", "kochi": "32",
            "ga": "30", "goa": "30",
        }
        for code, sname in states.items():
            if low == sname.lower() or sname.lower() in low:
                return sname, code
        for al, code in aliases.items():
            if re.search(rf"\b{re.escape(al)}\b", low):
                return states[code], code

    # 3. Fallback: scan billing address for a known state / major city
    addr = str(address or "").strip().lower()
    if addr:
        for code, sname in states.items():
            if re.search(rf"\b{re.escape(sname.lower())}\b", addr):
                return sname, code
        city_map = {
            "jodhpur": "08", "jaipur": "08", "udaipur": "08", "kota": "08", "bikaner": "08", "ajmer": "08",
            "mumbai": "27", "pune": "27", "nagpur": "27", "thane": "27",
            "bengaluru": "29", "bangalore": "29", "mysuru": "29",
            "new delhi": "07", "delhi": "07",
            "gurugram": "06", "gurgaon": "06", "faridabad": "06",
            "noida": "09", "lucknow": "09", "kanpur": "09", "ghaziabad": "09",
            "ahmedabad": "24", "surat": "24", "vadodara": "24", "rajkot": "24",
            "hyderabad": "36", "chennai": "33", "kolkata": "19", "indore": "23", "bhopal": "23",
        }
        for city, code in city_map.items():
            if re.search(rf"\b{re.escape(city)}\b", addr):
                return states[code], code

    return "", ""


def format_state_display(state_name: str, state_code: str) -> str:
    if state_name and state_code:
        return f"{state_name} / {state_code}"
    return state_name or state_code or ""


def lookup_sac_for_service(description: str, explicit_sac: str | None = None) -> dict[str, Any]:
    """
    Matches a service description to its verified CBIC GST SAC code & rate.
    If `explicit_sac` is passed (6-digit or 4-digit override by manager), honors it cleanly.
    """
    services = get_services_catalog()
    default_rate = float(load_sac_catalog().get("default_gst_rate", 18.0))

    if explicit_sac:
        digits = re.sub(r"\D", "", str(explicit_sac))
        if len(digits) in (4, 6):
            matched_lbl = "Custom SAC"
            for svc in services:
                if svc["sac"] == digits:
                    matched_lbl = svc["sac_description"]
                    break
            return {
                "sac": digits,
                "sac_description": matched_lbl,
                "gst_rate": default_rate,
                "matched_label": description.strip() or matched_lbl,
                "source": "explicit",
            }

    norm = re.sub(r"[^a-z0-9/\s-]+", " ", str(description or "").lower())
    norm = re.sub(r"\s+", " ", norm).strip()

    best_svc: dict[str, Any] | None = None
    best_score = 0

    for svc in services:
        score = 0
        for kw in svc.get("keywords", []):
            kw_low = kw.lower()
            if kw_low in norm:
                # Prefer longer, more specific keyword matches (e.g. 'ai automation' over 'ad')
                score = max(score, 10 + len(kw_low))
            else:
                kw_toks = [t for t in kw_low.split() if len(t) >= 2]
                if kw_toks and all(t in norm.split() for t in kw_toks):
                    score = max(score, 6 + len(kw_low))
        if score > best_score:
            best_score = score
            best_svc = svc

    if best_svc is not None:
        return {
            "sac": best_svc["sac"],
            "sac_description": best_svc["sac_description"],
            "gst_rate": float(best_svc.get("gst_rate", default_rate)),
            "matched_label": best_svc["label"],
            "source": "catalog",
        }

    # Safe fallback: Digital Marketing/Advertising if marketing words appear, else 998399
    if any(w in norm for w in ("market", "ad ", "ads", "promo", "campaign", "brand", "social")):
        return {
            "sac": "998361",
            "sac_description": "Advertising Services",
            "gst_rate": default_rate,
            "matched_label": "Digital Marketing & Advertising Services",
            "source": "keyword_fallback",
        }
    return {
        "sac": "998399",
        "sac_description": "Other professional, technical and business services n.e.c.",
        "gst_rate": default_rate,
        "matched_label": "Other Business Services",
        "source": "fallback",
    }


def search_sac_catalog(query: str) -> list[dict[str, Any]]:
    q = str(query or "").lower().strip()
    services = get_services_catalog()
    if not q:
        return services
    hits = []
    for svc in services:
        hay = " ".join([svc["label"], svc["sac"], svc["sac_description"]] + svc.get("keywords", [])).lower()
        if q in hay or any(t in hay for t in q.split() if len(t) >= 2):
            hits.append(svc)
    return hits


def format_inr(amount: float) -> str:
    neg = amount < 0
    amount = abs(float(amount))
    whole = int(round(amount * 100)) // 100
    paise = int(round(amount * 100)) % 100
    s = str(whole)
    if len(s) <= 3:
        formatted = s
    else:
        last3 = s[-3:]
        rest = s[:-3]
        groups = []
        while len(rest) > 2:
            groups.append(rest[-2:])
            rest = rest[:-2]
        if rest:
            groups.append(rest)
        formatted = ",".join(reversed(groups)) + "," + last3
    return f"{'-' if neg else ''}₹{formatted}.{paise:02d}"


def _int_to_indian_words(num: int) -> str:
    if num <= 0:
        return "Zero"
    ones = [
        "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten",
        "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen",
    ]
    tens = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"]

    def two_digits(n: int) -> str:
        return ones[n] if n < 20 else tens[n // 10] + (" " + ones[n % 10] if n % 10 else "")

    def convert(n: int) -> str:
        parts = []
        if n // 10_000_000 > 0:
            parts.append(convert(n // 10_000_000) + " Crore")
            n %= 10_000_000
        if n // 100_000 > 0:
            parts.append(two_digits(n // 100_000) + " Lakh")
            n %= 100_000
        if n // 1000 > 0:
            parts.append(two_digits(n // 1000) + " Thousand")
            n %= 1000
        if n // 100 > 0:
            parts.append(ones[n // 100] + " Hundred")
            n %= 100
        if n > 0:
            parts.append(two_digits(n))
        return " ".join(parts).strip()

    return convert(num)


def amount_to_words_inr(amount: float) -> str:
    total_paise = max(0, int(round(float(amount) * 100)))
    rupees = total_paise // 100
    paise = total_paise % 100
    if paise > 0:
        return f"Rupees {_int_to_indian_words(rupees)} and {_int_to_indian_words(paise)} Paise Only"
    return f"Rupees {_int_to_indian_words(rupees)} Only"


def compute_gst_totals(draft: dict[str, Any]) -> dict[str, Any]:
    """
    Accurate Indian GST invoice calculation:
    - Gross service value = sum(taxable_value)
    - Less discount (flat INR or %) = Net taxable value
    - Intra-State (Place of Supply code == '08' Rajasthan) -> CGST (rate/2) + SGST (rate/2)
    - Inter-State (Place of Supply code != '08') -> IGST (rate)
    - Optional Cess (rate % or flat INR)
    - Supports `tax_inclusive=True` (back-calculates Net Taxable Value from entered gross inclusive price!)
    """
    sup_code = get_supplier_info()["state_code"]  # '08' (Rajasthan)
    services = draft.get("services") or []

    gst_rate = float(draft.get("gst_rate", 18.0) if draft.get("gst_rate") is not None else 18.0)
    gst_rate = max(0.0, min(28.0, gst_rate))
    cess_rate = max(0.0, float(draft.get("cess_rate") or 0.0))
    cess_inr_override = max(0.0, float(draft.get("cess_amount") or 0.0))
    reverse_charge = str(draft.get("reverse_charge") or "No").strip().lower() in {"yes", "y", "true", "1"}

    # Determine Place of Supply state code
    pos_code = str(draft.get("place_of_supply_code") or "").strip()
    if not pos_code:
        pos_name, pos_code = resolve_state_and_code(
            state_input=draft.get("place_of_supply") or draft.get("client_state"),
            gstin=draft.get("client_gstin"),
            address=draft.get("client_address"),
        )
        if not pos_code:
            # Default to supplier state Rajasthan (08) when unspecified
            pos_code = sup_code
    is_intra = (pos_code == sup_code)

    entered_gross = round(sum(max(0.0, float(it.get("amount") or 0.0)) for it in services), 2)

    disc_pct = max(0.0, float(draft.get("discount_percent") or 0.0))
    if disc_pct > 0:
        discount = round(entered_gross * disc_pct / 100.0, 2)
    else:
        discount = round(max(0.0, float(draft.get("discount") or 0.0)), 2)
    discount = min(discount, entered_gross)

    after_disc = max(0.0, round(entered_gross - discount, 2))
    tax_inclusive = bool(draft.get("tax_inclusive", False))

    eff_tax_pct = 0.0 if reverse_charge else (gst_rate + cess_rate)
    if tax_inclusive and eff_tax_pct > 0:
        net_taxable = round(after_disc / (1.0 + eff_tax_pct / 100.0), 2)
        gross_service_value = round(entered_gross / (1.0 + eff_tax_pct / 100.0), 2)
        discount_display = round(gross_service_value - net_taxable, 2)
    else:
        gross_service_value = entered_gross
        discount_display = discount
        net_taxable = after_disc

    if reverse_charge or gst_rate == 0.0:
        cgst_rate = sgst_rate = igst_rate = 0.0
        cgst_amt = sgst_amt = igst_amt = 0.0
    elif is_intra:
        cgst_rate = round(gst_rate / 2.0, 2)
        sgst_rate = round(gst_rate / 2.0, 2)
        igst_rate = 0.0
        cgst_amt = round(net_taxable * cgst_rate / 100.0, 2)
        sgst_amt = round(net_taxable * sgst_rate / 100.0, 2)
        igst_amt = 0.0
    else:
        cgst_rate = sgst_rate = 0.0
        cgst_amt = sgst_amt = 0.0
        igst_rate = round(gst_rate, 2)
        igst_amt = round(net_taxable * igst_rate / 100.0, 2)

    if reverse_charge:
        cess_amt = 0.0
    elif cess_inr_override > 0:
        cess_amt = round(cess_inr_override, 2)
    elif cess_rate > 0:
        cess_amt = round(net_taxable * cess_rate / 100.0, 2)
    else:
        cess_amt = 0.0

    total_tax = round(cgst_amt + sgst_amt + igst_amt + cess_amt, 2)
    grand_total = round(net_taxable + total_tax, 2)

    return {
        "is_intra_state": is_intra,
        "place_of_supply_code": pos_code,
        "reverse_charge": reverse_charge,
        "tax_inclusive": tax_inclusive,
        "gst_rate": gst_rate,
        "gross": gross_service_value,
        "discount": discount_display,
        "net_taxable": net_taxable,
        "cgst_rate": cgst_rate,
        "sgst_rate": sgst_rate,
        "igst_rate": igst_rate,
        "cess_rate": cess_rate,
        "cgst": cgst_amt,
        "sgst": sgst_amt,
        "igst": igst_amt,
        "cess": cess_amt,
        "total_tax": total_tax,
        "grand_total": grand_total,
        "amount_in_words": amount_to_words_inr(grand_total),
    }
