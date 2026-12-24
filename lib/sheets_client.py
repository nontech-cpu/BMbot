"""
Client for WTBC Beyond Marketing LLP Google Apps Script Sheet Bridge.
Also saves a local `local_invoices_preview.xlsx` when running locally before `GOOGLE_SHEET_WEBHOOK_URL` is configured.
"""

from __future__ import annotations

import os
from datetime import datetime
from pathlib import Path
from typing import Any

import httpx
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from lib.gst_engine import compute_gst_totals
from lib.storage import IST, get_str, set_str

BASE_DIR = Path(__file__).resolve().parent.parent
LOCAL_SHEET_PATH = BASE_DIR / "local_invoices_preview.xlsx"


def sheets_configured() -> bool:
    url = os.getenv("GOOGLE_SHEET_WEBHOOK_URL", "").strip()
    return bool(url and "XXXX" not in url)


def _post_bridge(payload: dict[str, Any]) -> dict[str, Any]:
    url = os.getenv("GOOGLE_SHEET_WEBHOOK_URL", "").strip()
    if not url:
        return {"ok": False, "error": "GOOGLE_SHEET_WEBHOOK_URL not configured"}
    body = dict(payload)
    body["secret"] = os.getenv("SHEETS_WEBHOOK_SECRET", "").strip()
    resp = httpx.post(url, json=body, follow_redirects=True, timeout=14.0)
    resp.raise_for_status()
    data = resp.json()
    if data.get("ok") and data.get("sheet_url"):
        set_str("wtbc:sheet_url", str(data["sheet_url"]))
    return data


def _style_header(ws, n_cols: int) -> None:
    fill = PatternFill("solid", fgColor="17375E")
    font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    for col in range(1, n_cols + 1):
        c = ws.cell(1, col)
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"


def _ensure_local_workbook() -> tuple[openpyxl.Workbook, bool]:
    if LOCAL_SHEET_PATH.exists():
        return openpyxl.load_workbook(LOCAL_SHEET_PATH), False
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Invoices_Summary"
    sum_headers = [
        "Timestamp", "Invoice No", "Invoice Date", "Date of Supply", "Reverse Charge",
        "Service Period", "Client / Legal Name", "Billing Address", "Client GSTIN/UIN",
        "Place of Supply", "Delivery Location", "Services & SAC",
        "Gross Value", "Discount", "Net Taxable", "CGST", "SGST", "IGST", "Cess", "Grand Total", "Created By",
    ]
    ws_sum.append(sum_headers)
    _style_header(ws_sum, len(sum_headers))
    ws_sum.column_dimensions["G"].width = 26
    ws_sum.column_dimensions["L"].width = 44

    ws_svc = wb.create_sheet("Invoice_Services")
    svc_headers = ["Timestamp", "Invoice No", "Client Name", "Sl No", "Service Description", "SAC Code", "Taxable Value", "GST Rate (%)"]
    ws_svc.append(svc_headers)
    _style_header(ws_svc, len(svc_headers))
    ws_svc.column_dimensions["E"].width = 40
    wb.save(LOCAL_SHEET_PATH)
    return wb, True


def ensure_local_sheet_bytes() -> tuple[bytes, bool]:
    _, created = _ensure_local_workbook()
    return LOCAL_SHEET_PATH.read_bytes(), created


def get_cached_sheet_url() -> str | None:
    return get_str("wtbc:sheet_url")


def ensure_sheet_created() -> dict[str, Any]:
    if not sheets_configured():
        _, created = _ensure_local_workbook()
        return {"ok": True, "local_only": True, "local_path": str(LOCAL_SHEET_PATH), "created_now": created}
    return _post_bridge({"action": "init"})


def _build_invoice_payload(draft: dict[str, Any], created_by: str) -> dict[str, Any]:
    totals = compute_gst_totals(draft)
    return {
        "invoice_no": draft.get("invoice_no", ""),
        "invoice_date": draft.get("invoice_date", ""),
        "date_of_supply": draft.get("date_of_supply", ""),
        "reverse_charge": draft.get("reverse_charge", "No"),
        "service_period": draft.get("service_period", ""),
        "client_name": draft.get("client_name", ""),
        "client_address": draft.get("client_address", ""),
        "client_gstin": draft.get("client_gstin", ""),
        "place_of_supply": draft.get("place_of_supply", ""),
        "delivery_location": draft.get("delivery_location", ""),
        "services": draft.get("services", []),
        "gst_rate": totals["gst_rate"],
        "gross": totals["gross"],
        "discount": totals["discount"],
        "net_taxable": totals["net_taxable"],
        "cgst": totals["cgst"],
        "sgst": totals["sgst"],
        "igst": totals["igst"],
        "cess": totals["cess"],
        "grand_total": totals["grand_total"],
        "created_by": created_by,
    }


def _append_local_invoices(payloads: list[dict[str, Any]]) -> dict[str, Any]:
    wb, created = _ensure_local_workbook()
    ts = datetime.now(IST).strftime("%d-%b-%Y %H:%M:%S")
    ws_sum = wb["Invoices_Summary"]
    ws_svc = wb["Invoice_Services"]
    for inv in payloads:
        svcs = inv.get("services") or []
        svc_txt = "\n".join(f"{i+1}. {s['description']} [SAC {s['sac']}] — ₹{s['amount']}" for i, s in enumerate(svcs))
        ws_sum.append([
            ts, inv["invoice_no"], inv["invoice_date"], inv["date_of_supply"], inv["reverse_charge"],
            inv["service_period"], inv["client_name"], inv["client_address"], inv["client_gstin"],
            inv["place_of_supply"], inv["delivery_location"], svc_txt,
            inv["gross"], inv["discount"], inv["net_taxable"], inv["cgst"], inv["sgst"], inv["igst"],
            inv["cess"], inv["grand_total"], inv["created_by"],
        ])
        r = ws_sum.max_row
        ws_sum.cell(r, 12).alignment = Alignment(wrap_text=True)
        for col in range(13, 21):
            ws_sum.cell(r, col).number_format = "₹#,##0.00"
        for i, s in enumerate(svcs, start=1):
            ws_svc.append([ts, inv["invoice_no"], inv["client_name"], i, s["description"], s["sac"], float(s["amount"]), float(inv["gst_rate"])])
            ws_svc.cell(ws_svc.max_row, 7).number_format = "₹#,##0.00"
    wb.save(LOCAL_SHEET_PATH)
    return {"ok": True, "local_path": str(LOCAL_SHEET_PATH), "created_now": created, "count": len(payloads)}


def log_invoice_to_sheet(draft: dict[str, Any], created_by: str) -> dict[str, Any]:
    p = _build_invoice_payload(draft, created_by)
    if not sheets_configured():
        return _append_local_invoices([p])
    return _post_bridge({"action": "append_invoice", "invoice": p})


def log_batch_invoices_to_sheet(drafts: list[dict[str, Any]], created_by: str) -> dict[str, Any]:
    payloads = [_build_invoice_payload(d, created_by) for d in drafts]
    if not payloads:
        return {"ok": True, "count": 0}
    if not sheets_configured():
        return _append_local_invoices(payloads)
    res = _post_bridge({"action": "batch_append_invoices", "invoices": payloads})
    if not res.get("ok") and "unknown action" in str(res.get("error") or "").lower():
        last: dict[str, Any] = {"ok": False}
        for p in payloads:
            last = _post_bridge({"action": "append_invoice", "invoice": p})
            if not last.get("ok"):
                return last
        return {**last, "count": len(payloads)}
    return res


def lookup_invoices_from_sheet(query: str, limit: int = 8) -> list[dict[str, Any]]:
    q = " ".join((query or "").lower().split())
    if not q:
        return []
    if not sheets_configured():
        if not LOCAL_SHEET_PATH.exists():
            return []
        try:
            wb = openpyxl.load_workbook(LOCAL_SHEET_PATH, data_only=True)
            ws_sum = wb["Invoices_Summary"]
            ws_svc = wb["Invoice_Services"]
            all_svcs = list(ws_svc.iter_rows(min_row=2, values_only=True))
            out = []
            for row in list(ws_sum.iter_rows(min_row=2, values_only=True))[::-1]:
                inv_no = str(row[1] or "")
                cl = " ".join(str(row[6] or "").lower().split())
                if q in cl or cl in q or q == inv_no.lower():
                    svcs = [
                        {"description": str(sr[4] or ""), "sac": str(sr[5] or ""), "amount": float(sr[6] or 0)}
                        for sr in all_svcs if str(sr[1] or "") == inv_no
                    ]
                    out.append({
                        "invoice_no": inv_no,
                        "invoice_date": str(row[2] or ""),
                        "date_of_supply": str(row[3] or ""),
                        "reverse_charge": str(row[4] or "No"),
                        "service_period": str(row[5] or ""),
                        "client_name": str(row[6] or ""),
                        "client_address": str(row[7] or ""),
                        "client_gstin": str(row[8] or ""),
                        "place_of_supply": str(row[9] or ""),
                        "delivery_location": str(row[10] or ""),
                        "discount": float(row[13] or 0),
                        "cess_amount": float(row[18] or 0),
                        "services": svcs,
                    })
                    if len(out) >= limit:
                        break
            return out
        except Exception:
            return []
    try:
        res = _post_bridge({"action": "find_invoices", "query": query, "limit": limit})
        if res.get("ok") and res.get("found") and isinstance(res.get("invoices"), list):
            return res["invoices"]
    except Exception:
        return []
    return []
