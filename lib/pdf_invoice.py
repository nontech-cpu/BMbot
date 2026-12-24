"""
WTBC BEYOND MARKETING LLP — Pure-Python ReportLab GST Tax Invoice PDF Generator.

Faithfully matches the layout, typography, colors, statutory block, Invoice Particulars,
Bill To / Recipient, Service Details (with verified SAC codes), Tax Summary & Total,
Payment Details, Declaration, and Authorised Signatory of:
`WTBC Beyond Marketing LLP GST Tax Invoice (Word).docx`.
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Any

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from lib.gst_engine import (
    compute_gst_totals,
    format_inr,
    format_state_display,
    get_supplier_info,
    resolve_state_and_code,
)

BASE_DIR = Path(__file__).resolve().parent.parent
FONTS_DIR = BASE_DIR / "fonts"
_FONTS_READY = False


def _ensure_fonts() -> None:
    global _FONTS_READY
    if _FONTS_READY:
        return
    reg_path = FONTS_DIR / "segoeui.ttf"
    bold_path = FONTS_DIR / "seguisb.ttf"
    ital_path = FONTS_DIR / "segoeuii.ttf"
    pdfmetrics.registerFont(TTFont("Segoe", str(reg_path)))
    pdfmetrics.registerFont(TTFont("SegoeBold", str(bold_path)))
    pdfmetrics.registerFont(TTFont("SegoeItalic", str(ital_path if ital_path.exists() else reg_path)))
    pdfmetrics.registerFontFamily(
        "Segoe",
        normal="Segoe",
        bold="SegoeBold",
        italic="SegoeItalic",
        boldItalic="SegoeBold",
    )
    _FONTS_READY = True


def _esc(val: Any) -> str:
    return (
        str(val or "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace("\n", "<br/>")
    )


def _fmt_rate(rate: float, applicable: bool) -> str:
    if not applicable or rate <= 0:
        return "N.A."
    return f"{rate:g}%"


def generate_invoice_pdf_bytes(draft: dict[str, Any]) -> bytes:
    """Renders exact WTBC Beyond Marketing LLP GST Tax Invoice into A4 PDF bytes."""
    _ensure_fonts()
    sup = get_supplier_info()
    bank = sup["bank"]
    totals = compute_gst_totals(draft)

    # Exact crisp corporate palette matching the Word template
    C_NAVY = colors.HexColor("#17375E")
    C_HDR_BG = colors.HexColor("#E8EEF5")
    C_TOT_BG = colors.HexColor("#E8EEF5")
    C_BORDER = colors.HexColor("#8FA3B8")
    C_GRID = colors.HexColor("#9EB0C4")
    C_TEXT = colors.HexColor("#111827")
    C_MUTED = colors.HexColor("#374151")

    margin_x = 34
    margin_y = 28
    usable_w = A4[0] - (2 * margin_x)  # ~527.27 pt

    inv_no = str(draft.get("invoice_no") or "WTBC/26-27/001")
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=margin_x,
        rightMargin=margin_x,
        topMargin=margin_y,
        bottomMargin=margin_y,
        title=f"TAX INVOICE - {inv_no}",
    )

    st_co = ParagraphStyle("co", fontName="SegoeBold", fontSize=18, leading=21, textColor=C_NAVY, alignment=TA_CENTER)
    st_sub = ParagraphStyle("sub", fontName="Segoe", fontSize=7.8, leading=10.5, textColor=C_MUTED, alignment=TA_CENTER)
    st_sub_b = ParagraphStyle("subb", fontName="SegoeBold", fontSize=7.9, leading=10.5, textColor=C_TEXT, alignment=TA_CENTER)
    st_inv_t = ParagraphStyle("invt", fontName="SegoeBold", fontSize=13, leading=16, textColor=C_NAVY, alignment=TA_CENTER)
    st_inv_s = ParagraphStyle("invs", fontName="Segoe", fontSize=7.9, leading=10.5, textColor=C_MUTED, alignment=TA_CENTER)

    st_sec = ParagraphStyle("sec", fontName="SegoeBold", fontSize=8.8, leading=11.5, textColor=C_NAVY, spaceBefore=6, spaceAfter=3)
    st_th = ParagraphStyle("th", fontName="SegoeBold", fontSize=8.0, leading=10.2, textColor=C_TEXT, alignment=TA_LEFT)
    st_th_c = ParagraphStyle("thc", fontName="SegoeBold", fontSize=8.0, leading=10.2, textColor=C_TEXT, alignment=TA_CENTER)
    st_th_r = ParagraphStyle("thr", fontName="SegoeBold", fontSize=8.0, leading=10.2, textColor=C_TEXT, alignment=TA_RIGHT)

    st_lbl = ParagraphStyle("lbl", fontName="SegoeBold", fontSize=7.9, leading=10.5, textColor=C_TEXT, alignment=TA_LEFT)
    st_val = ParagraphStyle("val", fontName="Segoe", fontSize=7.9, leading=10.5, textColor=C_TEXT, alignment=TA_LEFT)
    st_val_b = ParagraphStyle("valb", fontName="SegoeBold", fontSize=7.9, leading=10.5, textColor=C_TEXT, alignment=TA_LEFT)
    st_val_c = ParagraphStyle("valc", fontName="Segoe", fontSize=7.9, leading=10.5, textColor=C_TEXT, alignment=TA_CENTER)
    st_val_r = ParagraphStyle("valr", fontName="Segoe", fontSize=7.9, leading=10.5, textColor=C_TEXT, alignment=TA_RIGHT)
    st_val_rb = ParagraphStyle("valrb", fontName="SegoeBold", fontSize=8.1, leading=10.8, textColor=C_TEXT, alignment=TA_RIGHT)

    st_words = ParagraphStyle("words", fontName="Segoe", fontSize=8.0, leading=11, textColor=C_TEXT, spaceBefore=3, spaceAfter=4)
    st_decl = ParagraphStyle("decl", fontName="Segoe", fontSize=7.7, leading=10.2, textColor=C_TEXT, spaceBefore=4, spaceAfter=6)
    st_sig_hdr = ParagraphStyle("sighdr", fontName="SegoeBold", fontSize=8.8, leading=12, textColor=C_NAVY, spaceAfter=10)
    st_sig = ParagraphStyle("sig", fontName="Segoe", fontSize=7.8, leading=10.5, textColor=C_TEXT)
    st_note = ParagraphStyle("note", fontName="Segoe", fontSize=7.0, leading=9.5, textColor=C_MUTED, spaceBefore=6)

    story: list[Any] = []

    # 1. Centered Corporate Header
    story.append(Paragraph(_esc(sup["legal_name"]), st_co))
    story.append(Spacer(1, 3))
    story.append(Paragraph(_esc(sup["subtitle"]), st_sub))
    story.append(Paragraph(f"Registered Office: {_esc(sup['registered_office'])}", st_sub))
    story.append(
        Paragraph(
            f"LLPIN: {_esc(sup['llpin'])} &nbsp;|&nbsp; GSTIN: {_esc(sup['gstin'])} &nbsp;|&nbsp; "
            f"PAN: {_esc(sup['pan'])} &nbsp;|&nbsp; TAN: {_esc(sup['tan'])}",
            st_sub_b,
        )
    )
    story.append(
        Paragraph(
            f"Email: {_esc(sup['email'])} &nbsp;|&nbsp; Phone: {_esc(sup['phone'])}",
            st_sub,
        )
    )
    story.append(Spacer(1, 6))
    story.append(Paragraph("TAX INVOICE", st_inv_t))
    story.append(Paragraph("Original for Recipient &nbsp;|&nbsp; Service Invoice", st_inv_s))
    story.append(Spacer(1, 6))

    # 2. Invoice Particulars Table (4 columns)
    c_state_name, c_state_code = resolve_state_and_code(
        state_input=draft.get("client_state"),
        gstin=draft.get("client_gstin"),
        address=draft.get("client_address"),
    )
    pos_name, pos_code = resolve_state_and_code(
        state_input=draft.get("place_of_supply") or c_state_name,
        gstin=draft.get("client_gstin"),
        address=draft.get("client_address"),
    )
    if not pos_code:
        pos_name, pos_code = sup["state_name"], sup["state_code"]
    pos_display = format_state_display(pos_name, pos_code)
    client_state_display = format_state_display(c_state_name, c_state_code) or pos_display

    rev_charge = "Yes" if totals["reverse_charge"] else "No"
    inv_date = str(draft.get("invoice_date") or "")
    supply_date = str(draft.get("date_of_supply") or inv_date)
    svc_period = str(draft.get("service_period") or "N/A")

    part_rows = [
        [
            Paragraph("Invoice particulars", st_th),
            Paragraph("Details", st_th),
            Paragraph("Invoice particulars", st_th),
            Paragraph("Details", st_th),
        ],
        [
            Paragraph("Invoice No.", st_lbl),
            Paragraph(_esc(inv_no), st_val_b),
            Paragraph("Invoice Date", st_lbl),
            Paragraph(_esc(inv_date), st_val),
        ],
        [
            Paragraph("Date of Supply", st_lbl),
            Paragraph(_esc(supply_date), st_val),
            Paragraph("Reverse Charge", st_lbl),
            Paragraph(_esc(rev_charge), st_val),
        ],
        [
            Paragraph("Place of Supply (State and<br/>Code)", st_lbl),
            Paragraph(_esc(pos_display), st_val),
            Paragraph("Service period", st_lbl),
            Paragraph(_esc(svc_period), st_val),
        ],
    ]
    part_tbl = Table(part_rows, colWidths=[usable_w * 0.25, usable_w * 0.26, usable_w * 0.23, usable_w * 0.26])
    part_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), C_HDR_BG),
        ("GRID", (0, 0), (-1, -1), 0.65, C_GRID),
        ("BOX", (0, 0), (-1, -1), 0.85, C_BORDER),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(part_tbl)
    story.append(Spacer(1, 5))

    # 3. BILL TO / RECIPIENT
    story.append(Paragraph("BILL TO / RECIPIENT", st_sec))
    client_gstin = str(draft.get("client_gstin") or "").strip().upper() or "Unregistered / N.A."
    client_addr = str(draft.get("client_address") or "-").strip()
    delivery_loc = str(draft.get("delivery_location") or "").strip() or client_addr

    bill_rows = [
        [Paragraph("Client / Legal Name", st_lbl), Paragraph(_esc(draft.get("client_name") or "-"), st_val_b)],
        [Paragraph("Billing address", st_lbl), Paragraph(_esc(client_addr), st_val)],
        [Paragraph("GSTIN / UIN (if registered)", st_lbl), Paragraph(_esc(client_gstin), st_val)],
        [Paragraph("State and State Code", st_lbl), Paragraph(_esc(client_state_display), st_val)],
        [Paragraph("Delivery / Service location (if applicable)", st_lbl), Paragraph(_esc(delivery_loc), st_val)],
    ]
    bill_tbl = Table(bill_rows, colWidths=[usable_w * 0.31, usable_w * 0.69])
    bill_tbl.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_GRID),
        ("BOX", (0, 0), (-1, -1), 0.85, C_BORDER),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 3.8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.8),
    ]))
    story.append(bill_tbl)
    story.append(Spacer(1, 5))

    # 4. SERVICE DETAILS (dynamic rows + exact SAC per service)
    story.append(Paragraph("SERVICE DETAILS", st_sec))
    services = draft.get("services") or []
    svc_rows: list[list[Any]] = [[
        Paragraph("Sl.", st_th_c),
        Paragraph("Description of actual service supplied", st_th),
        Paragraph("SAC", st_th_c),
        Paragraph("Taxable value (INR)", st_th_r),
    ]]
    tax_inc = totals["tax_inclusive"]
    eff_div = (1.0 + (totals["gst_rate"] + totals["cess_rate"]) / 100.0) if (tax_inc and not totals["reverse_charge"]) else 1.0

    for idx, svc in enumerate(services, start=1):
        desc = str(svc.get("description") or "").strip()
        sac = str(svc.get("sac") or "998399").strip()
        raw_amt = float(svc.get("amount") or 0.0)
        line_val = round(raw_amt / eff_div, 2) if tax_inc else raw_amt
        svc_rows.append([
            Paragraph(str(idx), st_val_c),
            Paragraph(_esc(desc), st_val),
            Paragraph(_esc(sac), st_val_c),
            Paragraph(format_inr(line_val), st_val_r),
        ])

    # Keep clean minimum 2 blank/item rows aesthetic when only 1 service is present
    if len(services) == 1:
        svc_rows.append([Paragraph("", st_val_c), Paragraph("", st_val), Paragraph("", st_val_c), Paragraph("", st_val_r)])

    svc_rows.extend([
        ["", Paragraph("Gross service value", st_lbl), "", Paragraph(format_inr(totals["gross"]), st_val_r)],
        ["", Paragraph("Less: discount (if any)", st_lbl), "", Paragraph(format_inr(totals["discount"]), st_val_r)],
        ["", Paragraph("Net taxable value", st_lbl), "", Paragraph(format_inr(totals["net_taxable"]), st_val_rb)],
    ])
    svc_tbl = Table(
        svc_rows,
        colWidths=[usable_w * 0.06, usable_w * 0.56, usable_w * 0.16, usable_w * 0.22],
        repeatRows=1,
    )
    n_tot_start = len(svc_rows) - 3
    svc_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), C_HDR_BG),
        ("BACKGROUND", (0, len(svc_rows) - 1), (-1, len(svc_rows) - 1), C_TOT_BG),
        ("GRID", (0, 0), (-1, -1), 0.65, C_GRID),
        ("BOX", (0, 0), (-1, -1), 0.85, C_BORDER),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 4.2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4.2),
        ("TOPPADDING", (0, n_tot_start), (-1, -1), 3.6),
        ("BOTTOMPADDING", (0, n_tot_start), (-1, -1), 3.6),
    ]))
    story.append(svc_tbl)
    story.append(Spacer(1, 5))

    # 5. TAX SUMMARY AND TOTAL
    story.append(Paragraph("TAX SUMMARY AND TOTAL", st_sec))
    is_intra = totals["is_intra_state"]
    rc = totals["reverse_charge"]
    has_gst = (not rc) and totals["gst_rate"] > 0

    cgst_ok = has_gst and is_intra
    sgst_ok = has_gst and is_intra
    igst_ok = has_gst and (not is_intra)
    cess_ok = (not rc) and totals["cess"] > 0

    tax_rows = [
        [Paragraph("Tax component", st_th), Paragraph("Rate", st_th_c), Paragraph("Amount (INR)", st_th_r)],
        [
            Paragraph("CGST (intra-State, if applicable)", st_val),
            Paragraph(_fmt_rate(totals["cgst_rate"], cgst_ok), st_val_c),
            Paragraph(format_inr(totals["cgst"]) if cgst_ok else "N.A.", st_val_r),
        ],
        [
            Paragraph("SGST (intra-State, if applicable)", st_val),
            Paragraph(_fmt_rate(totals["sgst_rate"], sgst_ok), st_val_c),
            Paragraph(format_inr(totals["sgst"]) if sgst_ok else "N.A.", st_val_r),
        ],
        [
            Paragraph("IGST (inter-State, if applicable)", st_val),
            Paragraph(_fmt_rate(totals["igst_rate"], igst_ok), st_val_c),
            Paragraph(format_inr(totals["igst"]) if igst_ok else "N.A.", st_val_r),
        ],
        [
            Paragraph("Cess (if applicable)", st_val),
            Paragraph(_fmt_rate(totals["cess_rate"], cess_ok) if totals["cess_rate"] > 0 else ("Flat" if cess_ok else "N.A."), st_val_c),
            Paragraph(format_inr(totals["cess"]) if cess_ok else "N.A.", st_val_r),
        ],
        [
            Paragraph("Grand total (including applicable tax)", st_lbl),
            Paragraph("", st_val_c),
            Paragraph(format_inr(totals["grand_total"]), st_val_rb),
        ],
    ]
    tax_tbl = Table(tax_rows, colWidths=[usable_w * 0.54, usable_w * 0.21, usable_w * 0.25])
    tax_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), C_HDR_BG),
        ("BACKGROUND", (0, -1), (-1, -1), C_TOT_BG),
        ("GRID", (0, 0), (-1, -1), 0.65, C_GRID),
        ("BOX", (0, 0), (-1, -1), 0.85, C_BORDER),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 3.8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.8),
    ]))
    story.append(tax_tbl)
    story.append(Paragraph(f"<b>Amount in words:</b> {_esc(totals['amount_in_words'])}", st_words))

    # 6. PAYMENT DETAILS
    story.append(Paragraph("PAYMENT DETAILS", st_sec))
    pay_rows = [
        [
            Paragraph("Account Holder", st_lbl),
            Paragraph(_esc(bank["account_holder"]), st_val),
            Paragraph("Bank", st_lbl),
            Paragraph(_esc(bank["bank_name"]), st_val),
        ],
        [
            Paragraph("Account No.", st_lbl),
            Paragraph(_esc(bank["account_no"]), st_val_b),
            Paragraph("IFSC", st_lbl),
            Paragraph(_esc(bank["ifsc"]), st_val_b),
        ],
        [
            Paragraph("Branch", st_lbl),
            Paragraph(_esc(bank["branch"]), st_val),
            Paragraph("Account Type", st_lbl),
            Paragraph(_esc(bank["account_type"]), st_val),
        ],
    ]
    pay_tbl = Table(pay_rows, colWidths=[usable_w * 0.17, usable_w * 0.36, usable_w * 0.17, usable_w * 0.30])
    pay_tbl.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_GRID),
        ("BOX", (0, 0), (-1, -1), 0.85, C_BORDER),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 3.8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.8),
    ]))
    story.append(pay_tbl)

    # 7. Declaration & Authorised Signatory
    story.append(
        Paragraph(
            "Declaration: We certify that the particulars stated in this invoice accurately reflect the services supplied and applicable taxes.",
            st_decl,
        )
    )
    story.append(Paragraph(f"For {_esc(sup['legal_name'])}", st_sig_hdr))
    story.append(
        Paragraph(
            f"{_esc(sup['signatory_text'])} &nbsp;|&nbsp; Signature / Digital Signature: ________________________",
            st_sig,
        )
    )
    rc_note = " | Tax payable under Reverse Charge Mechanism." if rc else ""
    story.append(
        Paragraph(
            f"Note: Computer-generated GST tax invoice. Verify SAC classification, place of supply &amp; e-invoice applicability if required.{rc_note}",
            st_note,
        )
    )

    doc.build(story)
    return buf.getvalue()
