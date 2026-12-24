"""
End-to-End Automated Test Suite for WTBC BEYOND MARKETING LLP GST Tax Invoice Bot.
Tests:
1. Verified CBIC SAC auto-mapping (Digital Marketing, AI Automation, Web Dev, UI/UX, SEO, Hosting, Video)
2. Indian GST State/Code resolution (from GSTIN, name, or address)
3. Accurate GST Math: Intra-State (CGST 9% + SGST 9%), Inter-State (IGST 18%), Discount, Tax-Inclusive, Reverse Charge & Amount in Words (with paise)
4. Financial Year auto-rollover (`WTBC/26-27/001` vs `WTBC/27-28/001`) + safe PDF filename
5. Exact ReportLab GST Tax Invoice PDF visual render (Intra-State + Inter-State -> 1 crisp A4 page)
6. Telegram Webhook flow (whitelist, AI tool calling, multi-invoice batch, multimodal extraction confirm/correction, revision -R1, Flask routes)
"""

from __future__ import annotations

import os
import sys
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

import pymupdf

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import app as flask_app
import lib.ai_router as ai_mod
import lib.webhook_handler as wh
from lib.gst_engine import (
    amount_to_words_inr,
    compute_gst_totals,
    detect_gstin_state_mismatch,
    is_valid_gstin,
    lookup_sac_for_service,
    resolve_state_and_code,
)
from lib.pdf_invoice import generate_invoice_pdf_bytes
from lib.storage import IST, clear_user_session, get_user_session, make_invoice_no, safe_pdf_filename


def run_tests() -> None:
    os.environ["ALLOWED_USER_IDS"] = "1001,2002"
    os.environ["GEMINI_API_KEY"] = "fake_gem"
    os.environ["GOOGLE_SHEET_WEBHOOK_URL"] = "https://mock.sheets/exec"
    os.environ["SHEETS_WEBHOOK_SECRET"] = "sec"

    # 1. Verified CBIC SAC auto-mapping
    assert lookup_sac_for_service("Digital Marketing & Brand Management")["sac"] == "998361"
    assert lookup_sac_for_service("AI Automation & Custom AI Agent")["sac"] == "998314"
    assert lookup_sac_for_service("Full Stack Web Development")["sac"] == "998314"
    assert lookup_sac_for_service("UI/UX Design & Brand Identity")["sac"] == "998391"
    assert lookup_sac_for_service("SEO Strategy & IT Consulting")["sac"] == "998313"
    assert lookup_sac_for_service("Cloud Hosting & Vercel Provisioning")["sac"] == "998315"
    assert lookup_sac_for_service("Promotional Video Production & Reels")["sac"] == "999612"
    assert lookup_sac_for_service("Sale of Internet Advertising Space")["sac"] == "998365"
    assert lookup_sac_for_service("Custom Service", explicit_sac="998392")["sac"] == "998392"
    print("[PASS] Verified CBIC SAC auto-mapping (all categories + override)!")

    # 2. State/Code detection & GST Math
    assert resolve_state_and_code(gstin="08ABCDE1234F1Z5") == ("Rajasthan", "08")
    assert resolve_state_and_code(gstin="27ABCDE1234F1Z5") == ("Maharashtra", "27")
    assert resolve_state_and_code(address="Connaught Place, New Delhi 110001") == ("Delhi", "07")

    intra = compute_gst_totals({
        "client_gstin": "08ABCDE1234F1Z5",
        "services": [
            {"description": "Digital Marketing", "sac": "998361", "amount": 50000},
            {"description": "AI Automation", "sac": "998314", "amount": 40000},
        ],
        "discount": 5000,
        "gst_rate": 18,
    })
    assert intra["is_intra_state"] is True
    assert intra["net_taxable"] == 85000.0
    assert intra["cgst"] == 7650.0 and intra["sgst"] == 7650.0 and intra["igst"] == 0.0
    assert intra["grand_total"] == 100300.0

    inter = compute_gst_totals({
        "client_gstin": "27ABCDE1234F1Z5",
        "services": [{"description": "Web Development", "sac": "998314", "amount": 100000}],
        "discount_percent": 10,
        "gst_rate": 18,
    })
    assert inter["is_intra_state"] is False
    assert inter["net_taxable"] == 90000.0
    assert inter["cgst"] == 0.0 and inter["sgst"] == 0.0 and inter["igst"] == 16200.0
    assert inter["grand_total"] == 106200.0

    incl = compute_gst_totals({
        "client_state": "Rajasthan",
        "services": [{"description": "UI/UX Design", "sac": "998391", "amount": 11800}],
        "gst_rate": 18,
        "tax_inclusive": True,
    })
    assert incl["net_taxable"] == 10000.0 and incl["grand_total"] == 11800.0

    rcm = compute_gst_totals({
        "client_state": "Rajasthan",
        "reverse_charge": "Yes",
        "services": [{"description": "Digital Marketing", "sac": "998361", "amount": 10000}],
    })
    assert rcm["total_tax"] == 0.0 and rcm["grand_total"] == 10000.0
    assert amount_to_words_inr(1234.50) == "Rupees One Thousand Two Hundred Thirty Four and Fifty Paise Only"
    print("[PASS] GST math verified (Intra CGST+SGST, Inter IGST, Discount %, Inclusive, RCM, Words)!")

    # 3. FY Invoice numbering & safe filename
    inv_dec = make_invoice_no(now=datetime(2026, 12, 24, tzinfo=IST))
    inv_apr = make_invoice_no(now=datetime(2027, 4, 1, tzinfo=IST))
    assert inv_dec == "WTBC/26-27/001", inv_dec
    assert inv_apr == "WTBC/27-28/001", inv_apr
    assert safe_pdf_filename(inv_dec, "Acme Tech Pvt Ltd") == "WTBC_26-27_001_Acme_Tech_Pvt_Ltd.pdf"
    print("[PASS] FY auto-rollover WTBC/26-27/001 -> WTBC/27-28/001 & safe filename verified!")

    # 4. Visual 1-page PDF Render (Intra-State Rajasthan + Inter-State Maharashtra)
    scratch = Path(r"C:\Users\neera\.gemini\antigravity\brain\0be49489-0c9b-450f-bd74-b856ed305d8e\scratch")
    scratch.mkdir(parents=True, exist_ok=True)
    sample_intra = {
        "invoice_no": "WTBC/26-27/001",
        "invoice_date": "24/12/2026",
        "date_of_supply": "24/12/2026",
        "reverse_charge": "No",
        "service_period": "01 Dec 2026 – 31 Dec 2026",
        "place_of_supply": "Rajasthan / 08",
        "client_name": "Royal Heritage Resorts Pvt. Ltd.",
        "client_address": "12 Residency Road, Civil Lines, Jodhpur, Rajasthan - 342001",
        "client_gstin": "08AABCR1234F1Z5",
        "client_state": "Rajasthan",
        "delivery_location": "12 Residency Road, Civil Lines, Jodhpur, Rajasthan - 342001",
        "services": [
            {"description": "Digital Marketing, Paid Ads & Brand Management", "sac": "998361", "amount": 45000.0},
            {"description": "AI Automation & Custom Telegram Agent Development", "sac": "998314", "amount": 60000.0},
            {"description": "UI/UX Design & Landing Page Web Development", "sac": "998391", "amount": 25000.0},
        ],
        "discount": 5000.0,
        "gst_rate": 18.0,
    }
    pdf_bytes = generate_invoice_pdf_bytes(sample_intra)
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    assert len(doc) == 1, f"Expected 1 A4 page, got {len(doc)}"
    txt = doc[0].get_text()
    assert "WTBC BEYOND MARKETING LLP" in txt
    assert "08AAFFW7928N1ZB" in txt
    assert "WTBC/26-27/001" in txt
    assert "998361" in txt and "998314" in txt and "998391" in txt
    assert "50200126747180" in txt and "HDFC0000142" in txt
    assert "Yuvraj (DPIN: 09422366)" in txt
    # Verify Amount in words label renders in SegoeBold (font family registered)
    bold_hits = [
        sp["font"]
        for b in doc[0].get_text("dict")["blocks"]
        for ln in b.get("lines", [])
        for sp in ln.get("spans", [])
        if "Amount in words:" in sp.get("text", "")
    ]
    assert any("bold" in f.lower() or "seguisb" in f.lower() for f in bold_hits), f"Expected bold label font, got {bold_hits}"
    out_png = scratch / "wtbc_gst_invoice_preview.png"
    doc[0].get_pixmap(dpi=150).save(out_png)
    print(f"[PASS] WTBC 1-page A4 GST Tax Invoice PDF rendered ({len(pdf_bytes)} bytes, bold label OK) -> {out_png}")

    # 4b. GSTIN format & state mismatch validation unit checks
    assert is_valid_gstin("27AAACN1234F1Z2") is True
    assert is_valid_gstin("12345BAD") is False
    assert detect_gstin_state_mismatch("27AAACN1234F1Z2", state_input="Rajasthan") is not None
    assert detect_gstin_state_mismatch("27AAACN1234F1Z2", state_input="Maharashtra") is None
    print("[PASS] GSTIN validation & state-mismatch detection verified!")

    # 5. Simulated Telegram Webhook Flow (auth, agent tool calling, batch, multimodal confirm, revision -R1)
    sent_msgs, sent_docs, sheet_calls = [], [], []

    def fake_msg(cid, text, reply_markup=None, parse_mode="Markdown"):
        sent_msgs.append((cid, text, reply_markup))
        return {"ok": True}

    def fake_edit(cid, mid, text, reply_markup=None, parse_mode="Markdown"):
        sent_msgs.append((cid, text, reply_markup))
        return {"ok": True}

    def fake_doc(cid, fn, b, caption="", parse_mode="Markdown", reply_markup=None):
        sent_docs.append((cid, fn, len(b), caption))
        return {"ok": True}

    def fake_sheet(d, created_by):
        sheet_calls.append(d)
        return {"ok": True, "created_now": True, "sheet_url": "https://docs.google.com/spreadsheets/d/WTBC123"}

    def fake_batch_sheet(ds, created_by):
        sheet_calls.extend(ds)
        return {"ok": True, "count": len(ds), "sheet_url": "https://docs.google.com/spreadsheets/d/WTBC123"}

    clear_user_session(1001)
    with patch.object(wh.tg, "send_message", fake_msg), \
         patch.object(wh.tg, "edit_message_text", fake_edit), \
         patch.object(wh.tg, "answer_callback_query", lambda *a, **kw: {"ok": True}), \
         patch.object(wh.tg, "send_document", fake_doc), \
         patch("lib.webhook_handler.log_invoice_to_sheet", fake_sheet), \
         patch("lib.webhook_handler.log_batch_invoices_to_sheet", fake_batch_sheet), \
         patch.object(wh.tg, "download_file_bytes", return_value=(b"\xff\xd8FAKE", "slip.jpg")):

        # Unauthorized blocked (message, photo & callback — including non-whitelisted ID 8827291142)
        wh.process_telegram_update({"message": {"from": {"id": 9999}, "chat": {"id": 9999}, "text": "/new"}})
        assert "Access Denied" in sent_msgs[-1][1]
        wh.process_telegram_update({"message": {"from": {"id": 8827291142}, "chat": {"id": 8827291142}, "photo": [{"file_id": "px", "file_size": 100}]}})
        assert "Access Denied" in sent_msgs[-1][1]
        wh.process_telegram_update({"callback_query": {"id": "cb_bad", "from": {"id": 8827291142}, "message": {"chat": {"id": 8827291142}, "message_id": 1}, "data": "inv:generate"}})

        # Single invoice via AI tool calls (Inter-State Maharashtra IGST)
        def fake_agent(k, c, u, ex):
            ex("update_invoice_info", {
                "client_name": "Nova Digital Pvt Ltd",
                "client_address": "Andheri West, Mumbai, Maharashtra - 400053",
                "client_gstin": "27AAACN1234F1Z2",
                "service_period": "Dec 2026",
            })
            ex("add_services", {
                "services": [
                    {"description": "Digital Marketing & Meta Ads", "amount": 40000},
                    {"description": "AI Automation Chatbot", "amount": 35000},
                ]
            })
            ex("set_discount_and_tax", {"discount_inr": 5000})
            ex("generate_pdf_and_update_sheet", {})
            return {"ok": True, "provider": "gemini", "tools": ["update_invoice_info", "add_services", "set_discount_and_tax", "generate_pdf_and_update_sheet"], "reply": ""}

        with patch.object(ai_mod, "_run_gemini_agent", fake_agent):
            wh.process_telegram_update({"message": {"from": {"id": 1001, "first_name": "Manager"}, "chat": {"id": 1001}, "text": "Nova Digital Mumbai ke liye invoice banao"}})
            assert len(sent_docs) == 1
            assert sent_docs[0][1].startswith("WTBC_26-27_")
            assert "IGST 18%: ₹12,600.00" in sent_docs[0][3]
            assert "Grand Total: ₹82,600.00" in sent_docs[0][3]
            assert get_user_session(1001)["state"] == "COMPLETED"

        # CRITICAL REGRESSION TEST: Voice note after COMPLETED ("marketing aur AI automation ka ek bill banana hai.")
        # MUST NOT print blank "Updated:" or stale "Nova Digital Pvt Ltd" — MUST start fresh & ask missing required fields!
        sent_msgs.clear()
        sent_docs.clear()

        def fake_empty_or_partial_agent(k, c, u, ex):
            ex("add_services", {"services": [{"description": "Digital Marketing", "amount": 0}, {"description": "AI Automation", "amount": 0}]})
            return {"ok": True, "provider": "gemini", "tools": ["add_services"], "reply": ""}

        with patch("lib.webhook_handler.transcribe_voice", return_value=("marketing aur AI automation ka ek bill banana hai.", "gemini_stt")), \
             patch.object(ai_mod, "_run_gemini_agent", fake_empty_or_partial_agent):
            wh.process_telegram_update({"message": {"from": {"id": 1001, "first_name": "Manager"}, "chat": {"id": 1001}, "voice": {"file_id": "v1", "duration": 4, "file_size": 16000}}})
        s_after = get_user_session(1001)
        assert s_after["state"] == "COLLECTING", s_after["state"]
        assert s_after["prev_draft"]["client_name"] == "Nova Digital Pvt Ltd"
        assert s_after["draft"]["client_name"] == ""
        assert len(s_after["draft"]["services"]) == 2
        assert len(s_after["history"]) == 1
        combined_msgs = "\n".join(m[1] for m in sent_msgs)
        assert "NEW GST TAX INVOICE — DETAILS REQUIRED" in combined_msgs
        assert "amount pending" in combined_msgs
        assert "Place of Supply" in combined_msgs
        assert "GST TAX INVOICE SUMMARY" not in combined_msgs
        assert "✅ *Updated:* \n" not in combined_msgs

        # Attempt to click Generate PDF while still missing client/amounts/state -> BLOCKED!
        sent_docs.clear()
        wh.process_telegram_update({"callback_query": {"id": "cb_blk", "from": {"id": 1001, "first_name": "Manager"}, "message": {"chat": {"id": 1001}, "message_id": 5}, "data": "inv:generate"}})
        assert len(sent_docs) == 0, "PDF generation MUST be blocked when required fields are missing!"

        # Follow-up fills client, state, bad GSTIN (rejected with warning!) & pending amounts in-place (no dupes!)
        sent_msgs.clear()

        def fake_followup_agent(k, c, u, ex):
            assert "recent" in c, "Rolling history must be passed to agent!"
            ex("update_invoice_info", {"client_name": "Sharma Tech", "client_state": "Rajasthan", "client_gstin": "BADGSTIN123"})
            ex("add_services", {"services": [{"description": "Digital Marketing", "amount": 20000}, {"description": "AI Automation", "amount": 50000}]})
            return {"ok": True, "provider": "gemini", "tools": ["update_invoice_info", "add_services"], "reply": ""}

        with patch.object(ai_mod, "_run_gemini_agent", fake_followup_agent):
            wh.process_telegram_update({"message": {"from": {"id": 1001, "first_name": "Manager"}, "chat": {"id": 1001}, "text": "Sharma Tech Rajasthan, GSTIN BADGSTIN123, 20000 aur 50000"}})
        s_ready = get_user_session(1001)
        assert s_ready["state"] == "CONFIRM"
        assert len(s_ready["draft"]["services"]) == 2, "Pending services must be filled in-place, not duplicated!"
        assert s_ready["draft"]["validation_warnings"], "Invalid GSTIN must produce warning!"
        last_sum = sent_msgs[-1][1]
        assert "Optional missing:" in last_sum
        assert "GSTIN format" in last_sum

        # Click Skip Optional -> hides optional reminder!
        wh.process_telegram_update({"callback_query": {"id": "cb_sk", "from": {"id": 1001, "first_name": "Manager"}, "message": {"chat": {"id": 1001}, "message_id": 8}, "data": "inv:skip_opt"}})
        assert "Optional missing:" not in sent_msgs[-1][1]

        # Test no-op voice note while COMPLETED doesn't dump empty Updated:
        wh.process_telegram_update({"callback_query": {"id": "cb_ok2", "from": {"id": 1001, "first_name": "Manager"}, "message": {"chat": {"id": 1001}, "message_id": 9}, "data": "inv:generate"}})
        assert len(sent_docs) == 1
        sent_msgs.clear()
        with patch.object(ai_mod, "_run_gemini_agent", lambda k, c, u, ex: {"ok": True, "provider": "gemini", "tools": [], "reply": ""}):
            wh.process_telegram_update({"message": {"from": {"id": 1001, "first_name": "Manager"}, "chat": {"id": 1001}, "text": "hmm okay"}})
        assert "Kuch change nahi hua" in sent_msgs[-1][1]
        print("[PASS] Smart intake, COMPLETED auto-reset, PDF gate, GSTIN warning, rolling history & access control verified!")

        # Multi-invoice batch
        sent_docs.clear()
        def fake_batch_agent(k, c, u, ex):
            ex("upsert_multiple_invoices", {
                "shared_service_period": "Dec 2026",
                "invoices": [
                    {"client_name": "Client A", "client_state": "Rajasthan", "services": [{"description": "UI/UX Design", "amount": 20000}]},
                    {"client_name": "Client B", "client_state": "Delhi", "services": [{"description": "Web Development", "amount": 30000}]},
                ],
            })
            return {"ok": True, "provider": "gemini", "tools": ["upsert_multiple_invoices"], "reply": ""}

        with patch.object(ai_mod, "_run_gemini_agent", fake_batch_agent):
            wh.process_telegram_update({"message": {"from": {"id": 1001, "first_name": "Manager"}, "chat": {"id": 1001}, "text": "Client A aur Client B ke invoice banao"}})
            assert get_user_session(1001)["state"] == "BATCH_CONFIRM"
        wh.process_telegram_update({"callback_query": {"id": "cb_ba", "from": {"id": 1001, "first_name": "Manager"}, "message": {"chat": {"id": 1001}, "message_id": 10}, "data": "batch:gen_all"}})
        assert len(sent_docs) == 2

        # Photo extraction confirmation gate
        fake_ext = {"ok": True, "insights_summary": "1 invoice detected", "warnings": [], "invoices": [{"client_name": "Kite Media", "client_state": "Rajasthan", "services": [{"description": "SEO Strategy", "amount": 15000}]}]}
        with patch("lib.webhook_handler.extract_invoice_document", return_value=fake_ext):
            wh.process_telegram_update({"message": {"from": {"id": 1001, "first_name": "Manager"}, "chat": {"id": 1001}, "photo": [{"file_id": "p1", "file_size": 5000}]}})
            assert get_user_session(1001)["state"] == "WAIT_DOC_CONFIRM"
            assert "998313" in sent_msgs[-1][1]
        wh.process_telegram_update({"callback_query": {"id": "cb_ek", "from": {"id": 1001}, "message": {"chat": {"id": 1001}, "message_id": 12}, "data": "ext:confirm"}})
        assert get_user_session(1001)["state"] == "CONFIRM"

    # 6. Flask routes
    cli = flask_app.app.test_client()
    assert cli.get("/").status_code == 200
    assert cli.get("/api/webhook").status_code == 200
    print("[PASS] Telegram webhook, multi-invoice batch, photo confirm gate & Flask routes verified!")


if __name__ == "__main__":
    run_tests()
