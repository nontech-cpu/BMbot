/**
 * WTBC BEYOND MARKETING LLP — Auto Google Sheet Bridge for GST Tax Invoice Bot
 *
 * SETUP (2 Minutes):
 * 1. Open https://script.google.com/home -> New project -> paste this entire file.
 * 2. Set SECRET_TOKEN below to a random secret password (same as SHEETS_WEBHOOK_SECRET on Vercel).
 * 3. Click Deploy -> New deployment -> Type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Authorize permissions -> copy Web App URL -> paste into GOOGLE_SHEET_WEBHOOK_URL on Vercel.
 *
 * Automatically creates "WTBC Beyond Marketing - GST Invoices" in your Google Drive with 2 tabs:
 *   - Invoices_Summary (1 row per Tax Invoice with GST breakup)
 *   - Invoice_Services (1 row per service line item with exact SAC code)
 */

const SECRET_TOKEN = 'CHANGE_THIS_TO_A_RANDOM_SECRET';
const SPREADSHEET_TITLE = 'WTBC Beyond Marketing - GST Invoices';

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (SECRET_TOKEN !== 'CHANGE_THIS_TO_A_RANDOM_SECRET' && body.secret !== SECRET_TOKEN) {
      return jsonOut_({ ok: false, error: 'Unauthorized secret' });
    }

    const ensured = ensureSpreadsheet_();
    const ss = ensured.ss;

    if (body.action === 'init') {
      return jsonOut_({
        ok: true,
        sheet_id: ss.getId(),
        sheet_url: ss.getUrl(),
        created_now: ensured.created_now
      });
    }

    if (body.action === 'append_invoice') {
      const tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
      const ts = Utilities.formatDate(new Date(), tz, 'dd-MMM-yyyy HH:mm:ss');
      appendSingleInvoice_(ss.getSheetByName('Invoices_Summary'), ss.getSheetByName('Invoice_Services'), body.invoice || {}, ts);
      return jsonOut_({ ok: true, sheet_id: ss.getId(), sheet_url: ss.getUrl(), created_now: ensured.created_now });
    }

    if (body.action === 'batch_append_invoices') {
      const tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
      const ts = Utilities.formatDate(new Date(), tz, 'dd-MMM-yyyy HH:mm:ss');
      const sumSh = ss.getSheetByName('Invoices_Summary');
      const svcSh = ss.getSheetByName('Invoice_Services');
      const list = body.invoices || [];
      list.forEach(inv => appendSingleInvoice_(sumSh, svcSh, inv || {}, ts));
      return jsonOut_({ ok: true, count: list.length, sheet_id: ss.getId(), sheet_url: ss.getUrl(), created_now: ensured.created_now });
    }

    if (body.action === 'find_invoices') {
      const q = String(body.query || '').toLowerCase().trim().replace(/\s+/g, ' ');
      if (!q) return jsonOut_({ ok: true, found: false, invoices: [] });
      const limit = Math.max(1, Math.min(20, Number(body.limit || 8)));

      const sumVals = ss.getSheetByName('Invoices_Summary').getDataRange().getValues();
      const svcVals = ss.getSheetByName('Invoice_Services').getDataRange().getValues();
      const qClean = q.replace(/[^a-z0-9\s]+/g, ' ').replace(/\s+/g, ' ').trim();
      const qToks = qClean.split(' ').filter(t => t.length >= 2 && !['pvt', 'ltd', 'llp', 'limited', 'private'].includes(t));

      const exact = [];
      const partial = [];
      for (let r = sumVals.length - 1; r >= 1; r--) {
        const row = sumVals[r];
        const invNo = String(row[1] || '').toLowerCase().trim();
        const client = String(row[6] || '').toLowerCase().trim().replace(/\s+/g, ' ');
        const clientClean = client.replace(/[^a-z0-9\s]+/g, ' ').replace(/\s+/g, ' ').trim();
        if (q === invNo || q === client || (qClean && qClean === clientClean)) {
          exact.push(row);
        } else if ((q.length >= 3 && (client.includes(q) || q.includes(client) || (qClean && clientClean.includes(qClean)))) ||
                   (qToks.length > 0 && qToks.every(t => clientClean.includes(t)))) {
          partial.push(row);
        }
      }

      const matched = exact.concat(partial).slice(0, limit);
      if (matched.length === 0) return jsonOut_({ ok: true, found: false, invoices: [] });

      const out = matched.map(row => buildInvoiceObj_(row, svcVals));
      return jsonOut_({ ok: true, found: true, invoices: out });
    }

    return jsonOut_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function appendSingleInvoice_(sumSh, svcSh, inv, ts) {
  const services = inv.services || [];
  const svcSummary = services
    .map((s, i) => `${i + 1}. ${s.description} [SAC ${s.sac}] — ₹${s.amount}`)
    .join('\n');

  sumSh.appendRow([
    ts,
    inv.invoice_no || '',
    inv.invoice_date || '',
    inv.date_of_supply || '',
    inv.reverse_charge || 'No',
    inv.service_period || '',
    inv.client_name || '',
    inv.client_address || '',
    inv.client_gstin || '',
    inv.place_of_supply || '',
    inv.delivery_location || '',
    svcSummary,
    Number(inv.gross || 0),
    Number(inv.discount || 0),
    Number(inv.net_taxable || 0),
    Number(inv.cgst || 0),
    Number(inv.sgst || 0),
    Number(inv.igst || 0),
    Number(inv.cess || 0),
    Number(inv.grand_total || 0),
    inv.created_by || ''
  ]);
  const r = sumSh.getLastRow();
  sumSh.getRange(r, 12).setWrap(true);
  sumSh.getRange(r, 13, 1, 8).setNumberFormat('₹#,##0.00');

  services.forEach((s, i) => {
    svcSh.appendRow([
      ts,
      inv.invoice_no || '',
      inv.client_name || '',
      i + 1,
      s.description || '',
      s.sac || '',
      Number(s.amount || 0),
      Number(inv.gst_rate || 18)
    ]);
    svcSh.getRange(svcSh.getLastRow(), 7).setNumberFormat('₹#,##0.00');
  });
}

function buildInvoiceObj_(row, svcVals) {
  const invNo = String(row[1] || '');
  const svcs = [];
  let gstRate = 18;
  for (let r = 1; r < svcVals.length; r++) {
    const sr = svcVals[r];
    if (String(sr[1] || '') === invNo) {
      svcs.push({
        description: String(sr[4] || ''),
        sac: String(sr[5] || ''),
        amount: Number(sr[6] || 0)
      });
      if (sr[7] !== '' && sr[7] !== null && sr[7] !== undefined) {
        gstRate = Number(sr[7]);
      }
    }
  }
  const pos = String(row[9] || '');
  const codeMatch = pos.match(/\b(\d{2})\b/);
  return {
    invoice_no: invNo,
    invoice_date: String(row[2] || ''),
    date_of_supply: String(row[3] || ''),
    reverse_charge: String(row[4] || 'No'),
    service_period: String(row[5] || ''),
    client_name: String(row[6] || ''),
    client_address: String(row[7] || ''),
    client_gstin: String(row[8] || ''),
    place_of_supply: pos,
    place_of_supply_code: codeMatch ? codeMatch[1] : '',
    delivery_location: String(row[10] || ''),
    discount: Number(row[13] || 0),
    gst_rate: gstRate,
    cess_amount: Number(row[18] || 0),
    services: svcs
  };
}

function ensureSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('WTBC_SHEET_ID');
  if (savedId) {
    try {
      return { ss: SpreadsheetApp.openById(savedId), created_now: false };
    } catch (e) {}
  }

  const ss = SpreadsheetApp.create(SPREADSHEET_TITLE);
  props.setProperty('WTBC_SHEET_ID', ss.getId());

  const sumSh = ss.getSheets()[0];
  sumSh.setName('Invoices_Summary');
  const sumHeaders = [
    'Timestamp', 'Invoice No', 'Invoice Date', 'Date of Supply', 'Reverse Charge',
    'Service Period', 'Client / Legal Name', 'Billing Address', 'Client GSTIN/UIN',
    'Place of Supply', 'Delivery Location', 'Services & SAC',
    'Gross Value', 'Discount', 'Net Taxable', 'CGST', 'SGST', 'IGST', 'Cess', 'Grand Total', 'Created By'
  ];
  styleHeader_(sumSh, sumHeaders);
  sumSh.setColumnWidth(7, 200);
  sumSh.setColumnWidth(12, 340);

  const svcSh = ss.insertSheet('Invoice_Services');
  const svcHeaders = ['Timestamp', 'Invoice No', 'Client Name', 'Sl No', 'Service Description', 'SAC Code', 'Taxable Value', 'GST Rate (%)'];
  styleHeader_(svcSh, svcHeaders);
  svcSh.setColumnWidth(5, 320);

  return { ss: ss, created_now: true };
}

function styleHeader_(sheet, headers) {
  sheet.appendRow(headers);
  const rng = sheet.getRange(1, 1, 1, headers.length);
  rng.setBackground('#17375E');
  rng.setFontColor('#FFFFFF');
  rng.setFontWeight('bold');
  rng.setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
