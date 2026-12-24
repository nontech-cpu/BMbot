# WTBC Beyond Marketing LLP — GST Tax Invoice Bot Deployment Guide

## 1. Create a NEW Telegram Bot
1. Open **@BotFather** on Telegram → `/newbot`.
2. Name it e.g. `WTBC GST Invoice Bot`.
3. Copy the **Bot Token** → set as `TELEGRAM_BOT_TOKEN`.

## 2. Google Apps Script Bridge (Auto-Creates Sheet)
1. Open https://script.google.com/home → **New project**.
2. Paste `google_apps_script/sheets_bridge.gs`.
3. Replace `SECRET_TOKEN` (line 18) with a random password (`SHEETS_WEBHOOK_SECRET`).
4. **Deploy → New deployment → Type: Web app** (`Execute as: Me`, `Who has access: Anyone`).
5. Copy the Web App URL → set as `GOOGLE_SHEET_WEBHOOK_URL`.
   *(On first invoice, it automatically creates **"WTBC Beyond Marketing - GST Invoices"** with `Invoices_Summary` and `Invoice_Services` tabs.)*

## 3. Upstash Redis + AI Keys
- Create a free **Upstash Redis** DB (or reuse the existing one — all WTBC keys use the isolated `wtbc:*` prefix).
- Set `GEMINI_API_KEY` (required for Voice + Image/PDF/Excel extraction) and optional `GROQ_API_KEY` fallback.
- Set `ALLOWED_USER_IDS` (comma-separated Telegram user IDs of owner/managers).

## 4. Deploy to Vercel
1. Push `beyond_marketing_bot/` to a **separate GitHub repo**.
2. Import into **Vercel** (Python runtime, Root Directory = `/`).
3. Add all variables from `.env.example` in **Vercel → Settings → Environment Variables**.
4. Deploy → copy your URL (e.g. `https://wtbc-invoice-bot.vercel.app`).
5. Register Telegram webhook once:
   ```text
   https://api.telegram.org/bot<TELEGRAM_BOT_TOKEN>/setWebhook?url=https://<YOUR_VERCEL_URL>/api/webhook&secret_token=<TELEGRAM_WEBHOOK_SECRET>
   ```
