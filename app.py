"""
Root Flask Entrypoint (`app.py`) for Vercel Python Runtime — WTBC BEYOND MARKETING LLP Bot.

Routes:
- GET  /            -> Health check
- GET  /api/webhook -> Webhook health check
- POST /api/webhook -> Telegram Bot Webhook
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

from flask import Flask, jsonify, request

ROOT_DIR = Path(__file__).resolve().parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from lib.webhook_handler import process_telegram_update

app = Flask(__name__)


@app.get("/")
def index():
    return jsonify({"ok": True, "service": "WTBC Beyond Marketing LLP GST Invoice Bot", "rev": "v1"})


@app.route("/api/webhook", methods=["GET", "POST"])
def webhook():
    if request.method == "GET":
        return jsonify({"ok": True, "service": "WTBC Beyond Marketing LLP GST Invoice Bot", "rev": "v1"})

    expected_secret = os.getenv("TELEGRAM_WEBHOOK_SECRET", "").strip()
    if expected_secret:
        got = request.headers.get("X-Telegram-Bot-Api-Secret-Token", "")
        if got != expected_secret:
            return jsonify({"ok": False, "error": "Forbidden"}), 403

    try:
        update = request.get_json(force=True, silent=True) or {}
        process_telegram_update(update)
        return jsonify({"ok": True}), 200
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 200
