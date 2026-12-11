#!/usr/bin/env python3
"""Webhook server that triggers sushilrun.py via HTTP for cron-job.org."""

import subprocess
import sys
import os
from flask import Flask, request, jsonify

app = Flask(__name__)

WEBHOOK_TOKEN = os.environ.get("WEBHOOK_TOKEN", "")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def verify_token(auth_header):
    if not WEBHOOK_TOKEN:
        return False
    if not auth_header or not auth_header.startswith("Bearer "):
        return False
    return auth_header.split(" ", 1)[1] == WEBHOOK_TOKEN


@app.route("/run-sushilrun", methods=["POST"])
def run_sushilrun():
    auth = request.headers.get("Authorization", "")
    if not verify_token(auth):
        return jsonify({"error": "Unauthorized"}), 401

    try:
        result = subprocess.run(
            [sys.executable, "sushilrun.py"],
            cwd=BASE_DIR,
            capture_output=True,
            text=True,
            timeout=600,
        )
        return jsonify({
            "success": result.returncode == 0,
            "returncode": result.returncode,
            "stdout": result.stdout[-2000:],
            "stderr": result.stderr[-2000:],
        }), 200 if result.returncode == 0 else 500
    except subprocess.TimeoutExpired:
        return jsonify({"error": "Timeout"}), 504
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok"}), 200


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
