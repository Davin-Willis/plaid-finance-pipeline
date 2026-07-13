#!/usr/bin/env python3
"""
link_setup.py — one-time Plaid connection flow, run once per institution.

Usage:
    python3 link_setup.py "Checking Bank"
    python3 link_setup.py "Card A"
    ...

It creates a Plaid Hosted Link session, prints a URL, you open that URL
in your browser ON YOUR PC (not the server), log in to the institution,
and complete the flow. The script polls until you finish, exchanges the
public token, and saves the access token to tokens.json under the label
you gave it.

Requires .env in the same folder with:
    PLAID_CLIENT_ID=...
    PLAID_SECRET=...
    PLAID_ENV=production
"""
import json
import os
import sys
import time
from pathlib import Path

import requests

BASE_DIR = Path(__file__).resolve().parent
ENV_PATH = BASE_DIR / ".env"
TOKENS_PATH = BASE_DIR / "tokens.json"


def load_env():
    env = {}
    for line in ENV_PATH.read_text().splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip()
    return env


def plaid_url(env):
    host = {
        "sandbox": "https://sandbox.plaid.com",
        "production": "https://production.plaid.com",
    }[env.get("PLAID_ENV", "production")]
    return host


def main():
    if len(sys.argv) < 2:
        print('Usage: python3 link_setup.py "<Institution label>"')
        sys.exit(1)
    label = sys.argv[1]

    env = load_env()
    base = plaid_url(env)
    auth = {"client_id": env["PLAID_CLIENT_ID"], "secret": env["PLAID_SECRET"]}

    # 1. Create a Hosted Link session
    resp = requests.post(
        f"{base}/link/token/create",
        json={
            **auth,
            "client_name": "Davin Finance Tracker",
            "language": "en",
            "country_codes": ["US"],
            "user": {"client_user_id": "davin-finance-1"},
            "products": ["transactions"],
            "redirect_uri": "https://secure.plaid.com/oauth/",
            "transactions": {"days_requested": 730},
            "optional_products": ["liabilities", "investments"],
            "hosted_link": {"completion_redirect_uri": None, "is_mobile_app": False},
        },
        timeout=30,
    )
    data = resp.json()
    if "link_token" not in data:
        print("Failed to create link token. Raw response:")
        print(json.dumps(data, indent=2))
        sys.exit(1)

    link_token = data["link_token"]
    hosted_url = data.get("hosted_link_url")
    print("\n================ ACTION NEEDED ================")
    print(f"Open this URL in your browser on your PC and connect {label}:")
    print(f"\n  {hosted_url}\n")
    print("Waiting for you to finish (polling every 5s, Ctrl+C to abort)...")
    print("===============================================\n")

    # 2. Poll until the session completes
    public_token = None
    while public_token is None:
        time.sleep(5)
        poll = requests.post(
            f"{base}/link/token/get",
            json={**auth, "link_token": link_token},
            timeout=30,
        ).json()
        for session in poll.get("link_sessions", []):
            results = session.get("results") or {}
            adds = results.get("item_add_results") or []
            if adds:
                public_token = adds[0].get("public_token")
                break
        if poll.get("link_sessions") and not public_token:
            # session exists but not finished yet
            continue

    # 3. Exchange for a permanent access token
    exch = requests.post(
        f"{base}/item/public_token/exchange",
        json={**auth, "public_token": public_token},
        timeout=30,
    ).json()
    if "access_token" not in exch:
        print("Exchange failed. Raw response:")
        print(json.dumps(exch, indent=2))
        sys.exit(1)

    tokens = {}
    if TOKENS_PATH.exists():
        tokens = json.loads(TOKENS_PATH.read_text())
    tokens[label] = {
        "access_token": exch["access_token"],
        "item_id": exch.get("item_id"),
    }
    TOKENS_PATH.write_text(json.dumps(tokens, indent=2))
    os.chmod(TOKENS_PATH, 0o600)
    print(f"\nSaved access token for '{label}' to tokens.json.")
    print("Run the next institution, or when all are connected run:")
    print("  python3 fetch.py --discover")


if __name__ == "__main__":
    main()
