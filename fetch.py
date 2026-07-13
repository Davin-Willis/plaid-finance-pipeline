#!/usr/bin/env python3
"""
fetch.py — monthly pull: Plaid -> Finance_Tracker.xlsx

Modes:
    python3 fetch.py --discover   List every connected account with its
                                  account_id so you can fill account_map.json.
    python3 fetch.py              The real monthly run (what cron calls).

Folder layout (all in the same directory as this script):
    .env               PLAID_CLIENT_ID / PLAID_SECRET / PLAID_ENV
                       + optional DISCORD_WEBHOOK for run notifications
    tokens.json        written by link_setup.py, one entry per institution
    account_map.json   account_id -> role  (see --discover output)
    state.json         sync cursors + seen transaction ids (auto-managed)
    Finance_Tracker.xlsx

Roles used in account_map.json:
    "balance:ROTH IRA"              -> Accounts col B
    "balance:Individual Brokerage"  -> Accounts col C
    "balance:HYSA"                  -> Accounts col D
    "balance:401K"                  -> Accounts col E
    "debt:Student Loan"         -> Accounts col H + Debt Details row
    "source:Checking Bank"      -> transactions logged with this Source
    "source:Card A"
    "source:Card B"
    "source:CashApp"
    "source:Card C"
    "ignore"                        -> account is skipped entirely
"""
import json
import sys
import datetime as dt
from pathlib import Path

import requests
from openpyxl import load_workbook

BASE_DIR = Path(__file__).resolve().parent
WORKBOOK = BASE_DIR / "Finance_Tracker.xlsx"
LOG = BASE_DIR / "fetch.log"

BALANCE_COLS = {
    "ROTH IRA": 2, "Individual Brokerage": 3, "HYSA": 4, "401K": 5,
}
STUDENT_LOAN_COL = 8          # Accounts col H
LEASE_COL = 7        # Accounts col G  (formula link to Debt Details)
ACCOUNTS_FIRST_DATA_ROW = 3
TXN_SHEET_FIRST_DATA_ROW = 3


def log(msg):
    stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"{stamp} {msg}"
    print(line)
    with LOG.open("a") as f:
        f.write(line + "\n")


def notify(env, title, lines, color=0x2ECC71):
    """Post a run summary to Discord if DISCORD_WEBHOOK is configured."""
    hook = env.get("DISCORD_WEBHOOK")
    if not hook:
        return
    try:
        requests.post(hook, json={
            "embeds": [{
                "title": title,
                "description": "\n".join(lines)[:3900],
                "color": color,
            }]
        }, timeout=15)
    except Exception as e:
        log(f"Discord notify failed: {e}")


def load_json(path, default):
    p = BASE_DIR / path
    return json.loads(p.read_text()) if p.exists() else default


def save_json(path, obj):
    (BASE_DIR / path).write_text(json.dumps(obj, indent=2))


def load_env():
    env = {}
    for line in (BASE_DIR / ".env").read_text().splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip()
    return env


def plaid_base(env):
    return {
        "sandbox": "https://sandbox.plaid.com",
        "production": "https://production.plaid.com",
    }[env.get("PLAID_ENV", "production")]


def plaid_post(env, endpoint, payload):
    auth = {"client_id": env["PLAID_CLIENT_ID"], "secret": env["PLAID_SECRET"]}
    r = requests.post(f"{plaid_base(env)}{endpoint}", json={**auth, **payload}, timeout=60)
    data = r.json()
    if "error_code" in data and data.get("error_code"):
        raise RuntimeError(f"Plaid {endpoint} error: {data.get('error_code')} {data.get('error_message')}")
    return data


# ---------------------------------------------------------------- discover
def discover(env, tokens):
    print("\nConnected accounts (fill account_map.json using these ids):\n")
    template = {}
    for label, tok in tokens.items():
        try:
            data = plaid_post(env, "/accounts/balance/get", {"access_token": tok["access_token"]})
        except RuntimeError as e:
            print(f"  [{label}] FAILED: {e}")
            continue
        print(f"  [{label}]")
        for acct in data.get("accounts", []):
            bal = acct["balances"].get("current")
            print(f"    id={acct['account_id']}")
            print(f"       name={acct.get('name')}  type={acct.get('type')}/{acct.get('subtype')}  balance={bal}")
            template[acct["account_id"]] = f"TODO ({label}: {acct.get('name')})"
    tmpl_path = BASE_DIR / "account_map.template.json"
    tmpl_path.write_text(json.dumps(template, indent=2))
    print(f"\nTemplate written to {tmpl_path.name} — replace each TODO with a role")
    print('(e.g. "balance:ROTH IRA", "source:Card C", "debt:Student Loan", "ignore")')
    print("then rename the file to account_map.json.\n")


# ---------------------------------------------------------------- categorize
def load_category_rules(wb):
    ws = wb["Category Rules"]
    keyword_rules, provider_map, mode = [], {}, None
    for row in ws.iter_rows(min_row=1, max_col=2, values_only=True):
        a = (str(row[0]).strip() if row[0] is not None else "")
        b = (str(row[1]).strip() if row[1] is not None else "")
        if a.startswith("1)"):
            mode = "kw"; continue
        if a.startswith("2)"):
            mode = "prov"; continue
        if not a or a.startswith("If description") or a.startswith("Provider category") or not b:
            continue
        if mode == "kw":
            keyword_rules.append((a.upper(), b))
        elif mode == "prov":
            provider_map[a.upper()] = b
    return keyword_rules, provider_map


def categorize(name, provider_category, keyword_rules, provider_map):
    up = (name or "").upper()
    for kw, cat in keyword_rules:
        if kw in up:
            return cat
    if provider_category:
        pc = provider_category.upper()
        if pc in provider_map:
            return provider_map[pc]
    return "Other"


# ---------------------------------------------------------------- workbook
def month_row(ws, month_str):
    """Find the Accounts row for this month, or the first empty row."""
    empty = None
    for r in range(ACCOUNTS_FIRST_DATA_ROW, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v is not None and str(v).strip() == month_str:
            return r
        if (v is None or str(v).strip() == "") and empty is None:
            empty = r
    if empty is None:
        empty = ws.max_row + 1
    ws.cell(row=empty, column=1).value = month_str
    return empty


def next_txn_row(ws):
    r = TXN_SHEET_FIRST_DATA_ROW
    while ws.cell(row=r, column=1).value not in (None, ""):
        r += 1
    return r


# ---------------------------------------------------------------- charts
def update_charts(wb):
    """Rebuild Dashboard charts each run (openpyxl drops charts on resave,
    so they are regenerated with ranges matching the actual data)."""
    from openpyxl.chart import LineChart, BarChart, Reference

    dash, acc, ms = wb["Dashboard"], wb["Accounts"], wb["Monthly Summary"]
    dash._charts = []

    import re as _re
    last = ACCOUNTS_FIRST_DATA_ROW
    for r in range(ACCOUNTS_FIRST_DATA_ROW, acc.max_row + 1):
        v = acc.cell(row=r, column=1).value
        if v and _re.match(r"^\\d{4}-\\d{2}$", str(v).strip()):
            last = r
        elif v not in (None, ""):
            break  # stop at notes/non-month rows

    lc = LineChart()
    lc.title, lc.height, lc.width, lc.style = "Net Worth Trend", 8, 16, 12
    lc.add_data(Reference(acc, min_col=10, min_row=2, max_row=last),
                titles_from_data=True)
    lc.set_categories(Reference(acc, min_col=1, min_row=3, max_row=last))
    lc.y_axis.title, lc.legend = "Net Worth ($)", None
    if lc.series:
        lc.series[0].marker.symbol = "circle"
        lc.series[0].marker.size = 7
    dash.add_chart(lc, "H2")

    mrow = min(16, 4 + dt.date.today().month)
    bc = BarChart()
    bc.title, bc.height, bc.width, bc.style = "Monthly Spending", 8, 16, 10
    bc.add_data(Reference(ms, min_col=7, min_row=4, max_row=mrow),
                titles_from_data=True)
    bc.set_categories(Reference(ms, min_col=1, min_row=5, max_row=mrow))
    bc.y_axis.title, bc.legend = "Spent ($)", None
    dash.add_chart(bc, "H18")

    cb = BarChart()
    cb.type = "bar"
    cb.title, cb.height, cb.width, cb.style = "Spending by Category (All-Time)", 10, 16, 11
    cb.add_data(Reference(ms, min_col=2, min_row=38, max_row=52),
                titles_from_data=True)
    cb.set_categories(Reference(ms, min_col=1, min_row=39, max_row=52))
    cb.legend = None
    dash.add_chart(cb, "H34")


# ---------------------------------------------------------------- main run
def run(env, tokens):
    acct_map = load_json("account_map.json", None)
    if acct_map is None:
        log("account_map.json missing — run 'python3 fetch.py --discover' first.")
        sys.exit(1)
    state = load_json("state.json", {"cursors": {}, "seen_txn_ids": []})
    seen = set(state["seen_txn_ids"])

    wb = load_workbook(WORKBOOK)
    accounts_ws = wb["Accounts"]
    txn_ws = wb["Transactions"]
    debt_ws = wb["Debt Details"]
    keyword_rules, provider_map = load_category_rules(wb)

    today = dt.date.today()
    month_str = today.strftime("%Y-%m")
    row = month_row(accounts_ws, month_str)

    balances_written, txns_written, errors = 0, 0, 0
    failures = []

    for label, tok in tokens.items():
        access = tok["access_token"]

        # ---- balances -------------------------------------------------
        try:
            bal_data = plaid_post(env, "/accounts/balance/get", {"access_token": access})
        except RuntimeError as e:
            log(f"[{label}] balance fetch FAILED: {e}")
            failures.append(f"{label}: {e}")
            errors += 1
            continue

        src_accounts = {}   # account_id -> Source name, for the txn pass
        for acct in bal_data.get("accounts", []):
            role = acct_map.get(acct["account_id"], "ignore")
            current = acct["balances"].get("current")
            if role.startswith("balance:") and current is not None:
                col = BALANCE_COLS.get(role.split(":", 1)[1])
                if col:
                    accounts_ws.cell(row=row, column=col).value = round(float(current), 2)
                    balances_written += 1
            elif role.startswith("debt:") and current is not None:
                accounts_ws.cell(row=row, column=STUDENT_LOAN_COL).value = round(float(current), 2)
                # mirror into Debt Details student loan row (row 4: J=balance)
                debt_ws.cell(row=4, column=10).value = round(float(current), 2)
                balances_written += 1
            elif role.startswith("source:"):
                sname = role.split(":", 1)[1]
                src_accounts[acct["account_id"]] = sname
                # if this source is a credit card, record its balance on the Credit Cards tab
                if acct.get("type") == "credit" and "Credit Cards" in wb.sheetnames:
                    ccws = wb["Credit Cards"]
                    for cr in range(4, 7):
                        cell = ccws.cell(row=cr, column=1).value
                        if cell and (cell in sname or sname in cell or
                                     (cell.split()[0].lower() in sname.lower())):
                            ccws.cell(row=cr, column=2).value = round(float(current or 0), 2)
                            ccws.cell(row=cr, column=3).value = dt.date.today().isoformat()
                            break

        # ---- transactions (only items that have source accounts) ------
        if not src_accounts:
            continue
        cursor = state["cursors"].get(label)
        try:
            while True:
                payload = {"access_token": access}
                if cursor:
                    payload["cursor"] = cursor
                sync = plaid_post(env, "/transactions/sync", payload)
                for t in sync.get("added", []):
                    if t.get("pending"):
                        continue
                    tid = t["transaction_id"]
                    if tid in seen:
                        continue
                    src = src_accounts.get(t.get("account_id"))
                    if src is None:
                        continue
                    amount = t.get("amount", 0)
                    if amount is None or amount == 0:
                        continue
                    name = t.get("merchant_name") or t.get("name") or ""
                    pf = t.get("personal_finance_category") or {}
                    prov_cat = pf.get("primary") or ""
                    if amount < 0:
                        # inflow: keyword rules still apply (payroll -> Income),
                        # else default to Income if it looks like earnings, otherwise Transfer
                        cat = categorize(name, prov_cat, keyword_rules, provider_map)
                        U = name.upper()
                        if cat in (None, "", "Other"):
                            if any(k in U for k in ("PAYROLL", "EARLY PAY", "DIRECT DEP", "UNITED PARCEL", "UPS")):
                                cat = "Income"
                            else:
                                cat = "Transfer"  # refunds, incoming transfers -> not income, not spending
                        amount = abs(amount)  # store positive
                    else:
                        cat = categorize(name, prov_cat, keyword_rules, provider_map)
                    r = next_txn_row(txn_ws)
                    txn_ws.cell(row=r, column=1).value = t.get("date")
                    txn_ws.cell(row=r, column=2).value = f'=IF(A{r}="","",TEXT(A{r},"YYYY-MM"))'
                    txn_ws.cell(row=r, column=3).value = src
                    txn_ws.cell(row=r, column=4).value = cat
                    txn_ws.cell(row=r, column=5).value = name[:60]
                    txn_ws.cell(row=r, column=6).value = round(float(amount), 2)
                    seen.add(tid)
                    txns_written += 1
                cursor = sync.get("next_cursor", cursor)
                if not sync.get("has_more"):
                    break
            state["cursors"][label] = cursor
        except RuntimeError as e:
            log(f"[{label}] transactions sync FAILED: {e}")
            failures.append(f"{label} (transactions): {e}")
            errors += 1

        # ---- liabilities (student loan APR / due date, best effort) -------------
        try:
            if any(v.startswith("debt:") for k, v in acct_map.items()
                   if k in [a["account_id"] for a in bal_data.get("accounts", [])]):
                liab = plaid_post(env, "/liabilities/get", {"access_token": access})
                for sl in (liab.get("liabilities") or {}).get("student", []) or []:
                    apr = sl.get("interest_rate_percentage")
                    due = sl.get("next_payment_due_date")
                    if apr is not None:
                        debt_ws.cell(row=4, column=5).value = float(apr) / 100.0
                    if due:
                        debt_ws.cell(row=4, column=11).value = due
        except RuntimeError:
            pass  # liabilities not supported on this item — fine

    # lease column always links to the self-calculating Debt Details row
    accounts_ws.cell(row=row, column=LEASE_COL).value = "='Debt Details'!$J$3"

    state["seen_txn_ids"] = sorted(seen)
    save_json("state.json", state)
    update_charts(wb)
    # force spreadsheet apps to recalculate all formulas on open, so cached
    # values are never stale (openpyxl does not compute formulas itself)
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass
    wb.save(WORKBOOK)
    log(f"Run complete: {balances_written} balances, {txns_written} transactions, "
        f"{errors} errors, month row {month_str}.")

    if failures:
        notify(env, "Finance Tracker — run had FAILURES",
               [f"Month row: {month_str}",
                f"Balances written: {balances_written} | Transactions: {txns_written}",
                "", "**Failed connections (re-auth may be needed):**",
                *[f"- {f}" for f in failures],
                "", "Fix: `python3 link_setup.py \"<label>\"` for the failing bank."],
               color=0xE74C3C)
    else:
        notify(env, "Finance Tracker — run clean",
               [f"Month row: {month_str}",
                f"Balances written: {balances_written}",
                f"New transactions logged: {txns_written}",
                "All connections healthy."])


def main():
    env = load_env()
    tokens = load_json("tokens.json", {})
    if not tokens:
        print("tokens.json is empty — connect institutions with link_setup.py first.")
        sys.exit(1)
    if "--discover" in sys.argv:
        discover(env, tokens)
    else:
        run(env, tokens)


if __name__ == "__main__":
    main()
