# Plaid Finance Pipeline

A self-hosted personal finance tracker: Plaid pulls balances and transactions
from my real bank and card accounts on a cron schedule, a Python pipeline
categorizes everything with an editable rules engine, and the result is a
single Excel workbook with a dashboard, net-worth history, spending
breakdowns, subscriptions, and self-calculating debt rows. No Mint, no
subscription apps, no giving a startup my transaction history.

Runs unattended on the same EC2 instance as my
[trading fleet](https://github.com/Davin-Willis/trading-fleet-infrastructure):
cron fires it weekly and on the 1st of each month, Discord tells me it ran.

## How it works

```
Plaid API ──> fetch.py (cron) ──> Finance_Tracker.xlsx ──> Discord digest
                 │
                 ├── /transactions/sync with cursor + seen-id dedup
                 ├── category rules engine (editable in the workbook itself)
                 ├── balance capture -> monthly net-worth row
                 └── chart rebuild + fullCalcOnLoad (openpyxl quirk, see docs)
```

- **`link_setup.py`** — one-time per institution: launches Plaid Link,
  exchanges the public token, stores the access token in `tokens.json`.
- **`fetch.py`** — the pipeline: syncs new transactions (cursor-based, with
  a seen-ID set so re-syncs never double-log), applies category rules that
  live in a worksheet (so recategorizing doesn't require code changes),
  writes live card balances, appends the monthly assets/debts/net-worth row,
  and rebuilds charts.
- **`account_map.json`** — maps each Plaid account to a role: transaction
  source, balance column, or debt row. One flat file controls all routing.

## The data-integrity lessons (the actual hard part)

The engineering was never the API calls. It was making the numbers *true*.
Full writeups in [`docs/lessons-learned.md`](docs/lessons-learned.md):

1. **Credit card payments double-count spending** if you log both the
   purchase and the payment. Overstated my spending ~40% until fixed.
2. **Every inflow needs an explicit category home** (income, refunds,
   financial aid, transfers) or it silently corrupts either income or
   spending totals. "Unclassified" is not neutral.
3. **openpyxl strips chart caches on every save** — the workbook looks
   blank in viewers until recalculated. The fix is rebuilding charts each
   run and setting `fullCalcOnLoad`.
4. **Provider categories lie.** Plaid tagged paychecks as "Income/Refund"
   and mangled scholarship transfers into generic bank strings. The rules
   engine exists because upstream labels can't be trusted.

## Privacy note

This repo contains the pipeline, not my finances. The workbook, tokens,
account map, and env are all gitignored; institution names in examples are
genericized. If you fork this, yours stay local too.

## Setup

```bash
pip install requests python-dotenv openpyxl
cp .env.example .env            # your Plaid keys
python3 link_setup.py "Your Bank"   # once per institution
# label accounts in account_map.json (see account_map.example.json)
python3 fetch.py                # first sync
crontab -e                      # 0 10 * * 0  and  0 10 1 * *
```

## Stack

Python · Plaid API · openpyxl · cron · Discord webhooks · AWS EC2

---

*Built with AI-assisted development. Architecture, debugging, and every
data-integrity decision are my own.*
