# Lessons Learned

## 1. The double-counting bug
Logging card transactions AND the checking-account payments to those cards
counts every dollar twice. Worse, the card-side payment credits ("MOBILE
PAYMENT - THANK YOU") landed as negative spending. Fix: payments get their
own `CC Payment` category, excluded from every spending formula. My "true
spending" dropped ~40% the day this was fixed — the earlier number was
simply wrong.

## 2. Unclassified inflows corrupt everything
A transaction feed mixes income, refunds, transfers between your own
accounts, financial aid, and card payments. Any inflow without an explicit
category defaults into *some* bucket, and that bucket's total is now a lie.
Rule: every inflow class gets a named category, and aggregations exclude
non-spending categories by name. Income, Financial Aid, Transfer, and CC
Payment all exist because a real number was wrong until they did.

## 3. Provider categories cannot be trusted
Plaid labeled paychecks "Income/Refund" (hiding them from my income totals)
and rendered scholarship disbursements as generic "ONLINE TRANSFER FROM CK"
strings. The workbook has a rules sheet — description/amount patterns to
categories — so reclassification is data entry, not a code change. Trust
the rules you wrote, not the labels you received.

## 4. openpyxl strips chart caches on every load-save
Any script that opens and saves the workbook wipes cached formula values
and charts. In apps that don't auto-recalculate, the file looks empty —
which looks exactly like data loss. Fix: `wb.calculation.fullCalcOnLoad =
True` on every save, and rebuild charts programmatically each run with
ranges bounded to real data rows (an unbounded range once pulled a note
cell into a chart axis).

## 5. Cursor + dedup, or re-syncs duplicate history
Plaid's /transactions/sync is cursor-based. Lose the cursor (or reset it
during debugging) and the next sync replays history — I duplicated 570
rows once. The pipeline keeps both the cursor AND a seen-transaction-ID
set, so replays are harmless.

## 6. OAuth institutions fail silently without product config
Some banks' OAuth flows error out unless the Plaid dashboard has Data
Transparency Messaging configured, and some institutions require manual
enablement review. Neither failure mode says so plainly. If Link errors
on an OAuth bank, check the dashboard config first, not your code.
