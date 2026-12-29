# Finance Agent

A personal finance pipeline for Hong Kong accounts. It turns one structured data file into a formula-driven Excel workbook with a scoreboard dashboard, budget tracking, net worth and statement reconciliation.

> All data in this repo is made up. My real financial data is never committed.

![Dashboard built from sample data](docs/dashboard.png)

## Why I built it

I was typing every expense into Notion by hand. Payments were spread across a credit card, a bank account, PayMe and a brokerage, and no single place showed whether I was on budget or how much I could invest.

## How it works

```
Statements (PDF, CSV, screenshots)
        |   read and categorised by an AI assistant (Claude), following written rules
        v
finance_data.json          single source of truth
        |   build_finance.py
        v
Finance.xlsx               13 linked tabs, live formulas
        |   sync_user_edits.py
        v
manual edits in Excel are copied back into the JSON before the next rebuild
```

This repo contains the build and sync steps. Reading the statements is done by the assistant and is not code in this repo.

## Design decisions

- **JSON is the source of truth, Excel is the output.** The workbook can be rebuilt from scratch at any time.
- **Edits in Excel are not lost.** Targets, categories, tab order and new PayMe rows are synced back before each rebuild.
- **Every statement must reconcile.** The Reconciliation tab compares ledger totals with statement totals, and any difference other than zero means a line was missed.
- **Transfers are not spending.** Card repayments, wallet top-ups and broker deposits are excluded, so nothing is counted twice.
- **Shared bills show my share only.** When friends pay me back, the repayment nets off against the original category.

## Try it with sample data

Needs Python 3 and Excel.

```
pip install -r requirements.txt
python sample/make_sample_data.py
python _pipeline/build_finance.py sample/finance_data.json Finance-sample.xlsx
```

Open `Finance-sample.xlsx` in Excel. Change the month in the yellow box on the Dashboard to see it update.

## Files

| File | Purpose |
|---|---|
| `_pipeline/build_finance.py` | Builds the whole workbook from the JSON |
| `_pipeline/sync_user_edits.py` | Copies manual Excel edits back into the JSON |
| `sample/make_sample_data.py` | Generates the made-up sample data |

## Limits

- Categories and layout are built around my own accounts: BOC card, HSBC, PayMe, IBKR and MPF.
- This is a personal project, not financial advice.
