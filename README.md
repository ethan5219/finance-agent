# Money HQ (finance-agent)

[![Python](https://img.shields.io/badge/python-3.10%2B-blue)](#try-it-in-two-minutes)

A local web app for Hong Kong accounts. Drop in your bank, card, broker and wallet statements, and it works out what each file is, checks it to the cent, sorts the spending and rebuilds an Excel dashboard.

> Every name and number in this repo is invented. My real financial data is never committed.

![The upload site running on invented data](docs/site.png)

## Why I built it

My spending was spread across two credit cards, a bank account, PayMe and a brokerage. I was typing it all into Notion by hand, and no single place told me whether I was on budget. Hong Kong bank APIs are open to approved companies, not to individuals, so I built around the files I can already download.

## What it does

| Source | How it is read | How it is checked |
|---|---|---|
| BOC and Hang Seng credit cards | PDF, by code | Every line must add up to the printed totals |
| HSBC One | PDF, by code | Every printed running balance must match |
| Interactive Brokers | Flex Web Service or CSV, by code | NAV movements and each holding must tie |
| PayMe | Screenshots, by a vision model | Saved rows must equal the balance on screen |

- **Nothing is saved if the numbers do not tie.** A missed or misread line is refused with a reason.
- **Rules first, AI second.** Saved rules sort known merchants. An AI guesses only what is left, the guess is highlighted, and it becomes a rule only after I confirm it.
- **Safe to undo.** Each save works on a copy, takes a backup, then swaps the files. A crash or a locked workbook leaves everything as it was.
- **Edits made in Excel are kept.** They are read back before every rebuild.
- **Transfers are not spending.** Card repayments, top-ups and broker deposits are excluded, and friends' repayments net off the original category.

## Try it in two minutes

Needs Python 3.10 or later. No accounts or keys.

```
git clone https://github.com/ethan5219/finance-agent.git
cd finance-agent
pip install -r requirements.txt
python demo.py
```

Then drop `sample/demo_ibkr_2026-11.xml` on the page. The site checks it, files it, adds November to the workbook, and lets you undo it.

Run the tests with `python -m unittest discover tests`.

## How it works

```
PDF, CSV, XML, screenshots
      |  readers.py, ibkr.py, ai.py     read, then prove the totals
      v
rules.py                                sort, and flag anything uncertain
      |  store.py                       sync Excel edits, back up, rebuild, swap
      v
finance_data.json  -->  Finance.xlsx    13 linked tabs with live formulas
```

![The Excel dashboard built from invented data](docs/dashboard.png)

| File | Purpose |
|---|---|
| `webapp/readers.py` | Statement readers and their reconciliation checks |
| `webapp/payme.py` | Joins overlapping screenshots and checks the wallet balance |
| `webapp/rules.py` | Categories, transfers and what needs a human answer |
| `webapp/ai.py` | DeepSeek or Claude: reads screenshots, guesses unknown merchants |
| `webapp/ibkr.py` | Fetches monthly reports from IBKR |
| `webapp/store.py` | Safe saving, backups, undo and the page's numbers |
| `_pipeline/build_finance.py` | Builds the whole workbook from the JSON |
| `_pipeline/sync_user_edits.py` | Copies edits made in Excel back into the JSON |

## Privacy and security

- The site listens on `127.0.0.1` only, and rejects requests from other websites.
- PDFs and broker reports are read on the laptop. Only PayMe screenshots, and the date, text and amount of unknown lines, go to the AI provider.
- `.gitignore` ignores everything except files listed by name, so statements, the workbook and keys cannot be added by accident.

## Limits

- The readers fit the layouts of my own statements. A bank redesign will need an update, and the checks are there to catch it.
- PayMe has no statement, so it depends on complete, overlapping screenshots.
- It is a personal project, not financial advice, and has no link to any bank or broker named here.

Built with Python, Flask, pdfplumber and openpyxl, with an AI assistant (Claude) as my pair programmer.
