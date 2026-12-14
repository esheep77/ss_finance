# Finance Update Workflow (public version)

How the company accounts are updated, from the bank statements to the yearly report. This is the
public version: account numbers, sheet links, client and staff names, and real amounts are left
out. The full working notes are in `docs/WORKFLOW.md`, which is kept out of the repository.

## Overview

| # | Step | Tool | Input | Output |
|---|------|------|-------|--------|
| 1 | Update the AceMoney book | AceMoney (by hand) | Bank and credit card statements, the expense and invoice Google Sheets | `AceMoney/<book>.amj` |
| 2 | Export the book to XML | AceMoney (by hand) | The book | `SourceData/skysource_yyyymmdd.xml` |
| 3 | Build the report | `Scripts/finance_report.py` (Python + SQLite) | The XML export, `Config/` | `Output/Skysource Finance <year> - actual to <Mon> (export <date>).xlsx`, `Output/finance.sqlite` |
| 4 | Share the report | Excel / Google Sheets | The workbook | The yearly report |

`AceMoney/`, `SourceData/`, `Config/` and `Output/` are gitignored. They hold the real book,
statements, client names and reports.

## Step 1: Update AceMoney

**Back up the book first** (close AceMoney so the file is not mid-save):

```powershell
.\Scripts\Backup-AceMoney.ps1
```

It copies the book to `AceMoney/Backups/<name>_<yyyyMMdd_HHmmss>.amj` and checks the copy's hash.

### Inputs

Each update's statements go in `AceMoney/Updates/<yyyymmdd>/`:
- statements for every bank account (TWD, foreign currency, time deposits) and the credit card;
- a **real-time balance snapshot** from each bank, listing every account and time deposit in
  every currency at one moment. The snapshots are the reference for reconciling; the statements
  are for finding individual entries.

Ask for a full year of statements with each update: a difference that started in an earlier
period can only be found from that period's statement.

### Reconciling

- **Reconcile per bank and currency: main account plus all its time deposits.** How AceMoney
  splits that total between the main account and the time-deposit account does not matter.
- **Foreign-currency time deposits are booked as transfers** between the currency account and
  its time-deposit account. An automatic rollover at the same amount needs no entry.
- **Multi-currency accounts:** a currency with no movement in the period is missing from the
  statement, so take its balance from the snapshot.
- **Half-yearly savings interest** (June and December) is credited to every account, including
  cash and each foreign currency. It is small and easy to miss.
- **Credit card:** book each charge, with its foreign transaction fee, on the charge date in the
  account that pays the card. The charges between two auto-debits should add up to the debit.
- **Foreign remittances** come with a fee on the TWD account the same day. A fee without its
  foreign side points to a missing withdrawal.
- **Printouts can be incomplete.** If one period's closing balance doesn't match the next
  period's opening, book the difference as one `??` line that says how it was worked out, and ask
  for a reprint.
- **TWD → foreign exchanges:** enter the foreign amount the bank credited and overwrite the
  second amount AceMoney calculates.
- Some bank statements use ROC dates (1151028 = 2026-10-28).

### Staff expense claims (Google Sheet → cash account)

Staff expenses are collected in a Google Sheet. At payout, a tab with only the new entries is
exported as CSV, converted to Big5 and imported into the AceMoney cash account, so AceMoney keeps
each expense. The bank pays out one transfer per person, so the per-person totals must match the
payouts. Each batch is numbered `<yyyymmdd>-NNN`.

The export currently puts amounts in the Deposit column. Run it through
`Scripts/New-AceImportCsv.ps1 -FixStaffExport` before importing.

### Income descriptions (invoice Google Sheet → AceMoney)

Deposits are matched to the invoice sheet by **customer and amount** (one deposit can pay several
invoices, and the payer can differ from the client). The AceMoney description is then
`[<invoice no>] <client>：<description>`. `<client>` is one short reporting name per customer,
mapped from the sheet's client names (the mapping is in the private notes and
`Config/client_map.csv`). Regular monthly services use one fixed wording with the service month,
e.g. `IT服務 (yyyy-mm)`. Anything that can't be matched keeps `??` and is followed up.

### Procedure

1. Back up the book.
2. Export each bank account register (File > 匯出 → CSV) as `export_<account>_before.csv`: the
   "before" state, and the history for consistent wording.
3. For each statement line, copy the category and wording of the previous month's matching entry.
4. Build import CSVs with `Scripts/New-AceImportCsv.ps1` (Big5, layout
   `Num,Date,Payee,Category,S,Withdrawal,Deposit,Total,Comment`).
5. Import with File > 匯入: target account, date format Year/Month/Day, **Apply Import Rules
   unticked**. To replace a `??` estimate, import the real rows, check the total, then delete it.
6. Enter transfers by hand (the CSV import has no transfer column).
7. Reconcile every bank and currency against the snapshots, then write `CHECKLIST.md` in the
   update folder for the reviewer to tick off.

Chinese typed straight into AceMoney fields comes out as `??`. Paste it, or import it.

## Step 2: Export to XML

1. Open the account overview (帳戶總攬) from the 帳戶 toolbar icon. Exporting from an account
   register exports only that account.
2. File (檔案) > Export (匯出), type XML, save as `SourceData/skysource_yyyymmdd.xml`.

AceMoney's XML declares Windows-1252, but text typed in AceMoney is Big5. The script reads Big5
and falls back to Windows-1252 for AceMoney's built-in names.

## Step 3: Build the report

Set up the `ss-finance` conda environment once:

```
conda create -n ss-finance python=3.12
conda activate ss-finance
pip install -r requirements.txt
```

For each update:

```
conda activate ss-finance
python Scripts/finance_report.py            # newest SourceData/skysource_*.xml
python Scripts/finance_report.py 20261214   # or a given export date
```

It writes, in `Output/`:
- `finance.sqlite`: table `trn`, one row per transaction (a transfer is two rows), and
  `expense_category` from `Database/ExpenseCategory.csv`.
- `Skysource Finance <year> - actual to <Mon> (export <yyyy-mm-dd>).xlsx`: the new layout. `<year>` and
  `<Mon>` are the last complete month (the export's own month is partial).
- The same name plus ` - old layout`: the old layout (Cash Forecast, Goal Actual, Monthly Balances, Income by
  Client Detail, Notes), kept while users change over.

### New layout

The two pages for readers hold score cards, charts and short tables. Their numbers come from two
data tabs, so the pages stay tidy and every number can be checked.

| Tab | What it shows |
|---|---|
| **Goal `<year>`** | Score cards (goal for the year, cash now vs target, projected year end, client revenue vs the revenue goal); cash position vs the target path; client revenue by month (forecast lighter) with % of the revenue goal; client share of the year (top `pie_clients`, the rest as Others); expected non-regular income from the Pipeline |
| **Cash Forecast `<MonYY>-<MonYY>`** | Month by month: foreign balances, TWD income, 12 expense groups and the balance, actual to the export month, then `forecast_months` forecast rows from `Config/forecast.csv`. Check column X must be 0 |
| **Client Income `<y-2>-<y>`** | Last 3 years: score cards, top 10 clients by year, client-share pies for 3 years and all time, top 10 table |
| **Pipeline** | The PM's expected non-regular income and what the report did with each item |
| **Goal `<year>` Data** | The numbers behind Goal: one row per month (client revenue, other income & FX, spending, net change, cash position, target, % of the revenue goal), key numbers, client groups |
| **Client Income Data** | The numbers behind Client Income, and every client for every year |
| **Monthly Balances** | Monthly TWD income, expense, running total and month-end balance per account; check column must be 0 |
| **Income by Client Detail** | One row per client per month (service and sales income), per currency and in TWD |
| **Notes** | Things to fix: income without a client name, expense categories missing from `ExpenseCategory.csv`, overdue Pipeline items |

Definitions:
- **Cash position** = TWD running total + foreign balances in TWD (= Forecast column B).
- **Target path** = start (cash at December last year) + increase goal × month / 12.
- **Spending** = TWD spending less currency exchanges, plus spending paid from foreign accounts.
- **Other income & FX** = change in cash − client revenue + spending: interest, small items and
  exchange gains or losses.
- **Revenue goal** = increase goal + spending − other income & FX.

### Pipeline (`Pipeline.xlsx`)

The PM keeps one row per expected non-regular income item: Client, Item, Amount (TWD), Expected
month, Originally expected, Invoice / Quote ID, Status (Expected / Received / Dropped), Note.
- An item is **received** when its invoice number (or quote ID) appears in an AceMoney income
  description, or its Status is Received.
- An item whose month has passed is **overdue**: it is counted in the current month and listed in
  Notes until it is paid, moved or dropped.
- **Moving an item:** change Expected month and keep the first month in Originally expected; the
  report shows "moved from …".
- **At each update** add every invoice that is issued but unpaid, with the current month as
  Expected month and the invoice number as ID. Regular monthly income is in `Config/goal.csv`
  instead.
- **The current (export) month** = client income received so far this month + open Pipeline
  items + regular income not yet received.

The script creates an empty `Pipeline.xlsx` with a "How to use" sheet if it is missing. Keep it in
a shared folder the PM can edit and set `pipeline_path` to it.

### Exchange rates

`Config/exchange_rates.csv` has two rates per currency (USD, AUD, JPY) per year, from the US
Federal Reserve H.10 daily rates on FRED (TWD per USD; AUD and JPY crossed through USD on the
same day). Following IAS 21:
- `average` (mean of the year's daily rates) converts that year's foreign income and spending;
- `closing` (the year's last rate) values foreign balances at that year's month ends.

The current year and the forecast use the planning rates in `settings.csv`. Each tab that
converts foreign money says which rates it used in its heading. **Each January** add last year's
rates (this downloads only public FRED data):

```
python Scripts/update_rates.py
```

### Config files (gitignored)

| File | Contents |
|---|---|
| `client_map.csv` | `alias,client,type`: description name → reporting name; `type` = `trade` for goods clients; `re:<pattern>` lines for old descriptions without a client name |
| `forecast.csv` | `column,formula`: each Forecast column for the forecast rows, a number or a formula with `{r}` (this row) and `{a1}`/`{a2}` (24-month average range). Quote formulas that contain a comma |
| `goal.csv` | `increase`, `title`, and `client:<name>,<amount>` lines for regular monthly income |
| `exchange_rates.csv` | `currency,year,average,closing` (see above) |
| `settings.csv` | `usd_rate`, `aud_rate`, `jpy_rate` (planning rates), `forecast_months`, `pie_clients`, `pipeline_path` |

`Database/ExpenseCategory.csv` maps each AceMoney category to one of the 12 expense groups. It is
Big5, tab-separated, with CRLF line ends. Add every new AceMoney category there, or the Forecast
check (X) will be off.

### Old route

`Scripts/Setup.ps1` → SQL Server → `Analysis/finance.sql` is the previous process, kept for
reference.

## Data handling

This repository is **public**.
- Never commit `AceMoney/`, `SourceData/`, `Config/`, `Output/` or `docs/WORKFLOW.md`.
- Never commit passwords, account numbers, sheet links, client names or real amounts.
- Keep examples in code and docs generic (e.g. `ClientA`, `AB12345678`).
