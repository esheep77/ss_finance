"""Build the finance report from an AceMoney XML export.

Replaces Setup.ps1 + SQL Server + finance.sql:
  1. read SourceData/skysource_yyyymmdd.xml (newest by default)
  2. write Output/finance.sqlite (table `trn`, same rows the old AccountTransaction held)
  3. write Output/Skysource Finance <year> - actual to <Mon> (export <yyyy-mm-dd>).xlsx (and an old-layout copy)

Usage:
  python Scripts/finance_report.py                 # newest export
  python Scripts/finance_report.py 20260520        # a given export date
"""
from __future__ import annotations

import csv
import re
import sqlite3
import sys
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SOURCE = ROOT / "SourceData"
OUTPUT = ROOT / "Output"
DATABASE = ROOT / "Database"

# Accounts in a foreign currency (amounts are not TWD).
FOREIGN = ["匯豐澳幣", "富邦美金", "國泰美金", "富邦澳幣", "富邦日幣", "美金定存", "澳幣定存"]
# TWD current accounts that receive converted foreign money (finance.sql query 1).
TWD_CURRENT = ["匯豐活存", "富邦活存", "國泰活存"]
# Balance Sheet account columns, in sheet order (finance.sql query 2).
BALANCE_ACCOUNTS = ["現金", "Tim借款", "富邦活存", "國泰活存", "富邦美金", "國泰美金", "美金定存",
                    "富邦澳幣", "澳幣定存", "富邦日幣", "富邦定存", "匯豐活存", "匯豐定存", "匯豐澳幣"]
# Accounts whose expenses are categorised (finance.sql query 3).
EXPENSE_ACCOUNTS = ["現金", "富邦活存", "國泰活存", "匯豐活存"]
EXPENSE_COLUMNS = ["Salary", "Emp Insurance", "Maintenance", "Tools", "Food", "Transport",
                   "Emp Benefit", "Financial Service", "Recoverable Cost", "Prayer Walk", "Others", "Tax"]


# ---------------------------------------------------------------- load

def find_export(stamp: str | None) -> Path:
    if stamp:
        path = SOURCE / f"skysource_{stamp}.xml"
        if not path.exists():
            sys.exit(f"Not found: {path}")
        return path
    files = sorted(SOURCE.glob("skysource_????????.xml"))
    if not files:
        sys.exit(f"No skysource_yyyymmdd.xml in {SOURCE}")
    return files[-1]


def _cp1252_fallback(err: UnicodeDecodeError):
    # AceMoney's built-in bank list (e.g. "Société Générale") is Windows-1252; everything the
    # user typed is Big5. A byte that is not valid Big5 is read as Windows-1252 instead.
    bad = err.object[err.start:err.start + 1]
    return bad.decode("cp1252", errors="replace"), err.start + 1


import codecs  # noqa: E402

codecs.register_error("cp1252_fallback", _cp1252_fallback)


def read_export(path: Path) -> ET.Element:
    """AceMoney writes Big5 (cp950) bytes but declares encoding="Windows-1252"."""
    raw = path.read_bytes()
    text = raw.decode("cp950", errors="cp1252_fallback")
    text = re.sub(r'^<\?xml[^>]*\?>', '<?xml version="1.0"?>', text, count=1)
    return ET.fromstring(text)


def load_transactions(root: ET.Element) -> list[dict]:
    accounts = {a.find("AccountID").get("ID"): a.get("Name")
                for a in root.iter("Account") if a.find("AccountID") is not None}
    categories = {c.find("CategoryID").get("ID"): c.get("Name")
                  for c in root.find("CategoryCollection").iter("Category")
                  if c.find("CategoryID") is not None}
    rows = []
    for t in root.find("TransactionCollection").iter("Transaction"):
        kind = int(t.find("TransactionType").get("Type"))
        acc_ids = [a.get("ID") for a in t.findall("AccountID")]
        cat = t.find("CategoryID")
        base = {
            "trn_id": t.find("TransactionID").get("ID"),
            "date": t.get("Date"),
            "category": categories.get(cat.get("ID")) if cat is not None else None,
            "description": t.get("Comment") or "",
        }
        amount = float(t.get("Amount"))
        if kind == 1:      # income
            rows.append(base | {"account": accounts[acc_ids[0]], "other": None,
                                "expense": 0.0, "income": amount})
        elif kind == 2:    # expense (Amount is negative)
            rows.append(base | {"account": accounts[acc_ids[0]], "other": None,
                                "expense": -amount, "income": 0.0})
        elif kind == 3:    # transfer: one row out of the source, one row into the target
            src, dst = accounts[acc_ids[0]], accounts[acc_ids[1]]
            rows.append(base | {"account": src, "other": dst, "expense": amount, "income": 0.0})
            rows.append(base | {"account": dst, "other": src, "expense": 0.0,
                                "income": float(t.get("TransferAmount"))})
        else:
            raise ValueError(f"Unknown transaction type {kind} (ID {base['trn_id']})")
    return rows


def write_sqlite(rows: list[dict], snapshot: str) -> Path:
    OUTPUT.mkdir(exist_ok=True)
    db = OUTPUT / "finance.sqlite"
    con = sqlite3.connect(db)
    con.executescript("""
        drop table if exists trn;
        create table trn (snapshot text, trn_id text, date text, account text, other text,
                          category text, expense real, income real, description text);
        drop table if exists expense_category;
        create table expense_category (category text, expense_group text);
    """)
    con.executemany(
        "insert into trn values (?,?,?,?,?,?,?,?,?)",
        [(snapshot, r["trn_id"], r["date"], r["account"], r["other"], r["category"],
          r["expense"], r["income"], r["description"]) for r in rows])
    con.executemany("insert into expense_category values (?,?)", expense_categories().items())
    con.commit()
    con.close()
    return db


def expense_categories() -> dict[str, str]:
    """Database/ExpenseCategory.csv is Big5 and tab-separated: 主子項目 <TAB> ExpenseCategoryName."""
    with open(DATABASE / "ExpenseCategory.csv", encoding="cp950", newline="") as f:
        return {row[0]: row[1].strip() for row in csv.reader(f, delimiter="\t") if len(row) >= 2}


# ---------------------------------------------------------------- reports

def month_of(d: str) -> str:
    return d[:7]


def monthly_income_expense(rows) -> dict[str, tuple[float, float]]:
    """finance.sql query 1: TWD income/expense per month, foreign money counted when converted."""
    out = defaultdict(lambda: [0.0, 0.0])
    for r in rows:
        plain = r["other"] is None and r["account"] not in FOREIGN
        converted = r["other"] in FOREIGN and r["account"] in TWD_CURRENT
        if plain or converted:
            m = out[month_of(r["date"])]
            m[0] += r["income"]
            m[1] += r["expense"]
    return {k: (v[0], v[1]) for k, v in sorted(out.items())}


def month_end_balances(rows, months) -> dict[str, dict[str, float]]:
    """finance.sql query 2, for every month end: balance of each account (own currency)."""
    by_month = defaultdict(lambda: defaultdict(float))
    for r in rows:
        by_month[month_of(r["date"])][r["account"]] += r["income"] - r["expense"]
    running = defaultdict(float)
    out = {}
    for m in months:
        for acc, delta in by_month.get(m, {}).items():
            running[acc] += delta
        out[m] = dict(running)
    return out


def monthly_expense_groups(rows) -> dict[str, dict[str, float]]:
    """finance.sql query 3: expense per month per ExpenseCategory group (categorised rows only)."""
    groups = expense_categories()
    out = defaultdict(lambda: defaultdict(float))
    for r in rows:
        # The csv's first line maps a blank category to Others; a transfer between accounts has none.
        category = r["category"] if r["category"] or r["other"] is not None else ""
        if r["account"] in EXPENSE_ACCOUNTS and category in groups:
            out[month_of(r["date"])][groups[category]] += r["expense"]
    return out


CONFIG = ROOT / "Config"
CURRENCY = {"匯豐澳幣": "AUD", "富邦澳幣": "AUD", "澳幣定存": "AUD",
            "富邦美金": "USD", "國泰美金": "USD", "美金定存": "USD", "富邦日幣": "JPY"}
CLIENT_INCOME = ("勞務收入", "銷售收入")


def read_config_csv(name: str) -> list[dict]:
    path = CONFIG / name
    if not path.exists():
        sys.exit(f"Missing {path} (see docs/WORKFLOW.md)")
    with open(path, encoding="utf-8", newline="") as f:
        lines = [ln for ln in f if ln.strip() and not ln.lstrip().startswith("#")]
    return list(csv.DictReader(lines))


class ClientNames:
    """Client name from an income description: `[receipt] client：text` -> reporting name."""

    def __init__(self) -> None:
        self.alias, self.patterns, self.trade = {}, [], set()
        for row in read_config_csv("client_map.csv"):
            alias, client = row["alias"].strip(), row["client"].strip()
            if alias.startswith("re:"):
                self.patterns.append((re.compile(alias[3:]), client))
            else:
                self.alias[alias] = client
            if (row.get("type") or "").strip() == "trade":
                self.trade.add(client)

    def __call__(self, description: str) -> str | None:
        text = re.sub(r"^\s*(\[[^\]]*\]\s*)+", "", description or "")
        parts = re.split(r"[：:]", text, maxsplit=1)
        name = parts[0].strip() if len(parts) == 2 else ""
        if name and name not in ("??", "???"):
            return self.alias.get(name, name)
        for pattern, client in self.patterns:
            if pattern.search(description or ""):
                return client
        return None


def client_income(rows, names: ClientNames):
    """Income by client and month (勞務收入 / 銷售收入 only), amounts in each currency."""
    out = defaultdict(lambda: defaultdict(float))   # (month, client) -> currency -> amount
    unnamed = []
    for r in rows:
        if r["other"] is not None or r["income"] <= 0 or r["category"] not in CLIENT_INCOME:
            continue
        client = names(r["description"])
        if client is None:
            unnamed.append(r)
            client = "(未標示)"
        out[(month_of(r["date"]), client)][CURRENCY.get(r["account"], "TWD")] += r["income"]
    return out, unnamed


def income_note(month_income: dict[str, float], top: int = 4) -> str:
    """Balance Sheet 主要收入備註, e.g. `ClientA $20,000, ClientB $31,675`."""
    items = sorted(month_income.items(), key=lambda kv: -kv[1])[:top]
    return ", ".join(f"{c} ${v:,.0f}" for c, v in items)


def all_months(first: str, last: str) -> list[str]:
    y, mo = int(first[:4]), int(first[5:7])
    out = []
    while f"{y:04d}-{mo:02d}" <= last:
        out.append(f"{y:04d}-{mo:02d}")
        mo += 1
        if mo == 13:
            y, mo = y + 1, 1
    return out


def main() -> None:
    path = find_export(sys.argv[1] if len(sys.argv) > 1 else None)
    snapshot = path.stem.split("_")[1]
    rows = load_transactions(read_export(path))
    db = write_sqlite(rows, snapshot)
    print(f"{path.name}: {len(rows)} rows -> {db}")
    if "--compare" in sys.argv:
        print_compare(rows)
        return
    rows = sorted(rows, key=lambda r: r["date"])
    for layout in ("org", "new"):
        xlsx = write_workbook(rows, snapshot, layout)
        print(f"Report ({layout}) -> {xlsx}")


def forecast_row(months: list[str], month: str) -> int:
    """Row of `month` in the Forecast tab: the actual row for a complete month, the forecast row
    from the export's (partial) month on."""
    data_month = months[-1]
    if month < data_month:
        return months.index(month) + 2
    y, m = int(data_month[:4]), int(data_month[5:])
    my, mm = int(month[:4]), int(month[5:])
    return len(months) + 2 + (my - y) * 12 + (mm - m)


def last_complete_month(months: list[str]) -> date:
    y, m = int(months[-1][:4]), int(months[-1][5:])
    return date(y - (m == 1), 12 if m == 1 else m - 1, 1)


def settings_values() -> dict[str, str]:
    return {r["name"]: r["value"] for r in read_config_csv("settings.csv")}


def regular_income() -> dict[str, float]:
    """Regular monthly income per client (`client:<name>,<amount>` lines in Config/goal.csv)."""
    return {r["name"][7:]: float(r["value"]) for r in read_config_csv("goal.csv") if r["name"].startswith("client:")}


def fx_rate():
    """rate(currency, year, kind) -> TWD per unit. kind "average" (income, spending) or "closing" (balances),
    from Config/exchange_rates.csv for that year, else the settings.csv planning rate (current year, forecast)."""
    settings = settings_values()
    fallback = {"TWD": 1.0, "USD": float(settings["usd_rate"]), "AUD": float(settings["aud_rate"]),
                "JPY": float(settings["jpy_rate"])}
    table = {}
    for r in read_config_csv("exchange_rates.csv"):
        for kind in ("average", "closing"):
            table[(r["currency"], int(r["year"]), kind)] = float(r[kind])

    def rate(code: str, year: int, kind: str = "average") -> float:
        return 1.0 if code == "TWD" else table.get((code, int(year), kind), fallback[code])
    return rate


BALANCE_TAB = "Monthly Balances"


def report_name(snapshot: str, months: list[str], layout: str) -> str:
    """e.g. `Skysource Finance 2026 - actual to Nov (export 2026-12-14).xlsx`; the year and month are the
    last complete month's (the export's own month is partial)."""
    y, m = int(months[-1][:4]), int(months[-1][5:])
    last = date(y - (m == 1), 12 if m == 1 else m - 1, 1)
    export = f"{snapshot[:4]}-{snapshot[4:6]}-{snapshot[6:]}"
    old = " - old layout" if layout == "org" else ""
    return f"Skysource Finance {last.year} - actual to {last:%b} (export {export}){old}.xlsx"


def rate_note(short: bool = False) -> str:
    """The exchange rates a tab used, for its heading."""
    s = settings_values()
    years = sorted({int(r["year"]) for r in read_config_csv("exchange_rates.csv")})
    plan = f"USD {s['usd_rate']} / AUD {s['aud_rate']} / JPY {s['jpy_rate']}"
    if short:
        return (f"Rates: income at the yearly average, balances at the year-end rate (FRED) to {years[-1]}; "
                f"{years[-1] + 1} and forecast at {plan}.")
    return (f"Rates: foreign income at each year's average rate and foreign balances at each year-end rate, "
            f"{years[0]}–{years[-1]} (US Federal Reserve H.10 via FRED, Config/exchange_rates.csv); "
            f"{years[-1] + 1} and the forecast at the planning rates {plan} (Config/settings.csv).")


def currency_adjustments(rows, usd: float, aud: float, jpy: float, rate=None) -> dict[str, float]:
    """Per month, the part of foreign-balance changes that is not earned income:
    + the received side of currency exchanges (TWD<->foreign), valued at the given rates;
    - spending paid straight from a foreign account (e.g. USD for goods).
    With `rate` (from fx_rate), each row is valued at its year's rate instead."""
    foreign_acc = set(CURRENCY)
    fixed = {"USD": usd, "AUD": aud, "JPY": jpy}
    rate_of = (lambda code, d: rate(code, int(d[:4]))) if rate else (lambda code, d: fixed[code])
    out = defaultdict(float)
    for r in rows:
        if r["other"] is None and r["account"] in foreign_acc and r["expense"] > 0:
            out[month_of(r["date"])] -= r["expense"] * rate_of(CURRENCY[r["account"]], r["date"])
            continue
        if r["other"] is None or r["income"] <= 0:
            continue
        if r["account"] in foreign_acc and r["other"] not in foreign_acc:
            out[month_of(r["date"])] += r["income"] * rate_of(CURRENCY[r["account"]], r["date"])
        elif r["account"] in TWD_CURRENT and r["other"] in foreign_acc:
            out[month_of(r["date"])] += r["income"]
    return out


def write_workbook(rows, snapshot: str, layout: str = "new") -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    names = ClientNames()
    rates = {(r["currency"], int(r["year"])): float(r["average"]) for r in read_config_csv("exchange_rates.csv")}
    months = all_months(rows[0]["date"][:7], max(r["date"] for r in rows)[:7])
    ie = monthly_income_expense(rows)
    bal = month_end_balances(rows, months)
    by_client, unnamed = client_income(rows, names)

    wb = Workbook()
    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="DDEBF7")

    def header(ws, cols, widths=None):
        ws.append(cols)
        for i, _ in enumerate(cols, 1):
            ws.cell(1, i).font = bold
            ws.cell(1, i).fill = head_fill
            ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(i, 12)
        ws.freeze_panes = "B2"

    # ---- Balance Sheet: one row per month
    ws = wb.active
    ws.title = BALANCE_TAB
    twd_accounts = ["現金", "Tim借款", "富邦活存", "國泰活存", "富邦定存", "匯豐活存", "匯豐定存"]
    cols = ["年月", "主要收入備註", "台幣收入", "台幣支出", "台幣加總"] + BALANCE_ACCOUNTS + ["Check (加總 − 台幣帳戶)"]
    header(ws, cols, {2: 48})
    first_acc = 6
    acc_col = {a: get_column_letter(first_acc + i) for i, a in enumerate(BALANCE_ACCOUNTS)}
    check_col = first_acc + len(BALANCE_ACCOUNTS)
    month_clients = defaultdict(dict)
    for (m, c), cur in by_client.items():
        twd = cur.get("TWD", 0.0)
        if twd:
            month_clients[m][c] = twd
    for i, m in enumerate(months, start=2):
        inc, ex = ie.get(m, (0.0, 0.0))
        total = f"=C{i}-D{i}" if i == 2 else f"=E{i - 1}+C{i}-D{i}"
        values = [date(int(m[:4]), int(m[5:]), 1), income_note(month_clients.get(m, {})), round(inc), round(ex), total]
        values += [round(bal[m].get(a, 0.0), 2) for a in BALANCE_ACCOUNTS]
        values.append(f"=E{i}-(" + "+".join(f"{acc_col[a]}{i}" for a in twd_accounts) + ")")
        ws.append(values)
        ws.cell(i, 1).number_format = "yyyy-mm"
        for c in range(3, check_col + 1):
            ws.cell(i, c).number_format = TWD_FMT
        for a in BALANCE_ACCOUNTS:
            if a in CURRENCY:
                ws[f"{acc_col[a]}{i}"].number_format = FOREIGN_FMT
    ws.cell(1, check_col).font = bold

    # ---- Income by Client Detail: one row per client per month
    ws = wb.create_sheet("Income by Client Detail")
    header(ws, ["Year", "Month", "Client", "Type", "TW Amount", "AUD Amount", "US Amount", "Amount (TWD, year average rate)"], {3: 18})
    missing_rate = set()
    for i, ((m, c), cur) in enumerate(sorted(by_client.items(), key=lambda kv: (kv[0][0], -sum(kv[1].values()))), start=2):
        y = int(m[:4])
        twd = cur.get("TWD", 0.0)
        amount = twd
        for code in ("AUD", "USD"):
            if cur.get(code):
                rate = rates.get((code, y))
                if rate is None:
                    missing_rate.add((code, y))
                else:
                    amount += cur[code] * rate
        ws.append([y, date(y, int(m[5:]), 1), c, "貿易" if c in names.trade else "",
                   twd or None, cur.get("AUD") or None, cur.get("USD") or None, round(amount)])
        ws.cell(i, 2).number_format = "yyyy-mm"
        for col, fmt in ((5, TWD_FMT), (6, FOREIGN_FMT), (7, FOREIGN_FMT), (8, TWD_FMT)):
            ws.cell(i, col).number_format = fmt

    # ---- Forecast: actual months from the book, then the forecast months from Config/forecast.csv
    extra_notes = []
    if layout == "org":
        tab = write_forecast(wb, rows, snapshot, months, ie, bal, header)
        front = [tab, write_goal_actual(wb, rows, tab, months, by_client, rates)]
    else:
        import finance_dashboard as dash
        pipeline = dash.read_pipeline(names, rows, months)
        tab = write_forecast(wb, rows, snapshot, months, ie, bal, header, dash.expected_by_month(pipeline, months))
        front = dash.add_tabs(wb, rows, tab, months, ie, bal, by_client, rates, names, pipeline, header)
        extra_notes = pipeline["notes"]

    # ---- Notes: things to fix in AceMoney or Config
    ws = wb.create_sheet("Notes")
    header(ws, ["Date", "Account", "Amount", "Description", "Issue"], {4: 60, 5: 40})
    for r in unnamed:
        ws.append([r["date"], r["account"], r["income"], r["description"], "No client name in the description"])
    groups = expense_categories()
    unmapped = defaultdict(lambda: [0, 0.0])
    for r in rows:
        if r["account"] in EXPENSE_ACCOUNTS and r["other"] is None and r["expense"] and (r["category"] or "") not in groups:
            unmapped[r["category"]][0] += 1
            unmapped[r["category"]][1] += r["expense"]
    for cat, (n, amount) in sorted(unmapped.items()):
        ws.append(["", "", round(amount), f"{cat} ({n} rows)",
                   "Expense category not in Database/ExpenseCategory.csv: add it, or Forecast check (X) is off"])
    for code, y in sorted(missing_rate):
        ws.append(["", "", "", f"{code} {y}", "No exchange rate in Config/exchange_rates.csv"])
    for note in extra_notes:
        ws.append(note)

    for i, sheet in enumerate(front):
        wb.move_sheet(sheet, offset=i - wb.index(sheet))
    wb.active = 0
    out = OUTPUT / report_name(snapshot, months, layout)
    wb.save(out)
    print(f"  months {months[0]}..{months[-1]}, clients {len({c for _, c in by_client})}, "
          f"unnamed income rows {len(unnamed)}, missing rates {sorted(missing_rate)}")
    return out


def write_goal_actual(wb, rows, forecast_ws, months, by_client, yearly_rates):
    """Goal Actual tab, laid out like the yearly sheet's `Goal Actual <Mon> <yyyy>` tab.

    Complete months take their numbers from the Forecast tab's actual rows; the export's month
    and later take expense from the Forecast tab's forecast rows and income from Config/goal.csv.
    """
    from openpyxl.chart import BarChart, LineChart, PieChart, Reference
    from openpyxl.styles import Font, PatternFill
    settings = {r["name"]: r["value"] for r in read_config_csv("settings.csv")}
    goal = {r["name"]: r["value"] for r in read_config_csv("goal.csv")}
    usd, aud, jpy = (float(settings[k]) for k in ("usd_rate", "aud_rate", "jpy_rate"))
    data_month = months[-1]
    y, m = int(data_month[:4]), int(data_month[5:])
    last_full = date(y - (m == 1), 12 if m == 1 else m - 1, 1)
    year = last_full.year
    fc = f"'{forecast_ws.title}'!"
    first_forecast_row = len(months) + 2

    def fc_row(month: str) -> int:
        """Forecast tab row: actual row for a complete month, forecast row from the export's month."""
        if month < data_month:
            return months.index(month) + 2
        my, mm = int(month[:4]), int(month[5:])
        return first_forecast_row + (my - y) * 12 + (mm - m)

    expected = {k[7:]: float(v) for k, v in goal.items() if k.startswith("client:")}
    year_months = [f"{year}-{i:02d}" for i in range(1, 13)]
    this_year = defaultdict(float)
    last_year = defaultdict(float)
    for (mo, c), cur in by_client.items():
        twd = cur.get("TWD", 0.0) + cur.get("USD", 0.0) * usd + cur.get("AUD", 0.0) * aud
        if mo[:4] == str(year) and mo < data_month:
            this_year[c] += twd
        elif mo[:4] == str(year - 1):
            r = yearly_rates
            last_year[c] += cur.get("TWD", 0.0) + sum(cur.get(k, 0.0) * r.get((k, year - 1), 0.0) for k in ("USD", "AUD"))
    clients = sorted(set(this_year) | set(last_year) | set(expected),
                     key=lambda c: (-this_year.get(c, 0.0), -last_year.get(c, 0.0), c))

    # Ignore (AG): currency exchanges and foreign spending, so Others (AF) is interest and small items.
    ignore = currency_adjustments(rows, usd, aud, jpy)

    ws = wb.create_sheet(f"Goal Actual {last_full.strftime('%b')} {year}")
    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="DDEBF7")
    future_fill = PatternFill("solid", fgColor="FFF2CC")
    pct = "0.0%"
    first_client_col = 13                                    # M
    client_col = {c: get_col(first_client_col + i) for i, c in enumerate(clients)}
    others_col = get_col(first_client_col + len(clients))
    ignore_col = get_col(first_client_col + len(clients) + 1)
    last_client = get_col(first_client_col + len(clients) - 1)

    ws["A1"] = goal.get("title", "").format(year=year)
    ws["A1"].font = Font(bold=True, size=13)
    dec_prev = f"{year - 1}-12"
    labels = [("A2", "Starting Position"), ("A3", "Increase Amount"), ("A4", "Goal"), ("A5", "Required Income"),
              ("E2", "AUD Exchange"), ("E3", "USD Exchange"), ("E4", "JPY Exchange"),
              ("H2", "Cash position change"), ("K4", "Profit"), ("K5", "Profit Goal %")]
    for ref, text in labels:
        ws[ref] = text
        ws[ref].font = bold
    ws["C2"] = f"={fc}B{fc_row(dec_prev)}" if dec_prev in months else 0
    ws["C3"] = float(goal["increase"])
    ws["C4"] = "=C2+C3"
    ws["C5"] = "=SUM(B8:B19)+C3"
    ws["F2"], ws["F3"], ws["F4"] = aud, usd, jpy
    ws["I2"] = "=H19-C2"
    ws["M4"] = "=H19-C5"
    ws["M5"] = "=(H19-C2)/C3"
    heads = ["Month", "Expense", "Income TW", "Income (AUD)", "Income (USD)", "Income (JPY)", "Income", "Balance",
             "Target Remain", "Monthly Balance %", "Required Revenue%", ""] + clients + ["Others", "Ignore"]
    for i, h in enumerate(heads, 1):
        c = ws.cell(7, i, h)
        c.font, c.fill = bold, head_fill
    for i, mo in enumerate(year_months):
        r = 8 + i
        fr = fc_row(mo)
        prev_fr = fc_row(f"{year - 1}-12" if i == 0 else year_months[i - 1])
        actual = mo < data_month
        ws[f"A{r}"] = date(year, i + 1, 1)
        ws[f"B{r}"] = f"={fc}I{fr}"
        if actual:
            ws[f"C{r}"] = f"={fc}H{fr}"
            ws[f"D{r}"] = f"={fc}D{fr}-{fc}D{prev_fr}"
            ws[f"E{r}"] = f"={fc}C{fr}-{fc}C{prev_fr}"
            ws[f"F{r}"] = f"={fc}E{fr}-{fc}E{prev_fr}"
            for c in clients:
                cur = by_client.get((mo, c))
                if cur:
                    parts = [f"{cur['TWD']:.0f}"] if cur.get("TWD") else []
                    parts += [f"{cur['USD']}*$F$3"] if cur.get("USD") else []
                    parts += [f"{cur['AUD']}*$F$2"] if cur.get("AUD") else []
                    ws[f"{client_col[c]}{r}"] = "=" + "+".join(parts) if len(parts) > 1 or not cur.get("TWD") else round(cur["TWD"])
            if ignore.get(mo):
                ws[f"{ignore_col}{r}"] = round(ignore[mo])
            ws[f"{others_col}{r}"] = f"=G{r}-SUM(M{r}:{last_client}{r})-{ignore_col}{r}"
        else:
            for c, amount in expected.items():
                ws[f"{client_col[c]}{r}"] = amount
            ws[f"C{r}"] = f"=SUM(M{r}:{last_client}{r})"
            for col in "DEF":
                ws[f"{col}{r}"] = 0
            for col in range(1, first_client_col + len(clients) + 2):
                ws.cell(r, col).fill = future_fill
        ws[f"G{r}"] = f"=C{r}+D{r}*$F$2+E{r}*$F$3+F{r}*$F$4"
        ws[f"H{r}"] = f"=C2+G{r}-B{r}" if r == 8 else f"=H{r - 1}+G{r}-B{r}"
        ws[f"I{r}"] = f"=$C$4-H{r}"
        ws[f"J{r}"] = f"=($C$3-I{r})/$C$3"
        ws[f"K{r}"] = f"=SUM(G$8:G{r})/$C$5"
        ws[f"A{r}"].number_format = "yyyy-mm"
        for col in range(2, first_client_col + len(clients) + 2):
            ws.cell(r, col).number_format = FOREIGN_FMT if col in (4, 5, 6) else TWD_FMT
        ws[f"J{r}"].number_format = ws[f"K{r}"].number_format = pct
    # Totals per client (row 23), client table for the pie (A24:B..), last year's totals (U/V)
    for c, col in client_col.items():
        ws[f"{col}23"] = f"=SUM({col}8:{col}19)"
        ws[f"{col}23"].number_format = TWD_FMT
    ws["A24"], ws["B24"] = "Client", "Amount"
    ws["A24"].font = ws["B24"].font = bold
    for i, c in enumerate(clients):
        r = 25 + i
        ws[f"A{r}"] = c
        ws[f"B{r}"] = f"={client_col[c]}23"
        ws[f"C{r}"] = f"=IF($B${25 + len(clients)}=0,0,B{r}/$B${25 + len(clients)})"
        ws[f"B{r}"].number_format, ws[f"C{r}"].number_format = TWD_FMT, pct
    total_row = 25 + len(clients)
    ws[f"A{total_row}"] = "Total"
    ws[f"A{total_row}"].font = bold
    ws[f"B{total_row}"] = f"=SUM(B25:B{total_row - 1})"
    ws[f"B{total_row}"].number_format = TWD_FMT
    # Chart data: monthly balance % vs target (J/K/L), required revenue % (rows below the client table)
    ws["J25"], ws["K25"], ws["L25"] = "Month", "Actual", "Target"
    for i in range(12):
        r = 26 + i
        ws[f"J{r}"] = f"=A{8 + i}"
        ws[f"K{r}"] = f"=J{8 + i}"
        ws[f"L{r}"] = (i + 1) / 12
        ws[f"J{r}"].number_format = "mmm"
        ws[f"K{r}"].number_format = ws[f"L{r}"].number_format = pct
    ws["U27"], ws["V27"] = f"{year - 1} Amount", "Client"
    ws["U27"].font = ws["V27"].font = bold
    for i, (c, v) in enumerate(sorted(last_year.items(), key=lambda kv: -kv[1])):
        ws[f"U{28 + i}"], ws[f"V{28 + i}"] = round(v), c
        ws[f"U{28 + i}"].number_format = TWD_FMT
    rr = max(total_row, 28 + len(last_year)) + 3
    ws[f"B{rr}"], ws[f"C{rr}"], ws[f"D{rr}"] = "Month", "Difference", "Total"
    for i in range(12):
        r = rr + 1 + i
        ws[f"B{r}"] = f"=A{8 + i}"
        ws[f"D{r}"] = f"=K{8 + i}"
        ws[f"C{r}"] = f"=D{r}" if i == 0 else f"=D{r}-D{r - 1}"
        ws[f"B{r}"].number_format = "mmm"
        ws[f"C{r}"].number_format = ws[f"D{r}"].number_format = pct

    charts_row = rr + 15
    line = LineChart()
    line.title, line.y_axis.title, line.x_axis.title = "Monthly Balance", "Goal reached", "Month"
    line.y_axis.number_format = "0%"
    line.add_data(Reference(ws, min_col=11, max_col=12, min_row=25, max_row=37), titles_from_data=True)
    line.set_categories(Reference(ws, min_col=10, min_row=26, max_row=37))
    line.x_axis.number_format = "mmm"
    line.height, line.width = 8, 16
    ws.add_chart(line, f"A{charts_row}")
    pie = PieChart()
    pie.title = "Financial Contribution by Client"
    pie.add_data(Reference(ws, min_col=2, min_row=24, max_row=total_row - 1), titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=1, min_row=25, max_row=total_row - 1))
    pie.height, pie.width = 8, 14
    ws.add_chart(pie, f"J{charts_row}")
    bar = BarChart()
    bar.type, bar.grouping, bar.overlap = "col", "stacked", 100
    bar.title = "Required Revenue % Achievement"
    bar.y_axis.number_format = "0%"
    for i in range(12):
        r = rr + 1 + i
        bar.add_data(Reference(ws, min_col=3, min_row=r), titles_from_data=False)
        bar.series[-1].tx = None
    from openpyxl.chart.series import SeriesLabel
    for i, sr in enumerate(bar.series):
        sr.tx = SeriesLabel(v=date(year, i + 1, 1).strftime("%b"))
    bar.height, bar.width = 8, 10
    ws.add_chart(bar, f"S{charts_row}")

    ws.column_dimensions["A"].width = 18
    for col in range(2, first_client_col + len(clients) + 2):
        ws.column_dimensions[get_col(col)].width = 12
    ws.freeze_panes = "B8"
    return ws


def get_col(n: int) -> str:
    from openpyxl.utils import get_column_letter
    return get_column_letter(n)


TWD_FMT = "#,##0;-#,##0;0"
FOREIGN_FMT = "#,##0.00;-#,##0.00;0"
FORECAST_HEAD = {"A": "Month", "B": "Estimate Total", "C": "US Balance", "D": "AUD Balance", "E": "JPY Balance",
                 "F": "Foreign Income", "G": "TW Balance", "H": "TW Income", "I": "Expense Total",
                 **{get_col(10 + i): name for i, name in enumerate(EXPENSE_COLUMNS)},
                 "W": "Validation Field", "X": "Check (G − W)", "Z": "健保(雇主)", "AA": "健保(自付)",
                 "AB": "勞保(雇主)", "AC": "勞保(自付)", "AD": "退休金"}


def write_forecast(wb, rows, snapshot, months, ie, bal, header, income_by_month=None):
    """Forecast tab, laid out like the yearly sheet's `Forecast <Mon> <yyyymmdd>` tab.

    Rows 2.. are actual months up to the export's (partial) month. The forecast rows then restart
    at the export's month, from the last complete month's balance, using Config/forecast.csv.
    """
    from openpyxl.styles import Font, PatternFill
    settings = {r["name"]: r["value"] for r in read_config_csv("settings.csv")}
    inputs = {r["column"]: r["formula"] for r in read_config_csv("forecast.csv")}
    # Expected income: the same client amounts the Goal Actual tab uses.
    expected = sum(float(r["value"]) for r in read_config_csv("goal.csv") if r["name"].startswith("client:"))
    inputs.setdefault("H", str(expected))
    rate = fx_rate()
    data_month = months[-1]
    y, m = int(data_month[:4]), int(data_month[5:])
    last_full = date(y - (m == 1), 12 if m == 1 else m - 1, 1)
    n = int(settings.get("forecast_months", 12))
    end_y, end_m = divmod(m - 1 + n - 1, 12)
    end = date(y + end_y, end_m + 1, 1)
    ws = wb.create_sheet(f"Cash Forecast {date(y, m, 1):%b%y}-{end:%b%y}")
    head = [FORECAST_HEAD.get(get_col(c), "") for c in range(1, 31)]
    header(ws, head, {1: 10, 2: 14, 23: 14})
    groups = monthly_expense_groups(rows)
    usd_acc = [a for a, c in CURRENCY.items() if c == "USD"]
    aud_acc = [a for a, c in CURRENCY.items() if c == "AUD"]

    for col, name in (("AF", "USD rate (year-end)"), ("AG", "AUD rate (year-end)"), ("AH", "JPY rate (year-end)")):
        ws[f"{col}1"] = name
        ws[f"{col}1"].font = Font(bold=True)
        ws.column_dimensions[col].width = 12
    ws["B1"] = "Estimate Total (foreign at AF–AH rates)"
    ws["F1"] = "Foreign Income (at AF–AH rates)"
    from openpyxl.comments import Comment
    ws["B1"].comment = Comment(rate_note(), "finance_report")
    ws["AJ1"] = rate_note()
    ws["AJ1"].font = Font(italic=True, color="666666")

    def value_formulas(r, first, year):
        """B and F value the foreign balances at the row's year-end (closing) rate (AF:AH). F is the change in their
        TWD value, so it includes revaluation when the rate changes at a new year."""
        for col, code in (("AF", "USD"), ("AG", "AUD"), ("AH", "JPY")):
            ws[f"{col}{r}"] = rate(code, year, "closing")
            ws[f"{col}{r}"].number_format = "0.0000"
        prev = r - 1
        now = f"C{r}*AF{r}+D{r}*AG{r}+E{r}*AH{r}"
        b = f"={now}+G{r}"
        f = f"={now}" if first else f"={now}-(C{prev}*AF{prev}+D{prev}*AG{prev}+E{prev}*AH{prev})"
        return b, f

    def fmt(r, cols_fmt):
        ws.cell(r, 1).number_format = "yyyy-mm"
        for c in range(2, 31):
            ws.cell(r, c).number_format = FOREIGN_FMT if c in (3, 4) else TWD_FMT

    for r, mo in enumerate(months, start=2):
        b, f = value_formulas(r, r == 2, int(mo[:4]))
        ws[f"A{r}"] = date(int(mo[:4]), int(mo[5:]), 1)
        ws[f"B{r}"], ws[f"F{r}"] = b, f
        ws[f"C{r}"] = round(sum(bal[mo].get(a, 0.0) for a in usd_acc), 2)
        ws[f"D{r}"] = round(sum(bal[mo].get(a, 0.0) for a in aud_acc), 2)
        ws[f"E{r}"] = round(bal[mo].get("富邦日幣", 0.0))
        ws[f"G{r}"] = f"=H{r}-I{r}" if r == 2 else f"=G{r - 1}+H{r}-I{r}"
        ws[f"H{r}"] = round(ie.get(mo, (0.0, 0.0))[0])
        ws[f"I{r}"] = f"=SUM(J{r}:U{r})"
        for i, name in enumerate(EXPENSE_COLUMNS):
            ws.cell(r, 10 + i, round(groups.get(mo, {}).get(name, 0.0)))
        ws[f"W{r}"] = f"='{BALANCE_TAB}'!E{r}"
        ws[f"X{r}"] = f"=G{r}-W{r}"
        fmt(r, None)
    last_actual = len(months) + 1
    last_full_row = last_actual - 1
    a1, a2 = last_full_row - 23, last_full_row
    fill = PatternFill("solid", fgColor="FFF2CC")
    for k in range(int(settings.get("forecast_months", 12))):
        r = last_actual + 1 + k
        mo_y, mo_m = divmod(m - 1 + k, 12)
        ws[f"A{r}"] = date(y + mo_y, mo_m + 1, 1)
        b, _ = value_formulas(r, False, y + mo_y)
        ws[f"B{r}"], ws[f"F{r}"] = b, 0
        for col in "CDE":
            ws[f"{col}{r}"] = f"={col}{last_actual if k == 0 else r - 1}"
        ws[f"G{r}"] = f"=G{last_full_row if k == 0 else r - 1}+H{r}-I{r}"
        ws[f"I{r}"] = f"=SUM(J{r}:U{r})"
        for col, text in inputs.items():
            v = text.format(r=r, a1=a1, a2=a2)
            ws[f"{col}{r}"] = v if v.startswith("=") else float(v)
        month_key = f"{y + mo_y}-{mo_m + 1:02d}"
        if income_by_month is not None and month_key in income_by_month:
            ws[f"H{r}"] = income_by_month[month_key]
        fmt(r, None)
        for c in range(1, 31):
            ws.cell(r, c).fill = fill
    return ws


def compare_lines(rows) -> list[list]:
    """Same layout as the sheet extract: B month C D G..T  /  F month H J..U."""
    months = all_months(rows[0]["date"][:7] if rows else "2009-01",
                        max(r["date"] for r in rows)[:7])
    ie = monthly_income_expense(rows)
    bal = month_end_balances(rows, months)
    exp = monthly_expense_groups(rows)
    out = []
    for m in months:
        inc, ex = ie.get(m, (0.0, 0.0))
        out.append(["B", m, inc, ex] + [bal[m].get(a, 0.0) for a in BALANCE_ACCOUNTS])
    for m in months:
        out.append(["F", m, ie.get(m, (0.0, 0.0))[0]] + [exp.get(m, {}).get(c, 0.0) for c in EXPENSE_COLUMNS])
    return out


def print_compare(rows) -> None:
    lines = compare_lines(sorted(rows, key=lambda r: r["date"]))
    mode = sys.argv[sys.argv.index("--compare") + 1] if len(sys.argv) > sys.argv.index("--compare") + 1 else "years"
    if mode == "years":   # B/F flow columns summed per year; balances at year end
        acc = {}
        for ln in lines:
            key = (ln[0], ln[1][:4])
            vals = ln[2:]
            if ln[0] == "B":
                prev = acc.get(key, [0.0] * len(vals))
                acc[key] = [prev[0] + vals[0], prev[1] + vals[1]] + vals[2:]
            else:
                prev = acc.get(key, [0.0] * len(vals))
                acc[key] = [p + v for p, v in zip(prev, vals)]
        for (k, y), v in sorted(acc.items()):
            print("\t".join([k, y] + [f"{x:.0f}" for x in v]))
    else:                 # exact months from mode (yyyy-mm) on
        for ln in lines:
            if ln[1] >= mode:
                print("\t".join(ln[:2] + [f"{x:.2f}".rstrip("0").rstrip(".") for x in ln[2:]]))


if __name__ == "__main__":
    main()
