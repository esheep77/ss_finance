"""Rebuild Config/exchange_rates.csv from the US Federal Reserve H.10 daily rates on FRED.

Usage (ss-finance env):  python Scripts/update_rates.py [last_year]

For each year from 2009 to last_year (default: last calendar year) and each of USD, AUD and JPY it writes
TWD per unit as `average` (mean of the year's daily rates: for income and spending) and `closing` (the
year's last rate: for balances). AUD and JPY are crossed through USD on the same day
(DEXTAUS × DEXUSAL, DEXTAUS ÷ DEXJPUS). Only public FRED data is downloaded; nothing is sent.
"""
from __future__ import annotations

import csv
import io
import sys
import urllib.request
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "Config" / "exchange_rates.csv"
URL = "https://fred.stlouisfed.org/graph/fredgraph.csv?id={}"
FIRST_YEAR = 2009

HEADER = """currency,year,average,closing
# TWD per 1 unit of currency, one line per year. Source: US Federal Reserve H.10 daily rates on FRED
# (DEXTAUS; AUD via DEXUSAL, JPY via DEXJPUS). average = mean of the year's daily rates, used to convert
# that year's foreign income and spending; closing = the last rate of the year, used to value foreign
# balances at that year's month ends (IAS 21: income at the average rate, balances at the closing rate).
# Years not listed (the current year and the forecast) use the planning rates in settings.csv.
# Add last year's line each January: python Scripts/update_rates.py"""


def daily(series: str) -> dict[str, float]:
    with urllib.request.urlopen(URL.format(series), timeout=60) as resp:
        text = resp.read().decode("utf-8")
    return {r["observation_date"]: float(r[series]) for r in csv.DictReader(io.StringIO(text))
            if r[series] not in ("", ".")}


def main() -> None:
    last_year = int(sys.argv[1]) if len(sys.argv) > 1 else date.today().year - 1
    twd, usd_aud, jpy_usd = daily("DEXTAUS"), daily("DEXUSAL"), daily("DEXJPUS")
    series = {"USD": twd,
              "AUD": {d: twd[d] * usd_aud[d] for d in twd if d in usd_aud},
              "JPY": {d: twd[d] / jpy_usd[d] for d in twd if d in jpy_usd}}
    lines = [HEADER]
    for code in ("USD", "AUD", "JPY"):
        for y in range(FIRST_YEAR, last_year + 1):
            vals = [series[code][d] for d in sorted(series[code]) if d.startswith(str(y))]
            if not vals:
                sys.exit(f"No FRED data for {code} {y}")
            lines.append(f"{code},{y},{sum(vals) / len(vals):.4f},{vals[-1]:.4f}")
    OUT.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"{OUT}: {FIRST_YEAR}..{last_year}")


if __name__ == "__main__":
    main()
