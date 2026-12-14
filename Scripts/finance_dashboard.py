"""New report layout: Goal <year> and Client Income pages, their data tabs, and the Pipeline.

Built by finance_report.write_workbook(layout="new"). Numbers for complete months come from the
book; the export's month and later come from the regular income in Config/goal.csv, the PM's
Pipeline.xlsx, and the Forecast tab's expense.
"""
from __future__ import annotations

import re
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

from finance_report import (CLIENT_INCOME, CURRENCY, fx_rate, rate_note, FOREIGN_FMT, ROOT, TWD_FMT, ClientNames, currency_adjustments,
                            forecast_row, get_col, last_complete_month, month_of, read_config_csv,
                            regular_income, settings_values)

PIPELINE_COLUMNS = ["Client", "Item", "Amount (TWD)", "Expected month", "Originally expected",
                    "Invoice / Quote ID", "Status", "Note"]
STATUSES = ("Expected", "Received", "Dropped")
SERIES = ["257DE0", "F47230", "00B894", "F2A600", "EE7FAC", "008A17", "6A4CE2", "EC4647"]
OTHERS_COLOR = "B4B2A9"
YEAR_SHADES = ["B5D4F4", "378ADD", "0C447C"]
PCT = "0.0%"
MILLIONS = '#,##0.00,,"M"'
INK, MUTED, GRID, TILE = "1A1A1A", "666666", "E7E7E7", "F1EFE8"


# ---------------------------------------------------------------- Pipeline.xlsx

def pipeline_path() -> Path:
    path = Path(settings_values().get("pipeline_path", "Config/Pipeline.xlsx"))
    return path if path.is_absolute() else ROOT / path


def write_pipeline_template(path: Path) -> None:
    """An empty Pipeline.xlsx for the PM: one row per expected non-regular income item."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "Pipeline"
    ws.append(PIPELINE_COLUMNS)
    widths = [16, 40, 14, 15, 18, 18, 12, 50]
    for i, w in enumerate(widths, 1):
        c = ws.cell(1, i)
        c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor="DDEBF7")
        ws.column_dimensions[get_col(i)].width = w
    for r in range(2, 202):
        ws[f"C{r}"].number_format = TWD_FMT
        ws[f"D{r}"].number_format = ws[f"E{r}"].number_format = "yyyy-mm"
    dv = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("G2:G201")
    ws.freeze_panes = "A2"
    help_ws = wb.create_sheet("How to use")
    for line in [
        "One row per expected income item that is not regular monthly income.",
        "Regular monthly income (e.g. a monthly IT service fee) is in Config/goal.csv, not here.",
        "Client: the short name used in AceMoney (e.g. ClientA).",
        "Amount (TWD): the amount expected, in TWD.",
        "Expected month: the month the money should arrive (a date in that month, or yyyy-mm).",
        "Originally expected: when moving an item to a later month, put its first expected month here once.",
        "Invoice / Quote ID: the 統一發票號碼 (e.g. AB12345678) once invoiced, else the quote ID (e.g. Q-yyyymmdd-001).",
        "  When an AceMoney income description contains it, the item counts as received.",
        "Invoiced but unpaid: put the current month as Expected month; items past their month are counted in the",
        "  current month and listed as overdue until paid, moved or dropped.",
        "Status: Expected (default), Received, or Dropped.",
        "Note: why it moved, what it is waiting for.",
        "Items whose month has passed without the money arriving show as Overdue in the report: move or drop them.",
    ]:
        help_ws.append([line])
    help_ws.column_dimensions["A"].width = 110
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def _month_value(v) -> str | None:
    if v is None or v == "":
        return None
    if isinstance(v, (datetime, date)):
        return f"{v.year}-{v.month:02d}"
    m = re.match(r"\s*(\d{4})[-/.](\d{1,2})", str(v))
    return f"{m.group(1)}-{int(m.group(2)):02d}" if m else None


def read_pipeline(names: ClientNames, rows, months: list[str]) -> dict:
    """Pipeline items with their outcome: counted in a forecast month, received, overdue or dropped."""
    from openpyxl import load_workbook
    path = pipeline_path()
    if not path.exists():
        write_pipeline_template(path)
        print(f"  created an empty pipeline file: {path}")
    ws = load_workbook(path, data_only=True)["Pipeline"]
    head = [str(c.value or "").strip() for c in ws[1]]
    col = {h: i for i, h in enumerate(head)}
    data_month = months[-1]
    income = [r for r in rows if r["income"] > 0 and r["other"] is None]
    items, notes = [], []
    for n, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        get = lambda name: values[col[name]] if name in col and col[name] < len(values) else None
        client_raw = str(get("Client") or "").strip()
        amount = get("Amount (TWD)")
        if not client_raw and not amount:
            continue
        client = names.alias.get(client_raw, client_raw)
        item = {"row": n, "client": client, "item": str(get("Item") or ""), "note": str(get("Note") or ""),
                "amount": float(amount or 0), "expected": _month_value(get("Expected month")),
                "original": _month_value(get("Originally expected")), "quote": str(get("Invoice / Quote ID") or get("Quote ID") or "").strip(),
                "status": str(get("Status") or "Expected").strip() or "Expected", "received": None}
        if item["quote"]:
            hit = next((r for r in income if item["quote"] in (r["description"] or "")), None)
            if hit:
                item["status"], item["received"] = "Received", hit["date"]
        if item["status"] == "Dropped":
            item["result"] = "Dropped"
        elif item["status"] == "Received":
            item["result"] = f"Received {item['received']}" if item["received"] else "Received"
        elif not item["expected"]:
            item["result"] = "No expected month"
            notes.append(["", "", item["amount"], f"Pipeline row {n}: {client} {item['item']}",
                          "No expected month: fill it in, or the item is not counted"])
        elif item["expected"] < data_month:
            item["result"] = f"Overdue, counted in {data_month}"
            notes.append(["", "", item["amount"], f"Pipeline row {n}: {client} {item['item']} (expected {item['expected']})",
                          f"Overdue: counted in {data_month}; move it to a later month (keep Originally expected) or set Dropped"])
        else:
            item["result"] = f"Counted in {item['expected']}"
        items.append(item)
    rate = fx_rate()
    received_now = defaultdict(float)            # client income already in the book this month
    for r in income:
        if r["category"] in CLIENT_INCOME and month_of(r["date"]) == data_month:
            received_now[names(r["description"]) or "(未標示)"] += r["income"] * rate(CURRENCY.get(r["account"], "TWD"), int(r["date"][:4]))
    matched_now = defaultdict(float)             # of which, pipeline items found as received
    for it in items:
        if it["received"] and month_of(it["received"]) == data_month:
            matched_now[it["client"]] += it["amount"]
    return {"items": items, "notes": notes, "path": path, "received_now": dict(received_now),
            "matched_now": dict(matched_now), "data_month": data_month}


def expected_by_client_month(pipeline: dict, months: list[str]) -> dict[tuple[str, str], float]:
    """(month, client) -> expected income for the export's month and later: regular + pipeline."""
    data_month = months[-1]
    y, m = int(data_month[:4]), int(data_month[5:])
    horizon = int(settings_values().get("forecast_months", 12))
    future = []
    for k in range(horizon):
        yy, mm = divmod(m - 1 + k, 12)
        future.append(f"{y + yy}-{mm + 1:02d}")
    out = defaultdict(float)
    regular = regular_income()
    for client, amount in regular.items():
        for mo in future[1:]:
            out[(mo, client)] += amount
    for it in pipeline["items"]:
        mo = counted_month(it)
        if mo in future:
            out[(mo, it["client"])] += it["amount"]
    # The export's month: what has arrived, plus open pipeline items, plus the regular income not yet in
    # (regular amount less this month's receipts that are not pipeline items).
    received, matched = pipeline.get("received_now", {}), pipeline.get("matched_now", {})
    for client, amount in received.items():
        out[(data_month, client)] += amount
    for client, amount in regular.items():
        other = received.get(client, 0.0) - matched.get(client, 0.0)
        out[(data_month, client)] += max(0.0, amount - other)
    return out


def counted_month(item: dict) -> str | None:
    """The month a pipeline item is counted in, or None (received, dropped, no month)."""
    result = item.get("result", "")
    return result.rsplit(" ", 1)[-1] if " counted in " in result.lower() or result.startswith("Counted in") else None


def expected_by_month(pipeline: dict, months: list[str]) -> dict[str, float]:
    out = defaultdict(float)
    for (mo, _), v in expected_by_client_month(pipeline, months).items():
        out[mo] += v
    return dict(out)




# ---------------------------------------------------------------- helpers

def _lighter(hex_color: str, amount: float = 0.55) -> str:
    rgb = [int(hex_color[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(c + (255 - c) * amount):02X}" for c in rgb)


def _groups(totals: dict[str, float], min_share: float = 0.0) -> list[str]:
    """The top `pie_clients` clients (settings, default 7), largest first; the rest fold into Others."""
    n = int(settings_values().get("pie_clients", 7))
    ranked = [c for c, v in sorted(totals.items(), key=lambda kv: -kv[1]) if v > 0 and c != "(未標示)"]
    return ranked[:n]


def _twd(cur: dict, rate, year: int) -> float:
    return sum(v * rate(code, year) for code, v in cur.items())


def _font(size=10, bold=False, color=INK):
    from openpyxl.styles import Font
    return Font(size=size, bold=bold, color=color)


def _text_props(size=900, color=MUTED):
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties
    cp = CharacterProperties(sz=size, solidFill=color)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def _clean_chart(chart, legend="b"):
    """No title, visible light axes, light gridlines, small grey text, legend below."""
    from openpyxl.chart.axis import ChartLines
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties
    chart.title = None
    chart.graphical_properties = GraphicalProperties(ln=LineProperties(noFill=True))
    if legend:
        chart.legend.position = legend
        chart.legend.overlay = False
        chart.legend.txPr = _text_props()
    else:
        chart.legend = None
    for name in ("x_axis", "y_axis"):
        axis = getattr(chart, name, None)
        if axis is None:
            continue
        axis.delete = False
        axis.txPr = _text_props()
        axis.majorTickMark = "none"
        axis.minorTickMark = "none"
        axis.title = None
    if hasattr(chart, "y_axis"):
        chart.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill=GRID)))
        chart.y_axis.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
        chart.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill="C2C2C2"))
        chart.x_axis.majorGridlines = None
    return chart


def _no_auto_title(chart):
    """Excel titles a single-series chart with the series name unless autoTitleDeleted is set."""
    original = chart._write

    def write():
        tree = original()
        ns = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
        container = tree.find(f"{ns}chart")
        if container is not None and container.find(f"{ns}autoTitleDeleted") is None:
            from xml.etree.ElementTree import Element
            container.insert(0, Element(f"{ns}autoTitleDeleted", val="1"))
        return tree
    chart._write = write
    return chart


def _page(ws, first_col_width=13):
    """Dashboard page: no gridlines, fixed columns B..M, prints one page wide (landscape)."""
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.column_dimensions["A"].width = first_col_width
    for i in range(2, 14):
        ws.column_dimensions[get_col(i)].width = 10.5


def _heading(ws, cell, text, size=12):
    ws[cell] = text
    ws[cell].font = _font(size, True)


def _tiles(ws, row, tiles):
    """Score cards across B..M: four tiles of three columns, label / value / sub text."""
    from openpyxl.styles import Alignment, PatternFill
    fill = PatternFill("solid", fgColor=TILE)
    for i, (label, value, fmt, sub) in enumerate(tiles):
        c1, c3 = get_col(2 + i * 3), get_col(4 + i * 3)
        parts = ((label, _font(9, False, MUTED), None), (value, _font(18, True), fmt), (sub, _font(9, False, MUTED), None))
        for r, (content, font, nf) in enumerate(parts):
            rr = row + r
            ws.merge_cells(f"{c1}{rr}:{c3}{rr}")
            cell = ws[f"{c1}{rr}"]
            cell.value, cell.font = content, font
            if nf:
                cell.number_format = nf
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            for col in range(2 + i * 3, 5 + i * 3):
                ws.cell(rr, col).fill = fill
    ws.row_dimensions[row].height = 18
    ws.row_dimensions[row + 1].height = 30
    ws.row_dimensions[row + 2].height = 18


def _breaks(ws, *rows):
    from openpyxl.worksheet.pagebreak import Break
    for r in rows:
        ws.row_breaks.append(Break(id=r))


def _size(chart, cols, rows, col_cm=2.06, row_cm=0.53):
    chart.width, chart.height = cols * col_cm, rows * row_cm


def _pie(ws_data, val_col, cat_col, first_row, names, colors):
    from openpyxl.chart import PieChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.marker import DataPoint
    pie = PieChart()
    _clean_chart(pie, legend=None)
    pie.add_data(Reference(ws_data, min_col=val_col, min_row=first_row - 1, max_row=first_row - 1 + len(names)),
                 titles_from_data=True)
    pie.set_categories(Reference(ws_data, min_col=cat_col, min_row=first_row, max_row=first_row - 1 + len(names)))
    for k, name in enumerate(names):
        pt = DataPoint(idx=k)
        pt.graphicalProperties.solidFill = colors[k]
        pt.graphicalProperties.line.solidFill = "FFFFFF"
        pie.series[0].dPt.append(pt)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showCatName = pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = pie.dataLabels.showSerName = pie.dataLabels.showLegendKey = False
    pie.dataLabels.showLeaderLines = True
    pie.dataLabels.position = "bestFit"
    pie.dataLabels.separator = "\n"
    pie.dataLabels.txPr = _text_props(900, INK)
    return _no_auto_title(pie)


def _head_row(ws, row, cols, start_col=1):
    from openpyxl.styles import PatternFill
    fill = PatternFill("solid", fgColor="DDEBF7")
    for i, h in enumerate(cols):
        c = ws.cell(row, start_col + i, h)
        c.font, c.fill = _font(10, True), fill


# ---------------------------------------------------------------- tabs

def add_tabs(wb, rows, forecast_ws, months, ie, bal, by_client, yearly_rates, names, pipeline, header):
    """Adds Goal, Income Analysis, Pipeline, Goal Data and Income Data. Returns the tab order."""
    settings = settings_values()
    goal_cfg = {r["name"]: r["value"] for r in read_config_csv("goal.csv")}
    usd, aud, jpy = (float(settings[k]) for k in ("usd_rate", "aud_rate", "jpy_rate"))
    min_share = 0.0
    year = last_complete_month(months).year
    data_month = months[-1]
    fc = f"'{forecast_ws.title}'!"
    rate = fx_rate()
    adjust = currency_adjustments(rows, usd, aud, jpy, rate)
    expected = expected_by_client_month(pipeline, months)

    tw_running, run = {}, 0.0
    for mo in months:
        inc, ex = ie.get(mo, (0.0, 0.0))
        run += inc - ex
        tw_running[mo] = run
    usd_acc = [a for a, c in CURRENCY.items() if c == "USD"]
    aud_acc = [a for a, c in CURRENCY.items() if c == "AUD"]

    def cash(mo):
        """Cash position at a month end: TWD + foreign at that year's closing rate (= Forecast column B)."""
        b, y = bal[mo], int(mo[:4])
        return (tw_running[mo] + sum(b.get(a, 0.0) for a in usd_acc) * rate("USD", y, "closing")
                + sum(b.get(a, 0.0) for a in aud_acc) * rate("AUD", y, "closing")
                + b.get("富邦日幣", 0.0) * rate("JPY", y, "closing"))

    year_months = [f"{year}-{i:02d}" for i in range(1, 13)]
    start_month = f"{year - 1}-12"
    start = cash(start_month) if start_month in bal else 0.0
    increase = float(goal_cfg["increase"])

    client_month = defaultdict(float)
    for (mo, c), cur in by_client.items():
        if mo in year_months and mo < data_month:
            client_month[(mo, c)] += _twd(cur, rate, int(mo[:4]))
    for (mo, c), v in expected.items():
        if mo in year_months:
            client_month[(mo, c)] += v
    actual_tot, forecast_tot = defaultdict(float), defaultdict(float)
    for (mo, c), v in client_month.items():
        (actual_tot if mo < data_month else forecast_tot)[c] += v
    year_tot = {c: actual_tot[c] + forecast_tot[c] for c in set(actual_tot) | set(forecast_tot)}
    shown = _groups(year_tot, min_share)
    group_of = lambda c: c if c in shown else "Others"
    group_names = shown + (["Others"] if any(c not in shown for c in year_tot) else [])
    color = {g: SERIES[i % len(SERIES)] for i, g in enumerate(shown)}
    color["Others"] = OTHERS_COLOR

    gd = goal_data_tab(wb, year, year_months, data_month, months, fc, start, increase, cash, ie, adjust,
                       client_month, group_names, group_of, year_tot, actual_tot, forecast_tot, pipeline)
    goal = goal_page(wb, year, goal_cfg, gd, group_names, color, pipeline, data_month)
    idata = income_data_tab(wb, by_client, yearly_rates, usd, aud, year, data_month, min_share)
    analysis = income_page(wb, idata)
    pipe = pipeline_tab(wb, pipeline)
    return [goal, forecast_ws, analysis, pipe, gd["ws"], idata["ws"]]


def goal_data_tab(wb, year, year_months, data_month, months, fc, start, increase, cash, ie, adjust,
                  client_month, group_names, group_of, year_tot, actual_tot, forecast_tot, pipeline):
    """All the numbers behind the Goal page. Fixed places: months rows 4-15, key numbers B19-B31,
    client groups by month rows 35-47, client table from row 52, pie groups H52.."""
    from openpyxl.styles import PatternFill
    ws = wb.create_sheet(f"Goal {year} Data")
    future_fill = PatternFill("solid", fgColor="FFF2CC")
    _heading(ws, "A1", f"Goal {year}: the numbers behind the Goal page (yellow = forecast)")
    ws["A2"] = rate_note()
    ws["A2"].font = _font(9, False, MUTED)

    _head_row(ws, 3, ["Month", "Label", "Status", "Client revenue", "Other income & FX", "Spending", "Net change",
                      "Cash position", "Target", "Ahead / behind", "% of revenue goal", "Cumulative %",
                      "Cash (actual)", "Cash (forecast)", "Expected items"])
    items_by_month = defaultdict(list)
    for it in pipeline["items"]:
        if counted_month(it):
            moved = f", moved from {it['original']}" if it["original"] and it["original"] != it["expected"] else ""
            late = f", due {it['expected']}" if it["result"].startswith("Overdue") else ""
            items_by_month[counted_month(it)].append(f"{it['client']} {it['amount']:,.0f} ({it['item']}{moved}{late})")
    last_actual_row = None
    for i, mo in enumerate(year_months):
        r = 4 + i
        actual = mo < data_month
        ws[f"A{r}"] = date(year, i + 1, 1)
        ws[f"B{r}"] = date(year, i + 1, 1).strftime("%b")
        ws[f"C{r}"] = "Actual" if actual else "Forecast"
        revenue = sum(v for (m2, _), v in client_month.items() if m2 == mo)
        ws[f"D{r}"] = round(revenue)
        if actual:
            prev = f"{year - 1}-12" if i == 0 else year_months[i - 1]
            spending = ie.get(mo, (0.0, 0.0))[1] - adjust.get(mo, 0.0)
            ws[f"F{r}"] = round(spending)
            ws[f"E{r}"] = round(cash(mo) - cash(prev) - revenue + spending)
            ws[f"H{r}"] = round(cash(mo))
            last_actual_row = r
        else:
            ws[f"E{r}"] = 0
            ws[f"F{r}"] = f"=ROUND({fc}I{forecast_row(months, mo)},0)"
            ws[f"H{r}"] = f"={start:.0f}+D{r}+E{r}-F{r}" if r == 4 else f"=H{r - 1}+D{r}+E{r}-F{r}"
            got = sum(pipeline.get("received_now", {}).values()) if mo == data_month else 0
            ws[f"O{r}"] = ((f"Received so far {got:,.0f}; " if got else "")
                           + ("; ".join(items_by_month.get(mo, [])) or "Regular income only"))
            for col in range(1, 16):
                ws.cell(r, col).fill = future_fill
        ws[f"G{r}"] = f"=D{r}+E{r}-F{r}"
        ws[f"I{r}"] = round(start + increase * (i + 1) / 12)
        ws[f"J{r}"] = f"=H{r}-I{r}"
        ws[f"K{r}"] = f"=D{r}/$B$20"
        ws[f"L{r}"] = f"=SUM(D$4:D{r})/$B$20"
        ws[f"M{r}"] = f"=H{r}" if actual else "=NA()"
        ws[f"A{r}"].number_format = "yyyy-mm"
        for col in "DEFGHIJMN":
            ws[f"{col}{r}"].number_format = TWD_FMT
        ws[f"K{r}"].number_format = ws[f"L{r}"].number_format = PCT
    for i, mo in enumerate(year_months):
        r = 4 + i
        ws[f"N{r}"] = f"=H{r}" if (mo >= data_month or r == last_actual_row) else "=NA()"
    ws["A16"] = "Year"
    ws["A16"].font = _font(10, True)
    for col in "DEFG":
        ws[f"{col}16"] = f"=SUM({col}4:{col}15)"
        ws[f"{col}16"].number_format = TWD_FMT
        ws[f"{col}16"].font = _font(10, True)

    _head_row(ws, 18, ["Key number", "Value"])
    last = last_actual_row or 4
    key = [
        ("Start (December last year)", round(start), TWD_FMT),                       # B19
        ("Revenue goal (increase + spending − other income & FX)", f"={increase:.0f}+F16-E16", TWD_FMT),  # B20
        ("Increase goal", increase, TWD_FMT),                                          # B21
        ("Goal (year end)", round(start + increase), TWD_FMT),                         # B22
        ("Last complete month", f"=A{last}", "mmm yyyy"),                              # B23
        ("Cash now", f"=H{last}", TWD_FMT),                                            # B24
        ("Target now", f"=I{last}", TWD_FMT),                                          # B25
        ("Ahead / behind now", f"=J{last}", TWD_FMT),                                  # B26
        ("Projected year end", "=H15", TWD_FMT),                                       # B27
        ("Projected % of goal", "=(H15-B19)/B21", PCT),                                # B28
        ("Client revenue so far", '=SUMIF(C4:C15,"Actual",D4:D15)', TWD_FMT),          # B29
        ("Revenue goal reached", "=B29/B20", PCT),                                     # B30
        ("Projected client revenue (year)", "=D16", TWD_FMT),                          # B31
    ]
    for k, (label, value, fmt) in enumerate(key):
        r = 19 + k
        ws[f"A{r}"], ws[f"B{r}"] = label, value
        ws[f"B{r}"].number_format = fmt

    _heading(ws, "A34", "Client revenue by month and client group (chart data)", 11)
    _head_row(ws, 35, ["Month"] + group_names)
    for i, mo in enumerate(year_months):
        r = 36 + i
        ws[f"A{r}"] = date(year, i + 1, 1).strftime("%b")
        for k, g in enumerate(group_names):
            v = sum(val for (m2, c), val in client_month.items() if m2 == mo and group_of(c) == g)
            ws.cell(r, 2 + k, round(v)).number_format = TWD_FMT

    _heading(ws, "A50", f"Client revenue {year} (actual + forecast)", 11)
    _head_row(ws, 51, ["Client", "Actual", "Forecast", "Total", "Share", "Shown as"])
    clients = sorted(year_tot, key=lambda c: -year_tot[c])
    total_all = sum(year_tot.values()) or 1.0
    for k, c in enumerate(clients):
        r = 52 + k
        ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"] = c, round(actual_tot.get(c, 0.0)), round(forecast_tot.get(c, 0.0))
        ws[f"D{r}"] = f"=B{r}+C{r}"
        ws[f"E{r}"] = year_tot[c] / total_all
        ws[f"F{r}"] = group_of(c)
        for col in "BCD":
            ws[f"{col}{r}"].number_format = TWD_FMT
        ws[f"E{r}"].number_format = PCT
    end = 52 + len(clients) - 1
    _head_row(ws, 51, ["Group", "Total", "Share"], start_col=8)
    for k, g in enumerate(group_names):
        r = 52 + k
        ws[f"H{r}"] = g
        ws[f"I{r}"] = round(sum(v for c, v in year_tot.items() if group_of(c) == g))
        ws[f"J{r}"] = f"=I{r}/SUM($I$52:$I${51 + len(group_names)})"
        ws[f"I{r}"].number_format = TWD_FMT
        ws[f"J{r}"].number_format = PCT
    ws.column_dimensions["A"].width = 24
    for col, w in zip("BCDEFGHIJKLMNO", [12, 10, 13, 12, 12, 12, 13, 12, 13, 11, 11, 12, 12, 70]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B4"
    return {"ws": ws, "group_rows": (52, 51 + len(group_names)), "last_actual_row": last_actual_row}


def goal_page(wb, year, goal_cfg, gd, group_names, color, pipeline, data_month):
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.chart.marker import DataPoint
    from openpyxl.styles import Alignment, PatternFill
    d = gd["ws"]
    D = f"'{d.title}'!"
    ws = wb.create_sheet(f"Goal {year}")
    _page(ws)
    yellow = PatternFill("solid", fgColor="FFF2CC")
    ws["B1"] = goal_cfg.get("title", "").format(year=year)
    ws["B1"].font = _font(16, True)
    ws["B2"] = f'="Actual to "&TEXT({D}B23,"mmm yyyy")&"; forecast from {data_month} (the export month). Numbers: {d.title} tab."'
    ws["B2"].font = _font(9, False, MUTED)
    ws["B3"] = rate_note(short=True)
    ws["B3"].font = _font(8, False, MUTED)
    m = '#,##0.00,,'
    _tiles(ws, 4, [
        (f"Goal for {year}", f"={D}B21", '+#,##0.00,,"M"', f'=TEXT({D}B19,"{m}")&"M → "&TEXT({D}B22,"{m}")&"M"'),
        ("Cash now", f"={D}B24", MILLIONS,
         f'=TEXT({D}B23,"mmm")&": "&TEXT({D}B24-{D}B19,"+{m};-{m}")&"M, target "&TEXT({D}B25-{D}B19,"+{m};-{m}")&"M"'),
        ("Projected year end", f"={D}B27", MILLIONS,
         f'=TEXT({D}B28,"0%")&" of goal, "&IF({D}B22>{D}B27,TEXT({D}B22-{D}B27,"{m}")&"M short","goal reached")'),
        ("Client revenue so far", f"={D}B29", MILLIONS,
         f'=TEXT({D}B30,"0%")&" of the "&TEXT({D}B20,"{m}")&"M revenue goal"'),
    ])

    _heading(ws, "B8", "Cash position vs target path")
    line = _clean_chart(LineChart())
    for col_idx, hex_, dash, width, marker in ((13, "257DE0", None, 28575, True), (14, "257DE0", "sysDot", 28575, True),
                                               (9, "888780", "dash", 19050, False)):
        line.add_data(Reference(d, min_col=col_idx, min_row=3, max_row=15), titles_from_data=True)
        s = line.series[-1]
        s.graphicalProperties.line.solidFill = hex_
        s.graphicalProperties.line.width = width
        if dash:
            s.graphicalProperties.line.dashStyle = dash
        s.smooth = False
        if marker:
            s.marker.symbol, s.marker.size = "circle", 5
            s.marker.graphicalProperties.solidFill = hex_
            s.marker.graphicalProperties.line.solidFill = hex_
        else:
            s.marker.symbol = "none"
    line.set_categories(Reference(d, min_col=2, min_row=4, max_row=15))
    line.y_axis.number_format = '#,##0.0,,"M"'
    line.display_blanks = "gap"
    lows = [d[f"H{r}"].value for r in range(4, 16) if isinstance(d[f"H{r}"].value, (int, float))]
    lows += [d[f"I4"].value]
    line.y_axis.scaling.min = max(0, (min(lows) * 0.85) // 1_000_000 * 1_000_000)
    _size(line, 12, 15)
    ws.add_chart(_no_auto_title(line), "B9")

    _heading(ws, "B25", "Client revenue by month (lighter = forecast)")
    bar = _clean_chart(BarChart())
    bar.type, bar.grouping, bar.overlap, bar.gapWidth = "col", "stacked", 100, 50
    forecast_idx = [k for k in range(12) if d[f"C{4 + k}"].value == "Forecast"]
    for k, grp in enumerate(group_names):
        bar.add_data(Reference(d, min_col=2 + k, min_row=35, max_row=47), titles_from_data=True)
        s = bar.series[-1]
        s.graphicalProperties.solidFill = color[grp]
        s.graphicalProperties.line.solidFill = "FFFFFF"
        for idx in forecast_idx:
            pt = DataPoint(idx=idx)
            pt.graphicalProperties.solidFill = _lighter(color[grp])
            pt.graphicalProperties.line.solidFill = "FFFFFF"
            s.dPt.append(pt)
    bar.set_categories(Reference(d, min_col=1, min_row=36, max_row=47))
    bar.y_axis.number_format = '#,##0.0,,"M"'
    _size(bar, 12, 15)
    ws.add_chart(_no_auto_title(bar), "B26")
    rows_def = [("", "B", None), ("Client revenue", "D", MILLIONS), ("% of revenue goal", "K", "0%"),
                ("Cumulative %", "L", "0%")]
    for j, (label, src, fmt) in enumerate(rows_def):
        r = 42 + j
        ws[f"A{r}"] = label
        ws[f"A{r}"].font = _font(9, True, MUTED)
        for k in range(12):
            c = ws.cell(r, 2 + k, f"={D}{src}{4 + k}")
            c.font = _font(9, j == 0, MUTED if j == 0 else INK)
            c.alignment = Alignment(horizontal="right")
            if fmt:
                c.number_format = fmt
            if k in forecast_idx:
                c.fill = yellow

    _heading(ws, "B48", f"Client share of {year} revenue (actual + forecast)")
    r1, r2 = gd["group_rows"]
    pie = _pie(d, 9, 8, r1, group_names, [color[g] for g in group_names])
    _size(pie, 6, 17)
    ws.add_chart(pie, "B49")
    for i, h in enumerate(["Client", "Revenue", "Share"]):
        c = ws.cell(50, 9 + i, h)
        c.font = _font(9, True, MUTED)
        if i:
            c.alignment = Alignment(horizontal="right")
    for k, grp in enumerate(group_names):
        r = 51 + k
        ws[f"I{r}"] = f"={D}H{r1 + k}"
        ws[f"J{r}"] = f"={D}I{r1 + k}"
        ws[f"K{r}"] = f"={D}J{r1 + k}"
        ws[f"J{r}"].number_format, ws[f"K{r}"].number_format = TWD_FMT, "0%"
        ws[f"I{r}"].font = _font(10, True, color[grp] if grp != "Others" else MUTED)
    ws[f"I{52 + len(group_names)}"] = f"Others = the clients after the top {len(group_names) - 1}; all clients are in {d.title}."
    ws[f"I{52 + len(group_names)}"].font = _font(8, False, MUTED)

    r = 68
    _heading(ws, f"B{r}", "Expected non-regular income (from the Pipeline)")
    for i, h in enumerate(["Month", "Client", "Amount", "Item / note"]):
        ws.cell(r + 1, 2 + i, h).font = _font(9, True, MUTED)
    counted = sorted((it for it in pipeline["items"] if counted_month(it)), key=lambda it: (counted_month(it), it["client"]))
    overdue = []
    for k, it in enumerate(counted + overdue):
        rr = r + 2 + k
        moved = f" (moved from {it['original']})" if it["original"] and it["original"] != it["expected"] else ""
        ws[f"B{rr}"], ws[f"C{rr}"], ws[f"D{rr}"] = counted_month(it), it["client"], it["amount"]
        ws[f"D{rr}"].number_format = TWD_FMT
        ws[f"E{rr}"] = ((f"OVERDUE (due {it['expected']}): " if it["result"].startswith("Overdue") else "") + it["item"] + moved
                        + (f" — {it['note']}" if it["note"] else ""))
    if not counted and not overdue:
        ws[f"B{r + 2}"] = "No pipeline items: the forecast months have regular income only."
        ws[f"B{r + 2}"].font = _font(9, False, MUTED)
    ws.print_area = f"A1:M{r + 3 + len(counted) + len(overdue)}"
    _breaks(ws, 24, 46)
    return ws


def income_data_tab(wb, by_client, yearly_rates, usd, aud, year, data_month, min_share):
    """Data behind the Income Analysis page (rows 3-13) and every client for every year (row 17 on)."""
    ws = wb.create_sheet("Client Income Data")
    per = defaultdict(lambda: defaultdict(float))
    for (mo, c), cur in by_client.items():
        y = int(mo[:4])
        per[c][y] += _twd(cur, fx_rate(), y)
    years = sorted({y for v in per.values() for y in v})
    last3 = [year - 2, year - 1, year]
    tot3 = {c: sum(v.get(y, 0.0) for y in last3) for c, v in per.items()}
    tot_all = {c: sum(v.values()) for c, v in per.items()}
    clients = sorted(per, key=lambda c: (-tot3[c], -tot_all[c]))
    _heading(ws, "A1", f"Client income (勞務收入 and 銷售收入). {year} is actual to {data_month}.")
    ws["A2"] = rate_note()
    ws["A2"].font = _font(9, False, MUTED)

    _head_row(ws, 3, ["Top 10", str(last3[0]), str(last3[1]), str(last3[2]), f"{last3[0]}–{last3[2]}", "Share"])
    top10 = [c for c in clients if tot3[c] > 0][:10]
    sum3 = sum(tot3.values()) or 1.0
    for k, c in enumerate(top10):
        r = 4 + k
        ws[f"A{r}"] = c
        for i, y in enumerate(last3):
            ws.cell(r, 2 + i, round(per[c].get(y, 0.0))).number_format = TWD_FMT
        ws[f"E{r}"] = round(tot3[c])
        ws[f"F{r}"] = tot3[c] / sum3
        ws[f"E{r}"].number_format, ws[f"F{r}"].number_format = TWD_FMT, PCT

    def groups_block(col, title, totals):
        shown = _groups(totals, min_share)
        names = shown + (["Others"] if any(c not in shown and v > 0 for c, v in totals.items()) else [])
        _head_row(ws, 3, [title, "Total", "Share"], start_col=col)
        total = sum(v for v in totals.values() if v > 0) or 1.0
        for k, name in enumerate(names):
            v = totals[name] if name != "Others" else sum(v for c, v in totals.items() if c not in shown)
            ws.cell(4 + k, col, name)
            ws.cell(4 + k, col + 1, round(v)).number_format = TWD_FMT
            ws.cell(4 + k, col + 2, v / total).number_format = PCT
        return names

    g3 = groups_block(8, f"Share {last3[0]}–{last3[2]}", tot3)
    ga = groups_block(12, f"Share {years[0]}–{years[-1]}", tot_all)
    yt = {y: sum(v.get(y, 0.0) for v in per.values()) for y in years}

    hist = 17
    _heading(ws, f"A{hist - 1}", "All clients, all years", 11)
    _head_row(ws, hist, ["Client"] + [str(y) for y in years] + [f"{last3[0]}–{last3[2]}", "All time"])
    for k, c in enumerate(clients):
        r = hist + 1 + k
        ws.cell(r, 1, c)
        for i, y in enumerate(years, 2):
            v = per[c].get(y, 0.0)
            if v:
                ws.cell(r, i, round(v)).number_format = TWD_FMT
        ws.cell(r, len(years) + 2, round(tot3[c])).number_format = TWD_FMT
        ws.cell(r, len(years) + 3, round(tot_all[c])).number_format = TWD_FMT
    tr = hist + 1 + len(clients)
    ws.cell(tr, 1, "Total").font = _font(10, True)
    for i in range(2, len(years) + 4):
        col = get_col(i)
        ws.cell(tr, i, f"=SUM({col}{hist + 1}:{col}{tr - 1})").number_format = TWD_FMT
    ws.column_dimensions["A"].width = 16
    for i in range(2, len(years) + 4):
        ws.column_dimensions[get_col(i)].width = 11
    ws.freeze_panes = "B4"
    leader = (top10[0], tot3[top10[0]] / sum3) if top10 else ("", 0.0)
    return {"ws": ws, "top10": len(top10), "g3": g3, "ga": ga, "last3": last3, "years": (years[0], years[-1]),
            "year_totals": yt, "tot3": sum(tot3.values()), "leader": leader}


def income_page(wb, idata):
    from openpyxl.chart import BarChart, Reference
    from openpyxl.styles import Alignment
    d = idata["ws"]
    D = f"'{d.title}'!"
    y0, y1, y2 = idata["last3"]
    ws = wb.create_sheet(f"Client Income {y0}-{y2}")
    _page(ws)
    ws["B1"] = f"Client income, {y0}–{y2}"
    ws["B1"].font = _font(16, True)
    ws["B2"] = f"Actual client income (勞務收入 and 銷售收入); {y2} is to date. Every client and year: {d.title} tab."
    ws["B2"].font = _font(9, False, MUTED)
    ws["B3"] = rate_note(short=True)
    ws["B3"].font = _font(8, False, MUTED)
    yt = idata["year_totals"]
    leader, share = idata["leader"]
    vs = lambda a, b: f"{(yt.get(a, 0) / yt[b] - 1):+.0%} vs {b}" if yt.get(b) else ""
    _tiles(ws, 4, [
        (f"Client income {y2} (to date)", round(yt.get(y2, 0)), MILLIONS, vs(y2, y1)),
        (f"Client income {y1}", round(yt.get(y1, 0)), MILLIONS, vs(y1, y0)),
        (f"Total {y0}–{y2}", round(idata["tot3"]), MILLIONS, f"{y0}: {yt.get(y0, 0) / 1e6:,.2f}M"),
        (f"Largest client {y0}–{y2}", leader, None, f"{share:.0%} of the 3 years"),
    ])

    _heading(ws, "B8", f"Top 10 clients, {y0}–{y2}")
    bar = _clean_chart(BarChart())
    bar.type, bar.grouping, bar.gapWidth = "col", "clustered", 60
    bar.add_data(Reference(d, min_col=2, max_col=4, min_row=3, max_row=3 + idata["top10"]), titles_from_data=True)
    bar.set_categories(Reference(d, min_col=1, min_row=4, max_row=3 + idata["top10"]))
    for s, shade in zip(bar.series, YEAR_SHADES):
        s.graphicalProperties.solidFill = shade
        s.graphicalProperties.line.solidFill = shade
    bar.y_axis.number_format = '#,##0.0,,"M"'
    _size(bar, 12, 16)
    ws.add_chart(_no_auto_title(bar), "B9")

    a, b = idata["years"]
    _heading(ws, "B27", f"Client share {y0}–{y2}")
    p3 = _pie(d, 9, 8, 4, idata["g3"], [OTHERS_COLOR if n == "Others" else SERIES[k % len(SERIES)]
                                         for k, n in enumerate(idata["g3"])])
    _size(p3, 6, 17)
    ws.add_chart(p3, "B28")
    _heading(ws, "H27", f"Client share, all time ({a}–{b})")
    pa = _pie(d, 13, 12, 4, idata["ga"], [OTHERS_COLOR if n == "Others" else SERIES[k % len(SERIES)]
                                           for k, n in enumerate(idata["ga"])])
    _size(pa, 6, 17)
    ws.add_chart(pa, "H28")

    _heading(ws, "B47", "Top 10 clients (TWD)")
    heads = ["Client", str(y0), str(y1), str(y2), "3 years", "Share"]
    for i, h in enumerate(heads):
        c = ws.cell(48, 2 + i, h)
        c.font = _font(9, True, MUTED)
        if i:
            c.alignment = Alignment(horizontal="right")
    for k in range(idata["top10"]):
        r = 49 + k
        for i, src in enumerate("ABCDEF"):
            c = ws.cell(r, 2 + i, f"={D}{src}{4 + k}")
            c.number_format = "0%" if src == "F" else TWD_FMT
            c.font = _font(10, src == "A")
    ws.print_area = f"A1:M{49 + idata['top10']}"
    _breaks(ws, 25)
    return ws


def pipeline_tab(wb, pipeline):
    from openpyxl.styles import PatternFill
    ws = wb.create_sheet("Pipeline")
    warn_fill = PatternFill("solid", fgColor="FCEBEB")
    _heading(ws, "A1", f"Expected non-regular income, from {pipeline['path']} (edit that file, not this tab)", 11)
    _head_row(ws, 3, ["Client", "Item", "Amount (TWD)", "Expected month", "Originally expected", "Quote ID",
                      "Status", "In this report", "Note"])
    rank = lambda it: 0 if it["result"].startswith("Overdue") else 1 if it["result"] == "No expected month" else 2
    items = sorted(pipeline["items"], key=lambda it: (rank(it), it["expected"] or "", it["client"]))
    for k, it in enumerate(items):
        r = 4 + k
        values = [it["client"], it["item"], it["amount"], it["expected"], it["original"], it["quote"],
                  it["status"], it["result"], it["note"]]
        for i, v in enumerate(values, 1):
            c = ws.cell(r, i, v)
            if rank(it) < 2:
                c.fill = warn_fill
        ws[f"C{r}"].number_format = TWD_FMT
    if not items:
        ws["A4"] = "No pipeline items yet."
    r = 4 + max(len(items), 1) + 2
    _heading(ws, f"A{r}", "Regular monthly income (Config/goal.csv), counted in every forecast month", 10)
    for k, (client, amount) in enumerate(regular_income().items()):
        ws[f"A{r + 1 + k}"], ws[f"C{r + 1 + k}"] = client, amount
        ws[f"C{r + 1 + k}"].number_format = TWD_FMT
    for col, w in zip("ABCDEFGHI", [16, 40, 14, 14, 18, 18, 11, 24, 50]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"
    return ws
