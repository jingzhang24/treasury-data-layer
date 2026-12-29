"""Read the database and write treasury_workbook.xlsx.

Excel for Mac cannot connect to PostgreSQL, so this script carries the data across.
It only reads: it uses the read-only role, inside one read-only transaction. The
data sheets hold values. Everything calculated from them is an Excel formula.
"""

from datetime import datetime
from pathlib import Path

import psycopg
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from load_yields import DATABASE
from workbook_pivot import add_pivot

# ---- Settings you can change ----
OUTPUT = Path(__file__).parent / "treasury_workbook.xlsx"
FUNDING_PCT = 4.22          # starting value only; type a new one in the workbook
FUNDING_SOURCE = ("SOFR for December 28, 2026, from the New York Fed. "
                  "Typed in, not loaded from the database.")
BREAK_RULE = 1_000_000      # must match audit.auction_reconciliation
PRICE_TOLERANCE = 0.000001  # Treasury prints 6 decimals, per $100 of face value

# ---- Looks ----
FONT = "Arial"
INPUT_FILL = PatternFill("solid", fgColor="FFFF00")
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
BAND_FILL = PatternFill("solid", fgColor="D9E2F3")
CENTER = Alignment(horizontal="center", vertical="center")
BLUE, GREEN, GREY = "0000FF", "008000", "595959"
DATE, USD, NUM = "yyyy-mm-dd", "$#,##0;($#,##0);-", "#,##0;(#,##0);-"
USD2, PCT3, PER100 = "$#,##0.00;($#,##0.00);-", "0.000%", "0.0000;(0.0000);-"
FIRST = 5                   # first data row on every data sheet


# ---------- Reading ----------

QUERIES = {
    "rec": """
        SELECT TO_CHAR(r.statement_date, 'FMMon YYYY'), r.statement_date, r.cusip,
               r.issue_date, EXTRACT(YEAR FROM r.issue_date)::INT,
               COALESCE(ROUND(a.term_months / 12.0), 0)::INT,
               r.total_awarded_usd, r.issued_usd, r.difference_usd,
               ABS(r.difference_usd), (r.result <> 'match')::INT, r.result
        FROM audit.auction_reconciliation AS r
        LEFT JOIN clean.auction AS a ON a.cusip = r.cusip
                                    AND a.issue_date = r.issue_date
        ORDER BY r.statement_date, r.issue_date, r.cusip""",
    "yields": """
        SELECT obs_date,
               MAX(value) FILTER (WHERE series_id = 'UST_2Y'),
               MAX(value) FILTER (WHERE series_id = 'UST_3Y'),
               MAX(value) FILTER (WHERE series_id = 'UST_5Y'),
               MAX(value) FILTER (WHERE series_id = 'UST_7Y'),
               MAX(value) FILTER (WHERE series_id = 'UST_10Y')
        FROM clean.rate_latest GROUP BY obs_date ORDER BY obs_date""",
    "notes": """
        SELECT s.cusip, s.original_term_months / 12, s.coupon_pct,
               MIN(a.issue_date), s.maturity_date
        FROM clean.security AS s
        JOIN clean.auction AS a ON a.cusip = s.cusip
        WHERE s.maturity_date > (SELECT MAX(obs_date) FROM clean.rate_latest)
        GROUP BY s.cusip ORDER BY s.maturity_date, s.cusip""",
    "auctions": """
        SELECT a.cusip, a.auction_date, a.issue_date, s.maturity_date,
               ROUND(a.term_months / 12.0)::INT, s.coupon_pct, a.high_yield_pct,
               a.total_awarded_usd, p.price_per_100
        FROM clean.auction AS a
        JOIN clean.security AS s ON s.cusip = a.cusip
        LEFT JOIN clean.auction_price AS p ON p.cusip = a.cusip
                                          AND p.issue_date = a.issue_date
        ORDER BY a.issue_date, a.cusip""",
    "checks": """
        SELECT DISTINCT ON (c.check_name) c.check_name, c.ran_at::TIMESTAMP(0),
               c.rows_checked, c.problems_found,
               (SELECT COUNT(*) FROM audit.exception_status AS e
                WHERE e.check_name = c.check_name AND e.status = 'open'),
               (SELECT COUNT(*) FROM audit.exception_status AS e
                WHERE e.check_name = c.check_name AND e.status = 'investigating')
        FROM audit.check_run AS c
        ORDER BY c.check_name, c.check_run_id DESC""",
}

# Totals the database works out itself. The Controls sheet compares them with
# what Excel adds up from the copied rows.
TOTALS = {
    "rec_lines": "SELECT COUNT(*) FROM audit.auction_reconciliation",
    "rec_auction": "SELECT SUM(total_awarded_usd) FROM audit.auction_reconciliation",
    "rec_stated": "SELECT SUM(issued_usd) FROM audit.auction_reconciliation",
    "rec_net": "SELECT SUM(difference_usd) FROM audit.auction_reconciliation",
    "rec_distinct": """SELECT COUNT(DISTINCT (cusip, issue_date))
                       FROM audit.auction_reconciliation""",
    "rec_distinct_breaks": """SELECT COUNT(DISTINCT (cusip, issue_date))
                              FROM audit.auction_reconciliation
                              WHERE result <> 'match'""",
    "yield_count": "SELECT COUNT(*) FROM clean.rate_latest",
    "yield_sum": "SELECT SUM(value) FROM clean.rate_latest",
    "yield_last": "SELECT MAX(obs_date) FROM clean.rate_latest",
    "note_count": """SELECT COUNT(*) FROM clean.security WHERE maturity_date >
                     (SELECT MAX(obs_date) FROM clean.rate_latest)""",
    "note_coupons": """SELECT SUM(coupon_pct) FROM clean.security WHERE maturity_date >
                       (SELECT MAX(obs_date) FROM clean.rate_latest)""",
    "auction_count": "SELECT COUNT(*) FROM clean.auction",
    "auction_sum": "SELECT SUM(total_awarded_usd) FROM clean.auction",
    "failed_files": """SELECT COUNT(*) FROM (
                           SELECT DISTINCT ON (source_url) status
                           FROM audit.load_log ORDER BY source_url, load_id DESC
                       ) AS newest WHERE status <> 'ok'""",
    "loads_after_check": """SELECT COUNT(*) FROM audit.load_log WHERE started_at >
                            (SELECT MAX(ran_at) FROM audit.check_run)""",
    "next_open_day": """SELECT MIN(calendar_date) FROM clean.market_calendar
                        WHERE is_open AND calendar_date >
                              (SELECT MAX(obs_date) FROM clean.rate_latest)""",
}


def read_database():
    with psycopg.connect(DATABASE) as conn:
        # One snapshot: every query sees the database at the same moment.
        conn.execute("SET TRANSACTION ISOLATION LEVEL REPEATABLE READ, READ ONLY")
        conn.execute("SET LOCAL ROLE treasury_reader")
        data = {name: conn.execute(sql).fetchall() for name, sql in QUERIES.items()}
        totals = {name: conn.execute(sql).fetchone()[0] for name, sql in TOTALS.items()}
        breaks = conn.execute(
            """SELECT TO_CHAR(statement_date, 'FMMon YYYY'),
                      COUNT(*) FILTER (WHERE result <> 'match')
               FROM audit.auction_reconciliation
               GROUP BY statement_date ORDER BY statement_date""").fetchall()
    if totals["next_open_day"] is None:
        raise SystemExit("The market calendar has no open day after the last yield. "
                         "Add the next year to clean.market_calendar first.")
    return data, totals, breaks


# ---------- Small writing helpers ----------

def put(ws, ref, value, fmt=None, bold=False, color="000000", fill=None, wrap=False,
        size=10):
    cell = ws[ref]
    cell.value = value
    cell.font = Font(name=FONT, size=size, bold=bold, color=color)
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(vertical="center")
    if wrap and value:
        cell.alignment = Alignment(wrap_text=True, vertical="center", indent=1)
        width = ws.column_dimensions[cell.column_letter].width
        lines = -(-len(str(value)) // int(width))   # rounded up
        ws.row_dimensions[cell.row].height = max(
            ws.row_dimensions[cell.row].height or 15, 13.5 * lines + 2)
    return cell


def title(ws, text, subtitle):
    ws.sheet_view.showGridLines = False
    put(ws, "A1", text, bold=True, size=14)
    put(ws, "A2", subtitle, color=GREY)


def header(ws, row, names, first_col=1):
    for i, name in enumerate(names):
        cell = put(ws, f"{get_column_letter(first_col + i)}{row}", name,
                   bold=True, color="FFFFFF", fill=HEAD_FILL)
        cell.alignment = Alignment(wrap_text=True, vertical="center",
                                   horizontal="left" if i == 0 else "center")


def coupon_dates(day, maturity):
    """Excel formulas (no equals sign): last coupon date on or before day, and the next.

    COUPPCD and COUPNCD do this in Excel, but Google Sheets gets them wrong for notes
    that mature at a month-end: it pays on March 30, not March 31. So count back
    from maturity in steps of 6 months, and stay on month-ends if maturity is one.
    """
    def back(steps):
        return (f"IF(DAY({maturity}+1)=1,EOMONTH({maturity},-6*({steps})),"
                f"EDATE({maturity},-6*({steps})))")
    k = (f"INT(((YEAR({maturity})-YEAR({day}))*12+MONTH({maturity})-MONTH({day}))/6)")
    return (f"IF({back(k)}>{day},{back(k + '+1')},{back(k)})",
            f"IF({back(k)}>{day},{back(k)},{back(k + '-1')})")


def coupons_left(following, maturity):
    return (f"((YEAR({maturity})-YEAR({following}))*12"
            f"+MONTH({maturity})-MONTH({following}))/6+1")


def clean_price(coupon, rate, left, passed):
    """Excel formula (no equals sign): price per $100, without accrued interest.

    PV values the coupons and the final $100 on the last coupon date. That value then
    grows at the yield for the part of the period that has passed. In a note's last
    period the market uses simple interest. This equals Excel's PRICE function, which
    is not used because Google Sheets gets it slightly wrong for month-end notes.
    """
    pay = f"100*{coupon}/2"
    return (f"(IF({left}=1,(100+{pay})/(1+(1-{passed})*({rate})/2),"
            f"PV(({rate})/2,{left},-{pay},-100)*(1+({rate})/2)^({passed}))-{pay}*({passed}))")


def section(ws, row, text, last_col):
    for col in range(1, last_col + 1):
        ws.cell(row, col).fill = BAND_FILL
    put(ws, f"A{row}", text, bold=True, fill=BAND_FILL)


def widths(ws, sizes):
    for i, size in enumerate(sizes, 1):
        ws.column_dimensions[get_column_letter(i)].width = size


def data_sheet(wb, name, subtitle, columns, rows):
    """Write database rows as plain values. Returns the sheet and its last row."""
    ws = wb.create_sheet(name)
    title(ws, name, subtitle)
    header(ws, FIRST - 1, [c[0] for c in columns])
    font = Font(name=FONT, size=10)
    for r, row in enumerate(rows, FIRST):
        for c, value in enumerate(row, 1):
            if hasattr(value, "as_tuple"):          # Decimal to an Excel number
                value = float(value)
            cell = ws.cell(r, c, value)
            cell.font = font
            if isinstance(value, str):
                cell.alignment = CENTER
            if columns[c - 1][1]:
                cell.number_format = columns[c - 1][1]
    widths(ws, [c[2] for c in columns])
    ws.freeze_panes = ws.cell(FIRST, 1)
    last = FIRST + len(rows) - 1
    ws.auto_filter.ref = f"A{FIRST - 1}:{get_column_letter(len(columns))}{last}"
    return ws, last


def status_colours(ws, area):
    for word, colour in (("PASS", "C6EFCE"), ("REVIEW", "FFEB9C"), ("FAIL", "FFC7CE")):
        ws.conditional_formatting.add(area, CellIsRule(
            operator="equal", formula=[f'"{word}"'],
            fill=PatternFill("solid", bgColor=colour)))


# ---------- Data sheets ----------

def write_data(wb, data):
    last = {}
    rec, last["rec"] = data_sheet(
        wb, "Rec Data",
        "One row per note line per debt statement. Columns A to L are from the "
        "database; M to P are worked out again in Excel.",
        [("Statement", None, 11), ("Statement date", DATE, 12), ("CUSIP", None, 12),
         ("Issue date", DATE, 12), ("Issue year", "0", 8), ("Term (years)", "0", 8),
         ("Auction amount ($)", USD, 18), ("Statement amount ($)", USD, 18),
         ("Difference ($)", USD, 16), ("Gap size ($)", USD, 16), ("Break", "0", 8),
         ("Result", None, 10)], data["rec"])
    header(rec, FIRST - 1, ["Excel: difference ($)", "Excel: result",
                            "Excel: first time listed", "Excel: first break"], 13)
    n = last["rec"]
    for r in range(FIRST, n + 1):
        put(rec, f"M{r}", f'=IF(OR(G{r}="",H{r}=""),"",H{r}-G{r})', USD)
        put(rec, f"N{r}", f'=IF(G{r}="","not in auctions",IF(H{r}="","not in statement",'
                          f'IF(ABS(M{r})<BreakRule,"match","break")))')
        put(rec, f"O{r}", f"=IF(COUNTIFS(C${FIRST}:C{r},C{r},D${FIRST}:D{r},D{r})=1,1,0)", "0")
        put(rec, f"P{r}", f'=IF(N{r}="match",0,IF(COUNTIFS(C${FIRST}:C{r},C{r},'
                          f'D${FIRST}:D{r},D{r},N${FIRST}:N{r},"<>match")=1,1,0))', "0")
    for col, size in zip("MNOP", (16, 12, 12, 12)):
        rec.column_dimensions[col].width = size

    _, last["yields"] = data_sheet(
        wb, "Yield Data", "Treasury daily par yields, in percent (5.07 means 5.07%).",
        [("Date", DATE, 12)] + [(f"{y}-year", "0.00", 10) for y in (2, 3, 5, 7, 10)],
        data["yields"])
    _, last["notes"] = data_sheet(
        wb, "Note Data", "Every nominal note not yet repaid. Coupon in percent.",
        [("CUSIP", None, 12), ("Original term (years)", "0", 12), ("Coupon (%)", "0.000", 10),
         ("First issued", DATE, 12), ("Matures", DATE, 12)], data["notes"])
    auc, last["auctions"] = data_sheet(
        wb, "Auction Data",
        "Every auction, with Treasury's published price beside the price Excel gets "
        "from the auction yield.",
        [("CUSIP", None, 12), ("Auction date", DATE, 12), ("Issue date", DATE, 12),
         ("Matures", DATE, 12), ("Term (years)", "0", 8), ("Coupon (%)", "0.000", 10),
         ("Auction yield (%)", "0.000", 10), ("Awarded ($)", USD, 18),
         ("Treasury price", "0.000000", 13)], data["auctions"])
    # The market compounds interest over the part of a coupon period before the next
    # coupon. Treasury uses simple interest for that part (31 CFR 356, Appendix B).
    # Column O swaps one for the other, so the prices can be compared exactly.
    header(auc, FIRST - 1, ["PRICE function", "Last coupon date", "Next coupon date",
                            "Coupons left", "Our price", "Price, Treasury's method", "Gap to Treasury"], 10)
    for r in range(FIRST, last["auctions"] + 1):
        previous, following = coupon_dates(f"C{r}", f"D{r}")
        passed = f"(C{r}-K{r})/(L{r}-K{r})"             # part of the coupon period gone
        put(auc, f"J{r}", f"=PRICE(C{r},D{r},F{r}/100,G{r}/100,100,2,1)", "0.000000")
        put(auc, f"K{r}", f"={previous}", DATE)
        put(auc, f"L{r}", f"={following}", DATE)
        put(auc, f"M{r}", f"={coupons_left(f'L{r}', f'D{r}')}", "0")
        put(auc, f"N{r}", "=" + clean_price(f"F{r}/100", f"G{r}/100", f"M{r}", passed), "0.000000")
        put(auc, f"O{r}", f"=(N{r}+F{r}/2*{passed})*(1+G{r}/200)^(1-{passed})"
                          f"/(1+(1-{passed})*G{r}/200)-F{r}/2*{passed}", "0.000000")
        put(auc, f"P{r}", f'=IF(I{r}="","",ABS(O{r}-I{r}))', "0.0000000")
    for letter in "JKLMNOP":
        auc.column_dimensions[letter].width = 14
    return last


# ---------- Reconciliation summary ----------

def write_summary(ws, data, last):
    title(ws, "Reconciliation summary",
          "Auctions against the debt statement, counted with COUNTIFS. "
          "The same note can be on several statements, so rows overlap. "
          "6-year and 9-year are old 10-year notes sold again later.")
    put(ws, "A4", "Break threshold ($)", bold=True)
    put(ws, "B4", BREAK_RULE, USD, color=BLUE, fill=INPUT_FILL)
    put(ws, "C4", "Change this to see how the breaks depend on the threshold. "
                  "The database uses $1,000,000.", color=GREY)

    statements = list(dict.fromkeys(row[0] for row in data["rec"]))
    terms = sorted({row[5] for row in data["rec"]})
    end = last["rec"]

    def col(letter):
        return f"'Rec Data'!${letter}${FIRST}:${letter}${end}"

    def grid(top, heading, formula, total, fmt):
        section(ws, top, heading, len(terms) + 2)
        header(ws, top + 1, ["Statement"] + [f"{t}-year" for t in terms] + ["All"])
        for i, name in enumerate(statements + ["All statements"]):
            r = top + 2 + i
            is_total = name == "All statements"
            put(ws, f"A{r}", name, bold=is_total)
            for j in range(len(terms) + 1):
                letter = get_column_letter(j + 2)
                put(ws, f"{letter}{r}",
                    formula(r, j, letter) if not is_total and j < len(terms)
                    else total(r, letter, top + 2, is_total),
                    fmt, bold=is_total or j == len(terms))
        return top + 2

    last_term = get_column_letter(len(terms) + 1)

    def add_up(r, letter, first, is_total):
        if is_total:
            return f"=SUM({letter}{first}:{letter}{r - 1})"
        return f"=SUM(B{r}:{last_term}{r})"

    height = len(statements) + 4
    lines = grid(6, "Lines compared", lambda r, j, _:
                 f"=COUNTIFS({col('A')},$A{r},{col('F')},{terms[j]})", add_up, NUM)
    breaks = grid(6 + height, "Breaks at this threshold", lambda r, j, _:
                  f"=COUNTIFS({col('A')},$A{r},{col('F')},{terms[j]},"
                  f"{col('J')},\">=\"&$B$4)", add_up, NUM)

    def share(r, letter):
        i = r - (6 + 2 * height + 2)
        return (f'=IF({letter}{lines + i}=0,"",'
                f"{letter}{breaks + i}/{letter}{lines + i})")
    grid(6 + 2 * height, "Share of lines that break", lambda r, j, letter: share(r, letter),
         lambda r, letter, first, is_total: share(r, letter), "0.0%")
    grid(6 + 3 * height, "Total gap size, ignoring direction ($)", lambda r, j, _:
         f"=SUMIFS({col('J')},{col('A')},$A{r},{col('F')},{terms[j]})", add_up, USD)
    widths(ws, [22] + [15] * (len(terms) + 1))
    ws.freeze_panes = "B4"


# ---------- Calculator ----------

def write_calculator(wb, ws, data, totals, last):
    title(ws, "Carry and DV01 calculator",
          "Pick a note and change the yellow cells. Everything else is a formula.")
    widths(ws, [32, 17, 17, 66, 3, 13, 13, 13, 13, 13, 13, 13])

    # Named cells make formulas readable. A name must not look like a cell address:
    # DV01 would be column DV, row 1, so it is called NoteDV01.
    def name(label, ref):
        wb.defined_names[label] = DefinedName(label, attr_text=f"Calculator!${ref[0]}${ref[1:]}")

    def line(r, label, value, fmt, note="", names=None, given=False, color="000000"):
        put(ws, f"A{r}", label)
        put(ws, f"B{r}", value, fmt, color=BLUE if given else color,
            fill=INPUT_FILL if given else None).alignment = Alignment(horizontal="right", vertical="center")
        put(ws, f"D{r}", note, color=GREY, wrap=True)
        if names:
            name(names, f"B{r}")

    # The newest 10-year note already issued by the settlement date.
    settle = totals["next_open_day"]
    start_note = max((n for n in data["notes"] if n[1] == 10 and n[3] <= settle),
                     key=lambda n: n[4])[0]
    note_cells = f"'Note Data'!$A${FIRST}:$A${last['notes']}"
    yield_dates = f"'Yield Data'!$A${FIRST}:$A${last['yields']}"

    def look_up(letter):
        return (f"=INDEX('Note Data'!${letter}${FIRST}:${letter}${last['notes']},"
                f"MATCH(Cusip,{note_cells},0))")

    section(ws, 4, "1. Your inputs", 4)
    line(5, "Note (CUSIP)", start_note, None, "Choose from the list, or paste one from Note Data.",
         "Cusip", True)
    line(6, "Face value ($)", 1_000_000, USD, "The amount repaid at maturity.", "Face", True)
    line(7, "Yield curve date", totals["yield_last"], DATE,
         "Any trading day in Yield Data. If you change it, change the settlement date too.",
         "CurveDate", True)
    line(8, "Settlement date", settle, DATE,
         "When you pay for the note. Normally the next trading day.", "Settle", True)
    line(9, "Your own yield (optional)", None, PCT3,
         "Leave empty to use the yield from the curve. Type a quote here if you have one.",
         "OwnYield", True)
    line(10, "Funding rate (repo)", FUNDING_PCT / 100, PCT3,
         "Cost of borrowing to hold the note. Starts at " + FUNDING_SOURCE, "Funding", True)
    line(11, "Holding period (days)", 90, "0", "From 1 to 180 days.", "HoldDays", True)
    line(12, "Input check",
         f'=IF(ISNA(MATCH(Cusip,{note_cells},0)),"CUSIP not found",'
         f'IF(ISNA(MATCH(CurveDate,{yield_dates},0)),"No curve that day",'
         'IF(OR(Settle<FirstIssued,Settle>=Maturity),"Note not live then",'
         'IF(OR(Settle<CurveDate,Settle>CurveDate+7),"Dates do not fit",'
         'IF(OR(HoldDays<1,HoldDays>180,HoldDays<>INT(HoldDays)),"Days: 1 to 180",'
         'IF(EndDate>=Maturity,"Matures too soon",'
         'IF(NOT(ISNUMBER(NoteYield)),"Type a yield","OK")))))))', None,
         "Must say OK before you use any result below.", "InputCheck")
    ws["B12"].font = Font(name=FONT, size=10, bold=True)

    section(ws, 14, "2. The note", 4)
    line(15, "Coupon", look_up("C") + "/100", PCT3, "Interest paid per year.", "Coupon", color=GREEN)
    line(16, "Maturity date", look_up("E"), DATE, "", "Maturity", color=GREEN)
    line(17, "First issued", look_up("D"), DATE, "", "FirstIssued", color=GREEN)
    line(18, "Years left", "=(Maturity-Settle)/365.25", "0.00", "", "YearsLeft")
    line(19, "Yield from the curve", "=" + curve_yield("YearsLeft"), PCT3,
         "A straight line between the two nearest maturities in the table on the right. "
         "Not available below 1.75 years, because the database starts at the 2-year yield.",
         "CurveYield")
    line(20, "Yield used", "=IF(ISNUMBER(OwnYield),OwnYield,CurveYield)", PCT3,
         "Your own yield if you typed one.", "NoteYield")

    def now(rate):
        return clean_price("Coupon", rate, "CouponsLeft", "(Accrued/(100*Coupon/2))")

    def at_end(rate):
        return clean_price("Coupon", rate, "EndLeft", "(EndAccrued/(100*Coupon/2))")

    last_coupon, next_coupon = coupon_dates("Settle", "Maturity")
    section(ws, 22, "3. Price today", 4)
    line(23, "Last coupon date", "=" + last_coupon, DATE, "", "LastCoupon")
    line(24, "Next coupon date", "=" + next_coupon, DATE, "", "NextCoupon")
    line(25, "Clean price (per $100)", "=" + now("NoteYield"), "0.0000",
         "The quoted price, without interest built up since the last coupon.", "CleanPrice")
    line(26, "Accrued interest (per $100)",
         "=100*Coupon/2*(Settle-LastCoupon)/(NextCoupon-LastCoupon)", "0.0000",
         "Half the yearly coupon, times the part of the 6 months that has passed.", "Accrued")
    line(27, "Full price (per $100)", "=CleanPrice+Accrued", "0.0000",
         "What you actually pay, also called the dirty price.", "FullPrice")
    line(28, "Cost of the position ($)", "=Face*FullPrice/100", USD, "", "Cost")

    line(29, "Coupons left", "=" + coupons_left("NextCoupon", "Maturity"), "0", "", "CouponsLeft")
    section(ws, 30, "4. Risk", 4)
    line(31, "DV01 ($)",
         "=Face/100*(" + now("NoteYield-0.0001") + "-"
         + now("NoteYield+0.0001") + ")/2", USD2,
         "Dollars gained or lost when the yield moves 1 basis point (0.01%). Found by "
         "repricing 1 basis point lower and higher, and halving the gap.", "NoteDV01")
    line(32, "Modified duration (years)", "=NoteDV01/(Cost*0.0001)", "0.00",
         "Percent price change for a 1 percentage point change in yield. The same risk "
         "as DV01, without the position size.")

    section(ws, 34, "5. Carry and roll-down over the holding period", 4)
    header(ws, 35, ["If the yield curve does not change", "Per $100", "Your position ($)", "What it is"])

    def piece(r, label, formula, note, names=None, bold=False):
        put(ws, f"A{r}", label, bold=bold)
        put(ws, f"B{r}", formula, PER100, bold=bold)
        put(ws, f"C{r}", f'=IF(ISNUMBER(B{r}),B{r}*Face/100,"n/a")', USD, bold=bold)
        put(ws, f"D{r}", note, color=GREY, wrap=True)
        for column in "BC":
            ws[f"{column}{r}"].alignment = Alignment(horizontal="right", vertical="center")
        if names:
            name(names, f"B{r}")

    piece(36, "Coupon income", "=EndAccrued+CouponPaid-Accrued",
          "Interest earned: accrued at the end, plus any coupon paid, minus accrued at the start.",
          "Income")
    piece(37, "Funding cost",
          "=-(FullPrice*Funding*HoldDays/360-CouponPaid*Funding*(EndDate-NextCoupon)/360)",
          "Interest on the money borrowed, on a 360-day year as repo is quoted. A coupon "
          "paid on the way reduces the loan.", "FundingCost")
    piece(38, "Carry", "=Income+FundingCost", "Income minus funding cost.", "Carry", True)
    piece(39, "Pull to par", "=" + at_end("NoteYield") + "-CleanPrice",
          "The price drifts toward 100 as maturity gets closer, even at the same yield.", "PullToPar")
    piece(40, "Roll-down",
          '=IF(ISNUMBER(EndYield),' + at_end("EndYield") + "-" + at_end("NoteYield") + ',"n/a")',
          "The note gets shorter and takes the yield of a shorter maturity. n/a if it "
          "falls below 2 years, where the database has no yields.", "RollDown")
    piece(41, "Total", "=Carry+PullToPar+N(RollDown)", "Leaves out roll-down when it is n/a.",
          "Total", True)
    line(42, "Break-even rise in yield (bp)", "=Total*Face/100/EndDV01", "0.0",
         "How far yields could rise by the end date before the total gain is gone. "
         "An estimate, using the DV01 on the end date.")

    end_last, end_next = coupon_dates("EndDate", "Maturity")
    section(ws, 44, "Working cells for section 5", 4)
    line(45, "End date", "=Settle+HoldDays", DATE, "", "EndDate")
    line(46, "Coupon paid on the way (per $100)", "=IF(NextCoupon<=EndDate,100*Coupon/2,0)",
         PER100, "", "CouponPaid")
    line(47, "Accrued interest on end date",
         "=100*Coupon/2*(EndDate-EndLast)/(EndNext-EndLast)", PER100, "", "EndAccrued")
    line(48, "Yield after rolling down",
         '=IF(AND(ISNUMBER(CurveYield),(Maturity-EndDate)/365.25>=2),'
         'NoteYield+' + curve_yield("((Maturity-EndDate)/365.25)") + '-CurveYield,"n/a")', PCT3,
         "The yield used, plus the change along the curve.", "EndYield")
    line(49, "DV01 on end date ($)",
         "=Face/100*(" + at_end("NoteYield-0.0001") + "-"
         + at_end("NoteYield+0.0001") + ")/2", USD2, "", "EndDV01")
    line(50, "Total, worked out a second way",
         "=" + at_end("IF(ISNUMBER(EndYield),EndYield,NoteYield)")
         + "+EndAccrued+CouponPaid-FullPrice+FundingCost", PER100,
         "Value at the end, minus cost, minus funding. Controls checks it equals the total above.",
         "TotalAgain")

    line(51, "Last coupon date before end date", "=" + end_last, DATE, "", "EndLast")
    line(52, "Next coupon date after end date", "=" + end_next, DATE, "", "EndNext")
    line(53, "Coupons left on end date", "=" + coupons_left("EndNext", "Maturity"), "0", "", "EndLeft")

    # Curve and comparison table, on the right.
    put(ws, "F4", "Yield curve on the chosen date", bold=True)
    header(ws, 5, ["Years", "Par yield"], 6)
    years = (2, 3, 5, 7, 10)
    for i, y in enumerate(years):
        put(ws, f"F{6 + i}", y, "0")
        put(ws, f"G{6 + i}", f"=INDEX('Yield Data'!${'BCDEF'[i]}${FIRST}:${'BCDEF'[i]}${last['yields']},"
                             f"MATCH(CurveDate,{yield_dates},0))/100", PCT3, color=GREEN)

    put(ws, "F14", "The five maturities side by side, per $1 million", bold=True)
    put(ws, "F15", "New notes priced at 100, with your funding rate and holding period", color=GREY)
    header(ws, 16, ["Years", "Par yield", "DV01 ($)", "Carry ($)", "Roll-down ($)", "Total ($)",
                    "Break-even (bp)"], 6)
    for i, y in enumerate(years):
        r = 17 + i
        held = "(HoldDays/(EDATE(Settle,6)-Settle))"     # part of the first coupon period

        def par_note(rate, passed):
            return clean_price(f"G{r}", rate, 2 * y, passed)

        put(ws, f"F{r}", y, "0")
        put(ws, f"G{r}", f"=G{6 + i}", PCT3)
        put(ws, f"H{r}", f"=10000*({par_note(f'G{r}-0.0001', 0)}"
                         f"-{par_note(f'G{r}+0.0001', 0)})/2", USD2)
        put(ws, f"I{r}", f"=1000000*(G{r}/2*HoldDays/(EDATE(Settle,6)-Settle)"
                         "-Funding*HoldDays/360)", USD)
        put(ws, f"J{r}", '="n/a"' if y == 2 else
            "=10000*(" + par_note(curve_yield(f"({y}-HoldDays/365.25)"), held)
            + f"-{par_note(f'G{r}', held)})", USD)
        ws[f"J{r}"].alignment = Alignment(horizontal="right", vertical="center")
        put(ws, f"K{r}", f"=I{r}+N(J{r})", USD)
        put(ws, f"L{r}", f"=K{r}/H{r}", "0.0")
    put(ws, "F22", "Break-even uses today's DV01. The 2-year total has no roll-down.", color=GREY)

    put(ws, "F30", "What if the yield jumps today? (your position)", bold=True)
    header(ws, 31, ["Move (bp)", "DV01 estimate ($)", "Full reprice ($)", "Gap ($)"], 6)
    for i, move in enumerate((-100, -50, -25, 25, 50, 100)):
        r = 32 + i
        put(ws, f"F{r}", move, "+0;-0", color=BLUE)
        put(ws, f"G{r}", f"=-NoteDV01*F{r}", USD)
        put(ws, f"H{r}", f"=Face/100*({now(f'NoteYield+F{r}/10000')}"
                         "-CleanPrice)", USD)
        put(ws, f"I{r}", f"=H{r}-G{r}", USD)
    put(ws, "F38", "The gap is convexity: DV01 itself changes as yields move.", color=GREY)

    for ref, rule in {
        "B5": DataValidation(type="list", formula1=note_cells),
        "B6": DataValidation(type="decimal", operator="greaterThan", formula1="0"),
        "B9": DataValidation(type="decimal", operator="between", formula1="-0.02",
                             formula2="0.25", allow_blank=True),
        "B10": DataValidation(type="decimal", operator="between", formula1="-0.02", formula2="0.25"),
        "B11": DataValidation(type="whole", operator="between", formula1="1", formula2="180"),
    }.items():
        rule.showErrorMessage = True
        rule.error = "Check this value. Rates are percentages, such as 4.22%."
        if ref == "B5":
            rule.error = "Choose a CUSIP from the list."
        ws.add_data_validation(rule)
        rule.add(ref)
    ws.conditional_formatting.add("B12", FormulaRule(
        formula=['$B$12<>"OK"'], fill=PatternFill("solid", bgColor="FFC7CE")))
    ws.freeze_panes = "A4"


def curve_yield(years):
    """Excel formula (no equals sign): straight-line yield at this many years."""
    x = f"MAX(2,MIN(10,{years}))"
    at = f"MIN(4,MATCH({x},$F$6:$F$10,1))"
    return (f'IF(OR({years}<1.75,{years}>10.25),"n/a",'
            f"INDEX($G$6:$G$10,{at})+({x}-INDEX($F$6:$F$10,{at}))"
            f"*(INDEX($G$6:$G$10,{at}+1)-INDEX($G$6:$G$10,{at}))"
            f"/(INDEX($F$6:$F$10,{at}+1)-INDEX($F$6:$F$10,{at})))")


# ---------- Controls ----------

def write_controls(wb, ws, data, totals, breaks, last):
    title(ws, "Controls", "Does this workbook agree with the database, and can the data be trusted?")
    widths(ws, [52, 22, 22, 16, 11, 62])
    put(ws, "A3", "Overall", bold=True, size=12)
    row = 5
    status_cells = []

    def rng(sheet, letter, key):
        return f"'{sheet}'!${letter}${FIRST}:${letter}${last[key]}"

    def compare(label, expected, formula, fmt, note="", allowed=0.005):
        nonlocal row
        if hasattr(expected, "as_tuple"):
            expected = float(expected)
        put(ws, f"A{row}", label)
        put(ws, f"B{row}", expected, fmt, color=BLUE)
        put(ws, f"C{row}", formula, fmt, color=GREEN)
        put(ws, f"D{row}", f"=C{row}-B{row}", "#,##0.00;(#,##0.00);-")
        put(ws, f"E{row}", f'=IF(ISNUMBER(D{row}),IF(ABS(D{row})<={allowed},"PASS","FAIL"),"FAIL")',
            bold=True).alignment = CENTER
        put(ws, f"F{row}", note, color=GREY, wrap=True)
        status_cells.append(row)
        row += 1

    def block(text, names):
        nonlocal row
        row += 1
        section(ws, row, text, 6)
        header(ws, row + 1, names)
        row += 2

    names = ["Control", "Database", "Workbook", "Difference", "Status", "Why it matters"]
    block("1. Did every row arrive?", names)
    compare("Reconciliation: lines", totals["rec_lines"], f"=COUNTA({rng('Rec Data', 'C', 'rec')})", NUM,
            "The database counts and adds with SQL, Excel does it again from the copied rows.")
    compare("Reconciliation: auction amounts ($)", totals["rec_auction"],
            f"=SUM({rng('Rec Data', 'G', 'rec')})", USD)
    compare("Reconciliation: statement amounts ($)", totals["rec_stated"],
            f"=SUM({rng('Rec Data', 'H', 'rec')})", USD)
    compare("Yields: number of values", totals["yield_count"],
            f"=COUNT('Yield Data'!$B${FIRST}:$F${last['yields']})", NUM)
    compare("Yields: sum of all values", totals["yield_sum"],
            f"=SUM('Yield Data'!$B${FIRST}:$F${last['yields']})", "#,##0.00",
            "The sum means nothing in itself. It changes if any yield is lost or altered.")
    compare("Yields: latest date", totals["yield_last"], f"=MAX({rng('Yield Data', 'A', 'yields')})", DATE)
    compare("Notes: number not yet repaid", totals["note_count"],
            f"=COUNTA({rng('Note Data', 'A', 'notes')})", NUM)
    compare("Notes: sum of coupons", totals["note_coupons"],
            f"=SUM({rng('Note Data', 'C', 'notes')})", "#,##0.000", allowed=0.0005)
    compare("Auctions: number", totals["auction_count"],
            f"=COUNTA({rng('Auction Data', 'A', 'auctions')})", NUM)
    compare("Auctions: total awarded ($)", totals["auction_sum"],
            f"=SUM({rng('Auction Data', 'H', 'auctions')})", USD)

    block("2. Does Excel reach the same reconciliation result?", names)
    put(ws, f"A{row}", "Break rule used in the database ($)")
    put(ws, f"B{row}", BREAK_RULE, USD, color=BLUE)
    put(ws, f"F{row}", "A gap of this size or more is a break. Do not change it here; use the "
                       "threshold on Rec Summary to experiment.", color=GREY, wrap=True)
    wb.defined_names["BreakRule"] = DefinedName("BreakRule", attr_text=f"Controls!$B${row}")
    row += 1
    for statement, count in breaks:
        compare(f"Breaks, {statement}", count,
                f"=COUNTIFS({rng('Rec Data', 'A', 'rec')},\"{statement}\","
                f"{rng('Rec Data', 'N', 'rec')},\"<>match\")", NUM)
    compare("Net difference ($)", totals["rec_net"], f"=SUM({rng('Rec Data', 'M', 'rec')})", USD)
    compare("Different auctions", totals["rec_distinct"], f"=SUM({rng('Rec Data', 'O', 'rec')})", NUM,
            "Counts an auction once even if several statements list it.")
    compare("Different auctions that break", totals["rec_distinct_breaks"],
            f"=SUM({rng('Rec Data', 'P', 'rec')})", NUM)
    compare("Lines where Excel and SQL disagree", 0,
            f"=SUMPRODUCT(--({rng('Rec Data', 'L', 'rec')}<>{rng('Rec Data', 'N', 'rec')}))", NUM,
            "Totals can agree by luck. This compares line by line.")

    block("3. Is the calculator right?", ["Control", "Expected", "Workbook", "Difference", "Status",
                                          "Why it matters"])
    prices = rng("Auction Data", "P", "auctions")
    compare("Auctions with a Treasury price to test", totals["auction_count"], f"=COUNT({prices})", NUM)
    compare("Prices that do not match Treasury's to 6 decimals", 0,
            f'=COUNTIF({prices},">{PRICE_TOLERANCE:f}")', NUM,
            "The calculator's price formula, fed the auction yield and put on Treasury's interest method, "
            "against the price Treasury published. A gap above 0.000001 per $100 fails.")
    compare("Carry pieces against a full reprice (per $100)", 0, "=TotalAgain-Total", "0.000000",
            "The total worked out two ways must agree.", 0.000001)
    for label, a, b, note in (
            ("Largest effect of the interest method (per $100)", "N", "O",
             "For information. The calculator uses the market's method, which can differ from "
             "Treasury's by this much."),
            ("Our price against the PRICE function (per $100)", "J", "N",
             "For information. Should be zero in Excel. Google Sheets' PRICE is slightly off for notes that "
             "mature at a month-end, so the calculator does not use it.")):
        put(ws, f"A{row}", label)
        put(ws, f"C{row}", f"=SUMPRODUCT(MAX(ABS({rng('Auction Data', a, 'auctions')}"
                           f"-{rng('Auction Data', b, 'auctions')})))", "0.000000", color=GREEN)
        put(ws, f"F{row}", note, color=GREY, wrap=True)
        row += 1

    block("4. What did the database's own checks find?",
          ["Check", "Last run", "Rows checked", "Problems", "Status", "Open / under investigation"])
    for check, ran_at, checked, problems, open_count, investigating in data["checks"]:
        put(ws, f"A{row}", check)
        put(ws, f"B{row}", ran_at, "yyyy-mm-dd hh:mm").alignment = Alignment(horizontal="right", vertical="center")
        put(ws, f"C{row}", checked, NUM)
        put(ws, f"D{row}", problems, NUM)
        put(ws, f"E{row}", "FAIL" if open_count else "REVIEW" if investigating else "PASS", bold=True).alignment = CENTER
        put(ws, f"F{row}", f"{open_count} open, {investigating} under investigation", color=GREY, wrap=True)
        status_cells.append(row)
        row += 1
    for label, value in (("Loads made after the last check", totals["loads_after_check"]),
                         ("Files whose newest load failed", totals["failed_files"])):
        put(ws, f"A{row}", label)
        put(ws, f"D{row}", value, NUM)
        put(ws, f"E{row}", "FAIL" if value else "PASS", bold=True).alignment = CENTER
        status_cells.append(row)
        row += 1

    area = f"E{status_cells[0]}:E{status_cells[-1]}"
    put(ws, "B3", f'=IF(COUNTIF({area},"FAIL")>0,"FAIL",'
                  f'IF(COUNTIF({area},"REVIEW")>0,"REVIEW","PASS"))', bold=True, size=12)
    put(ws, "C3", f'=COUNTIF({area},"PASS")&" pass, "&COUNTIF({area},"REVIEW")&" review, "'
                  f'&COUNTIF({area},"FAIL")&" fail"')
    put(ws, "D3", "REVIEW means known problems are logged but not yet explained.", color=GREY)
    status_colours(ws, f"E5:E{row}")
    status_colours(ws, "B3")
    ws.freeze_panes = "A4"


# ---------- Start ----------

def write_start(ws, totals):
    title(ws, "Treasury workbook", "US Treasury notes: reconciliation, carry and risk, "
                                   "built from a PostgreSQL database.")
    widths(ws, [22, 100])
    rows = [
        ("Control status", "=Controls!B3&\" (\"&Controls!C3&\")\""),
        ("Yields up to", totals["yield_last"]),
        ("Built", datetime.now().replace(second=0, microsecond=0)),
        None,
        ("Sheets", None),
        ("Controls", "Proof that the workbook matches the database, and what the data checks found."),
        ("Rec Pivot", "PivotTable: auctions against the debt statement. Drag fields, or filter by issue year."),
        ("Rec Summary", "The same reconciliation in formulas, with a break threshold you can change."),
        ("Calculator", "Price, DV01, carry and roll-down for any note not yet repaid."),
        ("Data sheets", "Rec Data, Yield Data, Note Data, Auction Data. Copied from the database. Do not edit."),
        None,
        ("Colors", None),
        ("Yellow cell", "Yours to change. Everything else is a formula or copied data."),
        ("Blue text", "A typed number or a database total."),
        ("Green text", "Taken from another sheet."),
        None,
        ("To update", "Load new data, run run_checks.py, then run build_workbook.py. It writes a new file "
                      "and keeps the old one under a dated name. Copy over any inputs you changed. "
                      "For Google Sheets, upload the new file to Drive and open it there."),
        None,
        ("Limits", None),
        ("Prices", "Model prices from Treasury's fitted par yields, not market quotes. For a real trade, "
                   "type the quoted yield."),
        ("Funding", "One rate for the whole holding period, SOFR as a stand-in. A note in high demand can "
                    "borrow more cheaply, which would raise its carry."),
        ("Curve", "Five points, 2 to 10 years, joined by straight lines. Nothing below 2 years."),
        ("Reconciliation", "The cause of the breaks is not confirmed. See reconciliation_report.md."),
    ]
    for r, item in enumerate(rows, 4):
        if item is None:
            continue
        label, text = item
        if text is None:
            section(ws, r, label, 2)
            continue
        put(ws, f"A{r}", label, bold=True)
        fmt = "yyyy-mm-dd hh:mm" if label == "Built" else DATE if label == "Yields up to" else None
        put(ws, f"B{r}", text, fmt, wrap=True).alignment = Alignment(
            horizontal="left", vertical="center", wrap_text=True)
        if label == "Yellow cell":
            ws[f"A{r}"].fill = INPUT_FILL
        elif label in ("Blue text", "Green text"):
            ws[f"A{r}"].font = Font(name=FONT, size=10, bold=True,
                                    color=BLUE if label[0] == "B" else GREEN)


def build():
    data, totals, breaks = read_database()
    wb = Workbook()
    start = wb.active
    start.title = "Start"
    controls, pivot, summary, calculator = (
        wb.create_sheet(n) for n in ("Controls", "Rec Pivot", "Rec Summary", "Calculator"))
    last = write_data(wb, data)
    write_start(start, totals)
    write_controls(wb, controls, data, totals, breaks, last)
    title(pivot, "Reconciliation pivot",
          "Click inside the table to open the field list. Each row counts lines on one statement.")
    add_pivot(pivot, wb["Rec Data"], FIRST - 1, last["rec"])
    write_summary(summary, data, last)
    write_calculator(wb, calculator, data, totals, last)
    for ws in wb:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    for name in ("Rec Data", "Yield Data", "Note Data", "Auction Data"):
        wb[name].sheet_properties.tabColor = "A6A6A6"
    wb.calculation.fullCalcOnLoad = True

    if OUTPUT.exists():                             # never overwrite your inputs
        stamp = datetime.fromtimestamp(OUTPUT.stat().st_mtime).strftime("%Y%m%d_%H%M%S")
        OUTPUT.rename(OUTPUT.with_name(f"{OUTPUT.stem}_{stamp}.xlsx"))
    wb.save(OUTPUT)
    print(f"Wrote {OUTPUT.name}: {len(data['rec'])} reconciliation lines, "
          f"{totals['yield_count']} yields, {len(data['notes'])} notes, "
          f"{len(data['auctions'])} auctions. Open it and look at Controls first.")


if __name__ == "__main__":
    build()
