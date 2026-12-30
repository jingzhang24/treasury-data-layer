"""Read the database and write Treasury_Analytics_Workbook.xlsx.

Excel for Mac cannot connect to PostgreSQL, so this script carries the data across.
It only reads: it uses the read-only role, inside one read-only transaction. The
Data tab holds the copied values. Everything worked out from them is a formula.
"""

from datetime import date, datetime
from pathlib import Path

import psycopg
from openpyxl import Workbook
from openpyxl.chart import Reference, ScatterChart, Series
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import DataTableFormula
from openpyxl.worksheet.table import Table, TableStyleInfo

from load_yields import DATABASE
from workbook_pivot import add_pivot

# ---- Settings you can change ----
OUTPUT = Path(__file__).parent / "Treasury_Analytics_Workbook.xlsx"
BREAK_LIMIT = 1_000_000     # must match audit.auction_reconciliation

# A made-up portfolio of real notes. All mature on the 15th of a month, because
# Google Sheets' PRICE is slightly off for notes that mature at a month-end.
PORTFOLIO = [("9128286B1", 2_000_000), ("912828YS3", 1_500_000),
             ("91282CAE1", 1_500_000), ("91282CCS8", 1_000_000),
             ("91282CEP2", 1_000_000), ("91282CHT1", 1_000_000),
             ("91282CLW9", 1_000_000), ("91282CPJ4", 1_000_000)]
FLOWS = {3: 2_000_000, 8: -1_000_000}       # made-up deposits, by month
SHOCKS = [-200, -150, -100, -50, 0, 50, 100, 150, 200]

# ---- Tab names ----
DATA, REC, BOND, SHOCK, RETURN, ATTR, CHECK = (
    "1. Data", "2. Reconciliation", "3. Bond calculator", "4. Rate shocks",
    "5. Returns", "6. Attribution", "7. Checks")

# ---- Looks ----
FONT = "Arial"
INPUT_FILL = PatternFill("solid", fgColor="FFFF00")
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
BAND_FILL = PatternFill("solid", fgColor="D9E2F3")
BLUE, GREY = "0000FF", "595959"
DATE, MONTH, USD = "yyyy-mm-dd", "mmm yyyy", "$#,##0;($#,##0);-"
NUM, PCT1, PCT2, PCT3 = "#,##0;(#,##0);-", "0.0%", "0.00%", "0.000%"
PRICE4, YEARS2 = "0.0000", "0.00"

CLASSES = ["Exact", "Small gap", "Statement lower", "Statement higher", "No auction"]


# ---------- Reading ----------

ROWS = {
    "auctions": """
        SELECT a.cusip, a.auction_date, a.issue_date, s.maturity_date,
               ROUND(a.term_months / 12.0)::INT, s.coupon_pct, a.high_yield_pct,
               a.total_awarded_usd, p.price_per_100
        FROM clean.auction AS a
        JOIN clean.security AS s ON s.cusip = a.cusip
        LEFT JOIN clean.auction_price AS p ON p.cusip = a.cusip
                                          AND p.issue_date = a.issue_date
        ORDER BY a.issue_date, a.cusip""",
    "statement": """
        SELECT statement_date, cusip, issue_date, issued_usd
        FROM clean.mspd_position
        ORDER BY statement_date, issue_date, cusip""",
    "yields": """
        SELECT obs_date,
               MAX(value) FILTER (WHERE series_id = 'UST_2Y'),
               MAX(value) FILTER (WHERE series_id = 'UST_3Y'),
               MAX(value) FILTER (WHERE series_id = 'UST_5Y'),
               MAX(value) FILTER (WHERE series_id = 'UST_7Y'),
               MAX(value) FILTER (WHERE series_id = 'UST_10Y')
        FROM clean.rate_latest GROUP BY obs_date ORDER BY obs_date""",
    "notes": """
        SELECT s.cusip, s.coupon_pct, s.maturity_date, MIN(a.issue_date)
        FROM clean.security AS s
        JOIN clean.auction AS a ON a.cusip = s.cusip
        WHERE s.maturity_date >= (SELECT MAX(obs_date) FROM clean.rate_latest)
                                 + INTERVAL '2 years'
        GROUP BY s.cusip ORDER BY s.maturity_date, s.cusip""",
}

# Short queries shown in the workbook, so you can run them yourself and compare.
COUNT_SQL = {
    "auctions": "SELECT COUNT(*), SUM(total_awarded_usd) FROM clean.auction;",
    "statement": "SELECT COUNT(*), SUM(issued_usd) FROM clean.mspd_position;",
    "yields": "SELECT COUNT(DISTINCT obs_date), SUM(value) FROM clean.rate_latest;",
    "notes": "SELECT COUNT(*), SUM(coupon_pct) FROM clean.security WHERE maturity_date >= "
             "(SELECT MAX(obs_date) FROM clean.rate_latest) + INTERVAL '2 years';",
}
REC_SQL = """SELECT COUNT(*), COUNT(*) FILTER (WHERE result <> 'match'),
    COUNT(*) FILTER (WHERE result = 'break' AND difference_usd < 0),
    SUM(difference_usd), SUM(ABS(difference_usd)),
    COUNT(*) FILTER (WHERE result = 'not in statement'),
    COUNT(DISTINCT (cusip, issue_date)) FILTER (WHERE result <> 'match'),
    COUNT(DISTINCT (cusip, issue_date)),
    (SELECT COUNT(*) FROM audit.exception_status
     WHERE check_name = 'reconciliation' AND status <> 'closed')
FROM audit.auction_reconciliation;"""
REC_BY_SQL = """SELECT statement_date, COUNT(*), COUNT(*) FILTER (WHERE result <> 'match')
FROM audit.auction_reconciliation GROUP BY statement_date ORDER BY statement_date;"""


def read_database():
    with psycopg.connect(DATABASE) as conn:
        # One snapshot: every query sees the database at the same moment.
        conn.execute("SET TRANSACTION ISOLATION LEVEL REPEATABLE READ, READ ONLY")
        conn.execute("SET LOCAL ROLE treasury_reader")
        rows = {name: conn.execute(sql).fetchall() for name, sql in ROWS.items()}
        counts = {name: conn.execute(sql).fetchone() for name, sql in COUNT_SQL.items()}
        rec = conn.execute(REC_SQL).fetchone()
        by_statement = conn.execute(REC_BY_SQL).fetchall()
    return rows, counts, rec, by_statement


# ---------- Small writing helpers ----------

def plain(value):
    """Decimal to a number Excel understands."""
    return float(value) if hasattr(value, "as_tuple") else value


def put(ws, ref, value, fmt=None, bold=False, color="000000", fill=None, wrap=False,
        size=10, align=None):
    cell = ws[ref]
    cell.value = plain(value)
    cell.font = Font(name=FONT, size=size, bold=bold, color=color)
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(vertical="center", horizontal=align, wrap_text=wrap)
    return cell


def given(ws, ref, value, fmt=None):
    """A yellow cell: yours to change."""
    return put(ws, ref, value, fmt, color=BLUE, fill=INPUT_FILL, align="right")


def note(ws, ref, text):
    return put(ws, ref, text, color=GREY)


def title(ws, text, subtitle):
    ws.sheet_view.showGridLines = False
    put(ws, "A1", text, bold=True, size=14)
    note(ws, "A2", subtitle)


def header(ws, ref_row, names, first_col=1):
    for i, name in enumerate(names):
        cell = put(ws, f"{letter(first_col + i)}{ref_row}", name, bold=True,
                   color="FFFFFF", fill=HEAD_FILL)
        cell.alignment = Alignment(wrap_text=True, vertical="center",
                                   horizontal="left" if i == 0 else "center")
    ws.row_dimensions[ref_row].height = 40


def band(ws, row, text, first_col, last_col):
    for col in range(first_col, last_col + 1):
        ws.cell(row, col).fill = BAND_FILL
    put(ws, f"{letter(first_col)}{row}", text, bold=True, fill=BAND_FILL)


def widths(ws, sizes, first_col=1):
    for i, size in enumerate(sizes, first_col):
        ws.column_dimensions[letter(i)].width = size


def validate(ws, area, message, **rule):
    check = DataValidation(showErrorMessage=True, error=message, allow_blank=True, **rule)
    ws.add_data_validation(check)
    check.add(area)


def known_answer(ws, row, allowed):
    """Columns D to F of a test table: difference, allowed difference, status."""
    put(ws, f"D{row}", f"=C{row}-B{row}", "0.000000")
    put(ws, f"E{row}", allowed, "0.######", color=BLUE)
    put(ws, f"F{row}", f'=IF(ABS(D{row})<=E{row},"PASS","FAIL")', bold=True, align="center")
    status_colours(ws, f"F{row}:F{row}")


def status_colours(ws, area):
    first = area.split(":")[0]
    for word, colour in (("PASS", "C6EFCE"), ("OPEN", "FFEB9C"), ("SKIPPED", "FFEB9C"), ("FAIL", "FFC7CE")):
        ws.conditional_formatting.add(area, FormulaRule(
            formula=[f'LEFT({first},{len(word)})="{word}"'],
            fill=PatternFill("solid", bgColor=colour)))


def on(sheet, ref):
    return f"'{sheet}'!{ref}"


def curve_yield(years, points, yields):
    """Formula for a straight-line yield between the two nearest maturities."""
    x = f"MAX(MIN({points}),MIN(MAX({points}),{years}))"
    at = f"MIN(COLUMNS({points})-1,MATCH({x},{points},1))"
    return (f"(INDEX({yields},{at})+({x}-INDEX({points},{at}))"
            f"*(INDEX({yields},{at}+1)-INDEX({yields},{at}))"
            f"/(INDEX({points},{at}+1)-INDEX({points},{at})))")


def full_price(day, maturity, coupon, rate):
    """Formula for the price you pay per $100: quoted price plus accrued interest."""
    return (f"(PRICE({day},{maturity},{coupon},{rate},Par,Freq,DayCount)"
            f"+Par*{coupon}/Freq*COUPDAYBS({day},{maturity},Freq,DayCount)/COUPDAYS({day},{maturity},Freq,DayCount))")


# ---------- 1. Data ----------

FIRST = 13                  # first data row of every table on the Data tab


def write_data(ws, rows, counts):
    # The limits used to spot broken cells.
    for c, label, value in (("J", "CUSIP length", 9), ("L", "Lowest yield", -2), ("M", "Highest yield", 25),
                            ("N", "Rounding ($)", 0.005)):
        put(ws, f"{c}9", label, bold=True)
        put(ws, f"{c}10", value, color=BLUE, align="left")
    title(ws, "Data", "Copied from the PostgreSQL database. Nothing here is worked out except the "
                      "two key columns.")
    header(ws, 4, ["Table", "Rows from SQL", "Rows here", "Total from SQL", "Total here",
                   "Broken cells", "Status", "SQL"])
    layout = {      # name: (first column, headings, formats, widths, column to total)
        "auctions": (1, ["Auction key", "CUSIP", "Auction date", "Issue date", "Maturity date",
                         "Term (years)", "Coupon (%)", "Auction yield (%)", "Awarded ($)",
                         "Treasury price"],
                     [None, None, DATE, DATE, DATE, "0", "0.000", "0.000", USD, "0.000000"], "I"),
        "statement": (12, ["Statement key", "Statement date", "CUSIP", "Issue date", "Issued ($)"],
                      [None, DATE, None, DATE, USD], "P"),
        "yields": (18, ["Date", "2-year", "3-year", "5-year", "7-year", "10-year"],
                   [DATE] + ["0.00"] * 5, "S"),
        "notes": (25, ["Note", "Coupon (%) ", "Matures", "First issued"],
                  [None, "0.000", DATE, DATE], "Z"),
    }
    labels = {"auctions": "Auctions", "statement": "Statement amounts", "yields": "Yields, in percent",
              "notes": "Notes, 2+ years left"}
    ref = {}
    font, blue = Font(name=FONT, size=10), Font(name=FONT, size=10, color=BLUE)
    for line, (name, (start, heads, formats, total)) in enumerate(layout.items(), 5):
        last = FIRST + len(rows[name]) - 1
        put(ws, f"{letter(start)}{FIRST - 2}", labels[name], bold=True)
        header(ws, FIRST - 1, heads, start)
        keyed = heads[0].endswith("key")
        for r, row in enumerate(rows[name], FIRST):
            if keyed:
                # CUSIP and issue date together name one auction.
                cusip, issued = ("B", "D") if name == "auctions" else ("N", "O")
                row = (f'={cusip}{r}&"|"&TEXT({issued}{r},"yyyy-mm-dd")',) + tuple(row)
            for c, value in enumerate(row, start):
                cell = ws.cell(r, c, plain(value))
                cell.font = blue if not (keyed and c == start) else font
                if formats[c - start]:
                    cell.number_format = formats[c - start]
        end = letter(start + len(heads) - 1)
        table = Table(displayName="tbl" + name.capitalize(),
                      ref=f"{letter(start)}{FIRST - 1}:{end}{last}")
        table.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
        ws.add_table(table)
        ref[name] = lambda col, last=last: f"${col}${FIRST}:${col}${last}"

        count, amount = counts[name]
        # Yields: the total covers all five columns.
        area = f"S{FIRST}:W{last}" if name == "yields" else ref[name](total)
        fmt = USD if name in ("auctions", "statement") else "#,##0.000"
        key = {"auctions": "B", "statement": "N", "yields": "R", "notes": "Y"}[name]
        broken = {
            "auctions": f'SUMPRODUCT(--(LEN({ref[name]("B")})<>$J$10))+COUNTIF({ref[name]("I")},"<=0")'
                        f'+ROWS({ref[name]("I")})-COUNT({ref[name]("I")})',
            "statement": f'SUMPRODUCT(--(LEN({ref[name]("N")})<>$J$10))+COUNTIF({ref[name]("P")},"<=0")'
                         f'+ROWS({ref[name]("P")})-COUNT({ref[name]("P")})',
            "yields": f'COUNTIF({area},"<"&$L$10)+COUNTIF({area},">"&$M$10)+ROWS({area})*COLUMNS({area})-COUNT({area})',
            "notes": f'SUMPRODUCT(--(LEN({ref[name]("Y")})<>$J$10))'
                     f'+ROWS({ref[name]("Z")})-COUNT({ref[name]("Z")})',
        }[name]
        put(ws, f"A{line}", labels[name])
        put(ws, f"B{line}", count, NUM, color=BLUE)
        put(ws, f"C{line}", f"=COUNTA({ref[name](key)})", NUM)
        put(ws, f"D{line}", amount, fmt, color=BLUE)
        put(ws, f"E{line}", f"=SUM({area})", fmt)
        put(ws, f"F{line}", "=" + broken, NUM)
        put(ws, f"G{line}", f'=IF(AND(B{line}=C{line},ABS(D{line}-E{line})<$N$10,F{line}=0),'
                            '"PASS","FAIL")', bold=True, align="center")
        note(ws, f"H{line}", COUNT_SQL[name])
    note(ws, "A9", "Broken cells: a CUSIP that is not 9 characters, an amount that is not above zero, or "
                   "a number that is text or missing.")

    for name, col in (("auctions", "B"), ("statement", "N")):
        validate(ws, ref[name](col).replace("$", ""), "A CUSIP has 9 characters.",
                 type="textLength", operator="equal", formula1="9")
    for name, col in (("auctions", "I"), ("statement", "P")):
        validate(ws, ref[name](col).replace("$", ""), "The amount must be above zero.",
                 type="decimal", operator="greaterThan", formula1="0")
    validate(ws, f"S{FIRST}:W{FIRST + len(rows['yields']) - 1}",
             "Type the yield in percent, such as 4.85.",
             type="decimal", operator="between", formula1="-2", formula2="25")
    status_colours(ws, "G5:G8")
    widths(ws, [23, 14, 13, 20, 20, 12, 11, 12, 18, 13, 3, 23, 13, 12, 12, 18, 3,
                12, 9, 9, 9, 9, 9, 3, 12, 11, 12, 12])
    ws.freeze_panes = f"A{FIRST}"
    return {name: (lambda col, f=f: on(DATA, f(col))) for name, f in ref.items()}


# ---------- 2. Reconciliation ----------

def write_reconciliation(wb, ws, rows, by_statement, data):
    title(ws, "Reconciliation", "Does the amount sold at each auction equal the amount on Treasury's "
                                "debt statement? Results on the left, line by line on the right.")
    put(ws, "A4", "A break is a gap of at least", bold=True)
    given(ws, "C4", BREAK_LIMIT, USD)
    note(ws, "D4", "The database uses $1,000,000. Any other amount makes the checks fail, on purpose.")
    wb.defined_names["BreakLimit"] = DefinedName("BreakLimit", attr_text=on(REC, "$C$4"))
    put(ws, "A5", "Statement for the year and maturity tables", bold=True)
    given(ws, "C5", "All")
    note(ws, "D5", "Choose one statement. With All, a note counts once for each statement that lists it.")

    # Line by line, from column T.
    top, first = 7, 9
    last = first + len(rows["statement"]) - 1
    band(ws, top, "Line by line", 20, 35)
    header(ws, first - 1, ["Statement", "CUSIP", "Issue date", "Issue year", "Term (years)",
                           "Statement amount ($)", "Auction amount ($)", "Difference ($)",
                           "Gap size ($)", "Class", "Key", "Break", "New auction",
                           "New breaking auction", "New log entry", "Second entry"], 20)
    a = data["auctions"]
    font = Font(name=FONT, size=10)
    for i in range(len(rows["statement"])):
        r, d = first + i, FIRST + i
        source = {c: on(DATA, f"{c}{d}") for c in "LMNOP"}
        cells = {
            "T": (f'=TEXT({source["M"]},"mmm yyyy")', None),
            "U": (f'={source["N"]}', None),
            "V": (f'={source["O"]}', DATE),
            "W": (f"=YEAR(V{r})", "0"),
            "X": (f'=_xlfn.XLOOKUP(AD{r},{a("A")},{a("F")},"?")', "0"),
            "Y": (f'={source["P"]}', USD),
            "Z": (f'=_xlfn.XLOOKUP(AD{r},{a("A")},{a("I")},"none")', USD),
            "AA": (f'=IF(ISNUMBER(Z{r}),Y{r}-Z{r},0)', USD),
            "AB": (f"=ABS(AA{r})", USD),
            "AC": (f"=IF(NOT(ISNUMBER(Z{r})),\"No auction\",IF(AB{r}<'{DATA}'!$N$10,"
                   f'"Exact",'
                   f'IF(AB{r}<BreakLimit,"Small gap",'
                   f'IF(AA{r}<0,"Statement lower","Statement higher"))))', None),
            "AD": (f'={source["L"]}', None),
            "AE": (f'=IF(OR(AC{r}="Exact",AC{r}="Small gap"),0,1)', "0"),
            # Is this the first time we meet this auction? This auction as a break?
            # This auction as a break with this statement amount?
            "AF": (f"=IF(COUNTIFS(AD${first}:AD{r},AD{r})=1,1,0)", "0"),
            "AG": (f"=IF(AE{r}=0,0,IF(COUNTIFS(AD${first}:AD{r},AD{r},AE${first}:AE{r},1)=1,1,0))", "0"),
            "AH": (f"=IF(AE{r}=0,0,IF(COUNTIFS(AD${first}:AD{r},AD{r},AE${first}:AE{r},1,"
                   f"Y${first}:Y{r},Y{r})=1,1,0))", "0"),
            "AI": (f"=AH{r}-AG{r}", "0"),
        }
        for column, (formula, fmt) in cells.items():
            cell = ws[f"{column}{r}"]
            cell.value, cell.font = formula, font
            if fmt:
                cell.number_format = fmt

    def col(c):
        return f"${c}${first}:${c}${last}"

    names = ["Lines"] + CLASSES + ["Break share", "Net difference ($)", "Total gap ($)"]

    def summary(row, heading, first_name, items, key, fmt, filtered, extra=None):
        band(ws, row, heading, 1, 11 if extra else 10)
        header(ws, row + 1, [first_name] + names + ([extra] if extra else []))
        start, stop = row + 2, row + 1 + len(items)
        for r, item in enumerate(items + ["Total"], start):
            is_total = item == "Total"
            put(ws, f"A{r}", item, fmt, bold=is_total, align="left",
                color="000000" if is_total else BLUE)
            where = f"{col(key)},$A{r}" + (f',{col("T")},IF($C$5="All","*",$C$5)' if filtered else "")
            formulas = [f"=COUNTIFS({where})"]
            formulas += [f'=COUNTIFS({where},{col("AC")},{letter(3 + i)}${row + 1})'
                         for i in range(len(CLASSES))]
            formulas += [None, f'=SUMIFS({col("AA")},{where})', f'=SUMIFS({col("AB")},{where})']
            for i, formula in enumerate(formulas):
                c = letter(2 + i)
                if formula is None:                 # everything except exact and small gaps
                    formula = f'=IF(B{r}=0,"",(E{r}+F{r}+G{r})/B{r})'
                elif is_total:
                    formula = f"=SUM({c}{start}:{c}{stop})"
                put(ws, f"{c}{r}", formula, PCT1 if i == 6 else USD if i > 6 else NUM, bold=is_total)
        return start, stop + 1

    statements = [row[0].strftime("%b %Y") for row in by_statement]
    s_first, s_total = summary(7, "By statement", "Statement", statements, "T", None, False,
                               "Auctions expected")
    for r, (day, *_) in enumerate(by_statement, s_first):
        when = f"INDEX({data['statement']('M')},MATCH($A{r},{col('T')},0))"
        put(ws, f"K{r}", f'=COUNTIFS({a("D")},"<="&{when},{a("E")},">"&{when})', NUM)
    put(ws, f"K{s_total}", f"=SUM(K{s_first}:K{s_total - 1})", NUM, bold=True)
    note(ws, f"A{s_total + 1}", "Auctions expected: every auctioned note not yet repaid on that date. If it "
                                "equals Lines, no auction is missing from the statement.")
    n = s_total + 3
    band(ws, n, "Why 151 breaks but 152 log entries", 1, 11)
    ws[f"A{n}"].value = f'="Why "&D{n + 3}&" breaking auctions but "&D{n + 4}&" log entries"'
    for i, (label, formula, text) in enumerate((
            ("Different auctions compared", f"=SUM({col('AF')})", "One auction can be on several statements."),
            ("Auctions that agree", f"=D{n + 1}-D{n + 3}", "Exact, or a gap below the limit, on every statement."),
            ("Auctions that break", f"=SUM({col('AG')})", "Each auction counts once."),
            ("Entries in the exceptions log", f"=SUM({col('AH')})",
             "Each auction counts once for every different statement amount."),
            ("Auction with a second entry", f'=IFERROR(INDEX({col("U")},MATCH(1,{col("AI")},0)),"None")',
             None)), n + 1):
        put(ws, f"A{i}", label)
        put(ws, f"D{i}", formula, NUM, bold=True, align="right")
        if text:
            note(ws, f"E{i}", text)
    second = f"MATCH(1,{col('AI')},0)"
    note(ws, f"E{n + 5}", f'=IFERROR("Treasury later changed its statement amount to "&TEXT(INDEX({col("Y")},'
                             f'{second}),"$#,##0")&" ("&INDEX({col("T")},{second})&"), so the log holds both.","")')
    counts_row = n
    term = {(r[0], r[2]): r[4] for r in rows["auctions"]}
    terms = sorted({term[r[1], r[2]] for r in rows["statement"] if (r[1], r[2]) in term})
    t_first, t_total = summary(n + 7, "By maturity (years when auctioned)", "Term (years)",
                               terms, "X", "0", True)
    note(ws, f"A{t_total + 1}", "6 and 9 are old 10-year notes that Treasury sold again later.")
    years = sorted({r[2].year for r in rows["statement"]})
    y_first, y_total = summary(t_total + 3, "By year of issue", "Issue year", years, "W", "0", True)

    validate(ws, "C4", "Type an amount above zero.", type="decimal", operator="greaterThan", formula1="0")
    validate(ws, "C5", "Choose from the list.", type="list",
             formula1='"All,' + ",".join(statements) + '"')

    # The PivotTable needs the values too, so they are worked out here once.
    sold = {(r[0], r[2]): r for r in rows["auctions"]}
    values = []
    for day, cusip, issued, amount in rows["statement"]:
        match = sold.get((cusip, issued))
        gap = plain(amount - match[7]) if match else 0
        kind = ("No auction" if not match else "Exact" if abs(gap) < 0.005 else
                "Small gap" if abs(gap) < BREAK_LIMIT else
                "Statement lower" if gap < 0 else "Statement higher")
        values.append((day.strftime("%b %Y"), cusip, issued, issued.year,
                       match[4] if match else "?", plain(amount),
                       plain(match[7]) if match else "none", gap, abs(gap), kind))
    band(ws, 7, "PivotTable (right-click, Refresh after a change)", 13, 17)
    add_pivot(ws, "M9", REC, f"T{first - 1}:AC{last}",
              ["Statement", "CUSIP", "Issue date", "Issue year", "Term (years)",
               "Statement amount ($)", "Auction amount ($)", "Difference ($)", "Gap size ($)", "Class"],
              values, page="Statement", outer_field="Term (years)", inner_field="Class",
              measures=[("CUSIP", "Lines ", "count"), ("Gap size ($)", "Total gap", "sum"),
                        ("Difference ($)", "Net difference", "sum")])
    widths(ws, [22, 9, 13, 10, 12, 12, 10, 9, 18, 18, 11, 3, 20, 10, 18, 18, 3, 3, 3,
                11, 12, 12, 8, 8, 19, 19, 16, 16, 17, 23, 8, 10, 12, 10, 10])
    ws.freeze_panes = "A6"
    return {"by_statement": (s_first, s_total), "term_total": t_total, "year_total": y_total, "counts": counts_row,
            "col": lambda c: on(REC, col(c))}


# ---------- 3. Bond calculator ----------

B_FIRST, B_LAST = 13, 12 + len(PORTFOLIO)
B_TOTAL = B_LAST + 1


def write_bonds(wb, ws, rows, data):
    y, n, a = data["yields"], data["notes"], data["auctions"]
    title(ws, "Bond calculator", "Price, duration and DV01 for eight real notes. The amounts held are made "
                                 "up. Prices come from Treasury's yield curve, not market quotes.")
    put(ws, "A4", "Valuation date", bold=True)
    given(ws, "B4", rows["yields"][-1][0], DATE)
    note(ws, "C4", "Any date on the Data tab. Notes are priced as if you paid that day.")
    wb.defined_names["ValueDate"] = DefinedName("ValueDate", attr_text=on(BOND, "$B$4"))
    header(ws, 6, ["Yield curve that day", 2, 3, 5, 7, 10])
    for c in "BCDEF":
        ws[f"{c}6"].number_format = '0"-year"'
    put(ws, "A7", "Par yield")
    for i, source in enumerate("STUVW"):
        put(ws, f"{'BCDEF'[i]}7", f'=_xlfn.XLOOKUP(ValueDate,{y("R")},{y(source)})/Percent', PCT2)

    put(ws, "I3", "Fixed settings", bold=True)
    for i, (label, name, value, text) in enumerate((
            ("Face value per bond", "Par", 100, "Prices are quoted per $100"),
            ("Coupons per year", "Freq", 2, "Treasury notes pay twice a year"),
            ("Day count", "DayCount", 1, "1 means actual days, the Treasury rule"),
            ("One basis point", "OneBp", 0.0001, "0.01%"),
            ("Half", "Half", 0.5, "From the convexity formula"))):
        put(ws, f"I{4 + i}", label)
        put(ws, f"J{4 + i}", value, color=BLUE)
        note(ws, f"K{4 + i}", text)
        wb.defined_names[name] = DefinedName(name, attr_text=on(BOND, f"$J${4 + i}"))
    for i, (label, name, value) in enumerate((
            ("Days in a year", "DaysInYear", 365.25), ("Days in a year, XIRR", "XirrDays", 365),
            ("Months in a year", "MonthsInYear", 12), ("Percent to decimal", "Percent", 100),
            ("Middle of the month", "MidMonth", 15))):
        put(ws, f"N{4 + i}", label)
        put(ws, f"P{4 + i}", value, color=BLUE)
        wb.defined_names[name] = DefinedName(name, attr_text=on(BOND, f"$P${4 + i}"))

    band(ws, 10, "Portfolio", 1, 17)
    note(ws, "C10", "Yellow: choose a note, an amount, and a yield of your own if you have one")
    header(ws, 12, ["Note (CUSIP)", "Face value ($)", "Your own yield", "Coupon", "Maturity",
                    "Years left", "Yield from curve", "Yield used", "Clean price", "Accrued interest",
                    "Full price", "Market value ($)", "Weight", "Modified duration (years)",
                    "DV01 ($)", "Convexity", "Input check"])
    for r, (cusip, face) in enumerate(PORTFOLIO, B_FIRST):
        price = lambda rate: f"PRICE(ValueDate,E{r},D{r},{rate},Par,Freq,DayCount)"
        given(ws, f"A{r}", cusip).alignment = Alignment(horizontal="left")
        given(ws, f"B{r}", face, USD)
        given(ws, f"C{r}", None, PCT3)
        put(ws, f"D{r}", f'=_xlfn.XLOOKUP(A{r},{n("Y")},{n("Z")})/Percent', PCT3)
        put(ws, f"E{r}", f'=_xlfn.XLOOKUP(A{r},{n("Y")},{n("AA")})', DATE)
        put(ws, f"F{r}", f"=(E{r}-ValueDate)/DaysInYear", YEARS2)
        put(ws, f"G{r}", "=" + curve_yield(f"F{r}", "$B$6:$F$6", "$B$7:$F$7"), PCT3)
        put(ws, f"H{r}", f"=IF(ISNUMBER(C{r}),C{r},G{r})", PCT3)
        put(ws, f"I{r}", f"={price(f'H{r}')}", PRICE4)
        put(ws, f"J{r}", f"=Par*D{r}/Freq*COUPDAYBS(ValueDate,E{r},Freq,DayCount)/COUPDAYS(ValueDate,E{r},Freq,DayCount)", PRICE4)
        put(ws, f"K{r}", f"=I{r}+J{r}", PRICE4)
        put(ws, f"L{r}", f"=B{r}*K{r}/Par", USD)
        put(ws, f"M{r}", f"=L{r}/L${B_TOTAL}", PCT1)
        put(ws, f"N{r}", f"=MDURATION(ValueDate,E{r},D{r},H{r},Freq,DayCount)", "0.000")
        put(ws, f"O{r}", f"=N{r}*L{r}*OneBp", "$#,##0.00")
        put(ws, f"P{r}", f"=({price(f'H{r}+OneBp')}-I{r}+{price(f'H{r}-OneBp')}-I{r})/(K{r}*OneBp^2)", "0.0")
        put(ws, f"Q{r}", f'=IF(ISNA(MATCH(A{r},{n("Y")},0)),"CUSIP not found",'
                         f'IF(OR(F{r}<$B$6,F{r}>$F$6),"Outside 2 to 10 years",'
                         f'IF(_xlfn.XLOOKUP(A{r},{n("Y")},{n("AB")})>\'{RETURN}\'!$A${R_FIRST},'
                         '"Too new for tab 5","OK")))', align="center")
    t = B_TOTAL

    def weighted(c):
        return f"=SUMPRODUCT($M{B_FIRST}:$M{B_LAST},{c}{B_FIRST}:{c}{B_LAST})"
    put(ws, f"A{t}", "Portfolio", bold=True)
    for c, formula, fmt in (("B", f"=SUM(B{B_FIRST}:B{B_LAST})", USD), ("F", weighted("F"), YEARS2),
                            ("H", weighted("H"), PCT3), ("L", f"=SUMPRODUCT(B{B_FIRST}:B{B_LAST},"
                                                             f"K{B_FIRST}:K{B_LAST})/Par", USD),
                            ("M", f"=SUM(M{B_FIRST}:M{B_LAST})", PCT1), ("N", weighted("N"), "0.000"),
                            ("O", f"=SUM(O{B_FIRST}:O{B_LAST})", "$#,##0.00"), ("P", weighted("P"), "0.0")):
        put(ws, f"{c}{t}", formula, fmt, bold=True)
    for c in range(1, 18):
        ws.cell(t, c).fill = BAND_FILL
    note(ws, f"A{t + 1}", "Years, yield, duration and convexity are averages weighted by market value. "
                          "DV01 is modified duration x market value x 0.0001: dollars lost if yields rise "
                          "0.01%.")

    # Test A: Jing's bond with known answers.
    row = t + 4
    band(ws, row, "Test A: a bond with known answers", 1, 6)
    for i, (label, value, fmt) in enumerate((
            ("Settlement date (any)", date(2026, 1, 15), DATE), ("Years to maturity", 5, "0"),
            ("Coupon", 0.04, PCT3), ("Yield", 0.0425, PCT3), ("Face value ($)", 1_000_000, USD)), row + 1):
        put(ws, f"A{i}", label)
        given(ws, f"B{i}", value, fmt)
    s, years, c, q, face = (f"$B${row + i}" for i in range(1, 6))
    put(ws, f"A{row + 6}", "Maturity date")
    put(ws, f"B{row + 6}", f"=EDATE({s},{years}*MonthsInYear)", DATE)
    m = f"$B${row + 6}"
    header(ws, row + 8, ["Result", "Known answer", "This workbook", "Difference", "Allowed", "Status"])
    for i, (label, answer, formula, fmt, allowed) in enumerate((
            ("Price per $100", 98.8845, f"=PRICE({s},{m},{c},{q},Par,Freq,DayCount)", "0.0000", 0.00005),
            ("Modified duration", 4.483, f"=MDURATION({s},{m},{c},{q},Freq,DayCount)", "0.000", 0.0005),
            ("DV01 ($)", 443.30, f"=C{row + 10}*{full_price(s, m, c, q)}/Par*{face}*OneBp",
             "$#,##0.00", 0.005)), row + 9):
        put(ws, f"A{i}", label)
        given(ws, f"B{i}", answer, fmt)
        put(ws, f"C{i}", formula, fmt)
        known_answer(ws, i, allowed)
    test_a = (row + 9, row + 11)
    bond = {k: on(BOND, v) for k, v in dict(settle=s, matures=m, coupon=c, rate=q, face=face,
                                          price=f"$C${row + 9}", dv01=f"$C${row + 11}").items()}

    # Test 2: Treasury's own auction prices.
    header(ws, row, ["Test B: first auction", "Issue date",
                     "Auction yield", "Treasury price", "PRICE gives", "Gap"], 9)
    for i, r in enumerate(range(B_FIRST, B_LAST + 1), row + 1):
        put(ws, f"I{i}", f"=A{r}")
        for c, source, fmt in (("J", "D", DATE), ("K", "H", PCT3), ("L", "J", "0.000000")):
            scale = "/Percent" if c == "K" else ""
            put(ws, f"{c}{i}", f'=_xlfn.XLOOKUP(I{i},{a("B")},{a(source)}){scale}', fmt)
        put(ws, f"M{i}", f"=PRICE(J{i},E{r},D{r},K{i},Par,Freq,DayCount)", "0.000000")
        put(ws, f"N{i}", f"=ABS(M{i}-L{i})", "0.000000")
    note(ws, f"I{row + 1 + len(PORTFOLIO)}", "Small gaps are expected when a note is issued after the 15th: "
                                             "Treasury uses simple interest for those days, PRICE compounds.")
    test_b = (row + 1, row + len(PORTFOLIO))

    validate(ws, "B4", "Choose a trading day on the Data tab.", type="list", formula1=y("R"))
    validate(ws, f"A{B_FIRST}:A{B_LAST}", "Choose a note from the list.", type="list", formula1=n("Y"))
    validate(ws, f"B{B_FIRST}:B{B_LAST}", "Type an amount of zero or more.",
             type="decimal", operator="greaterThanOrEqual", formula1="0")
    validate(ws, f"C{B_FIRST}:C{B_LAST}", "Type a percentage, such as 4.9%.",
             type="decimal", operator="between", formula1="0.02", formula2="0.25")
    widths(ws, [24, 15, 14, 13, 13, 10, 11, 11, 17, 12, 12, 15, 12, 12, 13, 11, 20])
    ws.freeze_panes = "B4"
    return {"test_a": test_a, "test_b": test_b, "bond": bond}


# ---------- 4. Rate shocks ----------

def write_shocks(ws, tested):
    title(ws, "Rate shocks", "What the portfolio gains or loses if every yield jumps today by the same amount.")
    header(ws, 4, ["Move (bp)", "DV01 estimate ($)", "Full repricing ($)", "Gap ($)",
                   "DV01 + convexity ($)", "Gap left ($)"])
    band(ws, 3, "Full repricing, note by note ($)", 8, 7 + len(PORTFOLIO))
    bonds = range(B_FIRST, B_LAST + 1)
    for c, r in enumerate(bonds, 8):
        header(ws, 4, [f"={on(BOND, f'A{r}')}"], c)

    def change(r, move):
        """One note, repriced at its new yield, less its price today."""
        b = lambda c: on(BOND, f"${c}${r}")
        return (f"{b('B')}/Par*(PRICE(ValueDate,{b('E')},{b('D')},{b('H')}+{move}*OneBp,Par,Freq,DayCount)"
                f"-{b('I')})")
    first, last = 5, 4 + len(SHOCKS)
    end = letter(7 + len(PORTFOLIO))
    total = lambda c: on(BOND, f"${c}${B_TOTAL}")
    for r, move in enumerate(SHOCKS, first):
        put(ws, f"A{r}", move, "+0;-0;0", color=BLUE)
        put(ws, f"B{r}", f"=-{total('O')}*A{r}", USD)
        put(ws, f"C{r}", f"=SUM(H{r}:{end}{r})", USD, bold=True)
        put(ws, f"D{r}", f"=C{r}-B{r}", USD)
        put(ws, f"E{r}", f"=B{r}+{total('P')}*{total('L')}*(A{r}*OneBp)^2*Half", USD)
        put(ws, f"F{r}", f"=C{r}-E{r}", USD)
        for c, bond in enumerate(bonds, 8):
            put(ws, f"{letter(c)}{r}", "=" + change(bond, f"$A{r}"), USD)
    note(ws, f"A{last + 1}", "DV01 is a straight line, but prices curve. The gap is that curve (convexity): you "
                             "lose less than DV01 says when yields rise, and gain more when they fall.")

    # The same numbers from one input cell and an Excel Data Table.
    top = last + 24
    band(ws, top, "The same result with an Excel Data Table", 1, 6)
    put(ws, f"A{top + 1}", "Move to test (bp)", bold=True)
    given(ws, f"B{top + 1}", 100, "+0;-0;0")
    note(ws, f"C{top + 1}", "Try any move. Excel swaps each move below into this cell and records the result.")
    put(ws, f"A{top + 2}", "Gain or loss ($)", bold=True)
    put(ws, f"B{top + 2}", "=" + "+".join(change(r, f"$B${top + 1}") for r in bonds), USD, bold=True)
    header(ws, top + 4, ["Move (bp)", "Data Table ($)", "Full repricing ($)", "Gap ($)"])
    put(ws, f"A{top + 5}", "Result to repeat")
    put(ws, f"B{top + 5}", f"=B{top + 2}", USD)
    t_first, t_last = top + 6, top + 5 + len(SHOCKS)
    for i, r in enumerate(range(t_first, t_last + 1)):
        put(ws, f"A{r}", SHOCKS[i], "+0;-0;0", color=BLUE)
        put(ws, f"B{r}", None, USD)
        put(ws, f"C{r}", f"=C{first + i}", USD)
        put(ws, f"D{r}", f'=IF(ISNUMBER(B{r}),B{r}-C{r},"Excel only")', USD, align="right")
    note(ws, f"A{t_last + 1}", "Google Sheets has no Data Tables, so this block stays empty there. The grid above works in both.")
    area = f"B{t_first}:B{t_last}"
    ws[f"B{t_first}"].value = DataTableFormula(ref=area, r1=f"B{top + 1}")
    validate(ws, f"B{top + 1}", "Type a move from -200 to 200.", type="decimal", operator="between",
             formula1="-200", formula2="200")

    # The two rate-shock answers for the test bond in tab 3.
    k = t_last + 3
    band(ws, k, "Test: the bond from Test A in tab 3", 1, 6)
    put(ws, f"A{k + 1}", "Move (bp)")
    given(ws, f"B{k + 1}", 100, "+0;-0;0")
    header(ws, k + 3, ["Result", "Known answer", "This workbook", "Difference", "Allowed", "Status"])
    put(ws, f"A{k + 4}", "Loss from DV01")
    given(ws, f"B{k + 4}", 44_330, USD)
    put(ws, f"C{k + 4}", f"={tested['dv01']}*B{k + 1}", USD)
    put(ws, f"A{k + 5}", "Loss, repriced")
    given(ws, f"B{k + 5}", 43_194, USD)
    put(ws, f"C{k + 5}", f"={tested['face']}/Par*({tested['price']}-PRICE({tested['settle']},{tested['matures']},"
                         f"{tested['coupon']},{tested['rate']}+B{k + 1}*OneBp,Par,Freq,DayCount))", USD)
    for r in (k + 4, k + 5):
        known_answer(ws, r, 0.5)

    chart = ScatterChart()
    chart.title = "DV01 misses the curve: portfolio gain or loss by yield move"
    chart.style, chart.height, chart.width = 2, 10.5, 22
    moves = Reference(ws, min_col=1, min_row=first, max_row=last)
    for column, colour, dash in ((3, "2A78D6", None), (2, "EB6834", "dash")):
        series = Series(Reference(ws, min_col=column, min_row=4, max_row=last), moves, title_from_data=True)
        series.graphicalProperties.line.solidFill = colour
        series.graphicalProperties.line.width = 25400
        series.graphicalProperties.line.dashStyle = dash
        series.marker.symbol, series.smooth = "none", False
        chart.series.append(series)
    chart.x_axis.title, chart.y_axis.title = "Yield move (basis points)", "Gain or loss ($)"
    chart.x_axis.scaling.min, chart.x_axis.scaling.max = -200, 200
    chart.x_axis.majorUnit = 50
    chart.x_axis.number_format, chart.y_axis.number_format = "+0;-0;0", "$#,##0;-$#,##0"
    chart.x_axis.tickLblPos = chart.y_axis.tickLblPos = "low"
    chart.x_axis.majorGridlines = None
    chart.y_axis.majorGridlines.spPr = None
    chart.legend.position = "t"
    chart.roundedCorners = False
    chart.x_axis.delete = chart.y_axis.delete = False
    for part in (chart.title, chart.legend, chart.x_axis.title, chart.y_axis.title):
        part.overlay = False
    ws.add_chart(chart, f"A{last + 3}")
    widths(ws, [18, 18, 18, 15, 20, 15, 3] + [13] * len(PORTFOLIO))
    ws.freeze_panes = "B5"
    return {"grid": (first, last), "table": (t_first, t_last), "test": (k + 4, k + 5)}


# ---------- 5. Returns ----------

R_FIRST, R_LAST = 13, 25            # 13 dates: the last day of last year, then 12 months


def write_returns(ws, data):
    y = data["yields"]
    n = len(PORTFOLIO)
    title(ws, "Returns", "This year's return on the portfolio in tab 3, two ways. The notes and yields are real. "
                         "The account and its deposits are made up.")
    header(ws, 4, ["Result", "Whole period", "Per year", "What it answers"])
    f, l = R_FIRST, R_LAST
    days = f"(A{l}-A{f})"
    put(ws, "A5", "Time-weighted return", bold=True)
    put(ws, "B5", f"=PRODUCT(D{f + 1}:D{l})-1", PCT2, bold=True)
    put(ws, "C5", f"=(1+B5)^(XirrDays/{days})-1", PCT2)
    note(ws, "D5", "How did the investments do? Deposits and withdrawals do not affect it.")
    put(ws, "A6", "Money-weighted return", bold=True)
    put(ws, "B6", f"=(1+C6)^({days}/XirrDays)-1", PCT2, bold=True)
    put(ws, "C6", f"=XIRR(I{f}:I{l},A{f}:A{l})", PCT2)
    note(ws, "D6", "How did this investor's money do? Money added before a bad month makes it worse.")
    put(ws, "A7", "Difference")
    put(ws, "B7", "=B6-B5", PCT2)
    put(ws, "C7", "=C6-C5", PCT2)
    note(ws, "D7", "It comes only from when money moved in and out.")

    # Column positions of the working blocks.
    curve, yld, price, coupon = 12, 18, 18 + n + 1, 18 + 2 * (n + 1)
    band(ws, 9, "The account, month by month", 1, 9)
    header(ws, 12, ["Date", "Portfolio in tab 3 ($)", "Return", "1 + return", "Balance before deposit ($)",
                    "Deposit or withdrawal ($)", "Balance after ($)", "Gain or loss ($)",
                    "Cash flow for XIRR ($)"])
    band(ws, 9, "Yield curve", curve, curve + 4)
    header(ws, 12, [2, 3, 5, 7, 10], curve)
    for i in range(5):
        ws.cell(12, curve + i).number_format = '0"-year"'
    for start, text in ((yld, "Yield of each note"), (price, "Full price of each note, per $100"),
                        (coupon, "Coupons received since the start, per $100")):
        band(ws, 9, text, start, start + n - 1)
        for i in range(n):
            bond = B_FIRST + i
            c = letter(start + i)
            header(ws, 12, [f"={on(BOND, f'A{bond}')}"], start + i)
            source, fmt = (("E", DATE) if start == yld else ("D", PCT3) if start == price else ("B", USD))
            put(ws, f"{c}11", f"={on(BOND, f'{source}{bond}')}", fmt)
    for c, text in ((letter(yld), "Maturity"), (letter(price), "Coupon"), (letter(coupon), "Face value")):
        note(ws, f"{c}10", text)

    for r in range(f, l + 1):
        m = r - f
        if m == 0:
            day = f'=INDEX({y("R")},MATCH(EOMONTH(ValueDate,-MONTH(ValueDate)),{y("R")},1))'
        else:       # the last trading day of each month, but never after the valuation date
            day = f'=INDEX({y("R")},MATCH(MIN(ValueDate,EOMONTH(A${f},ROWS(A${f}:A{r})-1)),{y("R")},1))'
        put(ws, f"A{r}", day, DATE)
        k1, k2 = letter(coupon), letter(coupon + n - 1)
        p1, p2 = letter(price), letter(price + n - 1)
        put(ws, f"B{r}", f"=(SUMPRODUCT({k1}$11:{k2}$11,{p1}{r}:{p2}{r})"
                         f"+SUMPRODUCT({k1}$11:{k2}$11,{k1}{r}:{k2}{r}))/Par", USD)
        if m:
            put(ws, f"C{r}", f"=B{r}/B{r - 1}-1", PCT2)
            put(ws, f"D{r}", f"=1+C{r}", "0.000000")
            put(ws, f"E{r}", f"=G{r - 1}*D{r}", USD)
            put(ws, f"H{r}", f"=E{r}-G{r - 1}", USD)
        else:
            put(ws, f"E{r}", 0, USD, color=BLUE)
        if m == 0:
            given(ws, f"F{r}", 10_000_000, USD)
        elif r < l:
            given(ws, f"F{r}", FLOWS.get(m, 0), USD)
        else:
            put(ws, f"F{r}", 0, USD, color=BLUE)
        put(ws, f"G{r}", f"=E{r}+F{r}", USD)
        # The investor's side: money paid in is negative, the final balance comes back.
        put(ws, f"I{r}", f"=-F{r}" if r < l else f"=E{r}", USD)
        for i, source in enumerate("STUVW"):
            put(ws, f"{letter(curve + i)}{r}", f'=_xlfn.XLOOKUP($A{r},{y("R")},{y(source)})/Percent', PCT2)
        points = f"${letter(curve)}$12:${letter(curve + 4)}$12"
        level = f"${letter(curve)}{r}:${letter(curve + 4)}{r}"
        for i in range(n):
            matures, rate = f"{letter(yld + i)}$11", f"{letter(price + i)}$11"
            put(ws, f"{letter(yld + i)}{r}", "=" + curve_yield(f"(({matures}-$A{r})/DaysInYear)", points, level), PCT3)
            put(ws, f"{letter(price + i)}{r}", "=" + full_price(f"$A{r}", matures, rate,
                                                               f"{letter(yld + i)}{r}"), PRICE4)
            put(ws, f"{letter(coupon + i)}{r}", f"=(COUPNUM($A${f},{matures},Freq,DayCount)-COUPNUM($A{r},{matures},Freq,DayCount))*Par*{rate}/Freq", PRICE4)
    note(ws, f"A{l + 1}", "Return is the change in the portfolio, counting coupons received. Coupons are kept as "
                          "cash that earns nothing. The account buys and sells slices of the whole portfolio.")
    note(ws, f"A{l + 2}", "The first deposit opens the account. Change any yellow cell: time-weighted stays the "
                          "same, money-weighted moves.")
    # The returns test: start, mid-year with a deposit, end.
    k = l + 5
    band(ws, k, "Test: an account with known answers", 1, 9)
    header(ws, k + 1, ["Date", "Balance before deposit ($)", "Deposit ($)", "1 + return", "Cash flow for XIRR ($)"])
    for i, (day, before, deposit) in enumerate(((date(2025, 12, 31), 0, 1_000_000),
                                                (date(2026, 6, 30), 1_100_000, 500_000),
                                                (date(2026, 12, 31), 1_520_000, 0)), k + 2):
        given(ws, f"A{i}", day, DATE)
        given(ws, f"B{i}", before, USD)
        given(ws, f"C{i}", deposit, USD)
        if i > k + 2:
            put(ws, f"D{i}", f"=B{i}/(B{i - 1}+C{i - 1})", "0.000000")
        put(ws, f"E{i}", f"=-C{i}" if i < k + 4 else f"=B{i}", USD)
    header(ws, k + 6, ["Result", "Known answer", "This workbook", "Difference", "Allowed", "Status"])
    put(ws, f"A{k + 7}", "Time-weighted return")
    given(ws, f"B{k + 7}", 0.045, PCT2)
    put(ws, f"C{k + 7}", f"=PRODUCT(D{k + 3}:D{k + 4})-1", PCT2)
    put(ws, f"A{k + 8}", "Money-weighted return")
    given(ws, f"B{k + 8}", 0.016, PCT2)
    put(ws, f"C{k + 8}", f"=XIRR(E{k + 2}:E{k + 4},A{k + 2}:A{k + 4})", PCT2)
    known_answer(ws, k + 7, 0.00005)
    known_answer(ws, k + 8, 0.0001)
    note(ws, f"A{k + 9}", "Most of the money arrived before the weaker half, so the money-weighted return is lower.")
    validate(ws, f"F{f}:F{l - 1}", "Type a number. Use a minus sign for a withdrawal.", type="decimal",
             operator="between", formula1="-1000000000", formula2="1000000000")
    widths(ws, [24, 18, 12, 12, 18, 18, 18, 16, 18, 15, 13] + [11] * 5 + [3] + ([12] * n + [3]) * 3)
    ws.freeze_panes = "B4"
    return {"price": price, "coupon": coupon, "curve": curve, "test": (k + 7, k + 8)}


# ---------- 6. Attribution ----------

BUCKETS = [("3 to 5 years", 3, 5), ("5 to 7 years", 5, 7), ("7 to 10 years", 7, 10)]


def write_attribution(ws, data, where):
    a = data["auctions"]
    title(ws, "Attribution", "Why did the portfolio beat or trail a benchmark this year? Because of how much it held "
                             "in each maturity group, or which notes it held?")
    start, end = on(RETURN, f"$A${R_FIRST}"), on(RETURN, f"$A${R_LAST}")
    put(ws, "A4", "From", bold=True)
    put(ws, "B4", f"={start}", DATE)
    put(ws, "C4", "to", align="center")
    put(ws, "D4", f"={end}", DATE)

    header(ws, 6, ["Maturity group", "Portfolio weight", "Benchmark weight", "Portfolio return",
                   "Benchmark return", "Allocation", "Selection", "Total"])
    first, last = 7, 6 + len(BUCKETS)
    t = last + 1
    b_row, n_row = 17, 27                       # benchmark notes, portfolio notes
    n_last = n_row + len(PORTFOLIO) - 1
    notes = lambda c: f"${c}${n_row}:${c}${n_last}"
    for i, (name, *_) in enumerate(BUCKETS):
        r, b = first + i, b_row + i
        put(ws, f"A{r}", name)
        value = f"SUMIFS({notes('E')},{notes('D')},$A{r})"
        put(ws, f"B{r}", f"={value}/SUM({notes('E')})", PCT1)
        put(ws, f"C{r}", f"=D{b}/SUM(D${b_row}:D${b_row + len(BUCKETS) - 1})", PCT1)
        put(ws, f"D{r}", f"=IF({value}=0,E{r},SUMIFS({notes('F')},{notes('D')},$A{r})/{value}-1)", PCT2)
        put(ws, f"E{r}", f"=K{b}", PCT2)
        put(ws, f"F{r}", f"=(B{r}-C{r})*(E{r}-E${t})", PCT3)
        put(ws, f"G{r}", f"=B{r}*(D{r}-E{r})", PCT3)
        put(ws, f"H{r}", f"=F{r}+G{r}", PCT3)
    span = lambda c: f"{c}{first}:{c}{last}"
    for c, formula, fmt in (("A", "Total", None), ("B", f"=SUM({span('B')})", PCT1),
                            ("C", f"=SUM({span('C')})", PCT1),
                            ("D", f"=SUMPRODUCT({span('B')},{span('D')})", PCT2),
                            ("E", f"=SUMPRODUCT({span('C')},{span('E')})", PCT2),
                            ("F", f"=SUM({span('F')})", PCT3), ("G", f"=SUM({span('G')})", PCT3),
                            ("H", f"=SUM({span('H')})", PCT3)):
        put(ws, f"{c}{t}", formula, fmt, bold=True, fill=BAND_FILL)
    put(ws, f"A{t + 1}", "Excess return", bold=True)
    put(ws, f"B{t + 1}", f"=D{t}-E{t}", PCT3, bold=True)
    note(ws, f"C{t + 1}", "Portfolio return minus benchmark return. Allocation plus selection must equal it.")
    note(ws, f"A{t + 2}", "Allocation: extra weight x how much that group beat the whole benchmark. "
                          "Selection (including interaction): portfolio weight x how much your notes beat the group's reference note.")

    band(ws, b_row - 2, "Benchmark: one reference note per group (made up), weighted by real auction amounts", 1, 11)
    header(ws, b_row - 1, ["Maturity group", "From (years)", "To (years)", "Auctioned, not yet repaid ($)",
                           "Maturity", "Yield at start = coupon", "Start price", "Yield at end", "End price",
                           "Coupons received", "Return"])
    curve = where["curve"]
    points = on(RETURN, f"${letter(curve)}$12:${letter(curve + 4)}$12")
    level = lambda r: on(RETURN, f"${letter(curve)}${r}:${letter(curve + 4)}${r}")
    for r, (name, low, high) in enumerate(BUCKETS, b_row):
        put(ws, f"A{r}", name)
        put(ws, f"B{r}", low, "0", color=BLUE)
        put(ws, f"C{r}", high, "0", color=BLUE)
        put(ws, f"D{r}", f'=SUMIFS({a("I")},{a("D")},"<="&$B$4,{a("E")},">"&EDATE($B$4,MonthsInYear*B{r}),'
                         f'{a("E")},"<="&EDATE($B$4,MonthsInYear*C{r}))', USD)
        put(ws, f"E{r}", f"=EOMONTH($B$4,AVERAGE(B{r},C{r})*MonthsInYear-1)+MidMonth", DATE)
        put(ws, f"F{r}", "=" + curve_yield(f"((E{r}-$B$4)/DaysInYear)", points, level(R_FIRST)), PCT3)
        put(ws, f"G{r}", "=" + full_price("$B$4", f"E{r}", f"F{r}", f"F{r}"), PRICE4)
        put(ws, f"H{r}", "=" + curve_yield(f"((E{r}-$D$4)/DaysInYear)", points, level(R_LAST)), PCT3)
        put(ws, f"I{r}", "=" + full_price("$D$4", f"E{r}", f"F{r}", f"H{r}"), PRICE4)
        put(ws, f"J{r}", f"=(COUPNUM($B$4,E{r},Freq,DayCount)-COUPNUM($D$4,E{r},Freq,DayCount))*Par*F{r}/Freq", PRICE4)
        put(ws, f"K{r}", f"=(I{r}+J{r})/G{r}-1", PCT2)
    note(ws, f"A{b_row + len(BUCKETS)}", "The reference note matures in the middle of its group. Amounts are as "
                                         "auctioned, before any buybacks.")

    band(ws, n_row - 2, "Portfolio notes", 1, 7)
    header(ws, n_row - 1, ["Note (CUSIP)", "Maturity", "Years left at start", "Maturity group",
                           "Value at start ($)", "Value at end, with coupons ($)", "Return"])
    for i in range(len(PORTFOLIO)):
        r, b = n_row + i, B_FIRST + i
        p, k = letter(where["price"] + i), letter(where["coupon"] + i)
        face = on(BOND, f"B{b}")
        put(ws, f"A{r}", f"={on(BOND, f'A{b}')}")
        put(ws, f"B{r}", f"={on(BOND, f'E{b}')}", DATE)
        put(ws, f"C{r}", f"=(B{r}-$B$4)/DaysInYear", YEARS2)
        put(ws, f"D{r}", f'=IF(B{r}<=EDATE($B$4,$B${b_row}*MonthsInYear),"Outside",'
                         f'IF(B{r}<=EDATE($B$4,$C${b_row}*MonthsInYear),$A${b_row},'
                         f'IF(B{r}<=EDATE($B$4,$C${b_row + 1}*MonthsInYear),$A${b_row + 1},'
                         f'IF(B{r}<=EDATE($B$4,$C${b_row + 2}*MonthsInYear),'
                         f'$A${b_row + 2},"Outside"))))')
        put(ws, f"E{r}", f"={face}*{on(RETURN, f'{p}{R_FIRST}')}/Par", USD)
        put(ws, f"F{r}", f"={face}*({on(RETURN, f'{p}{R_LAST}')}+{on(RETURN, f'{k}{R_LAST}')})/Par", USD)
        put(ws, f"G{r}", f"=IF(E{r}=0,0,F{r}/E{r}-1)", PCT2)
    # The attribution test, with the same formulas as the top table.
    k = n_last + 3
    band(ws, k, "Test: a portfolio with known answers", 1, 8)
    header(ws, k + 1, ["Group", "Portfolio weight", "Benchmark weight", "Portfolio return", "Benchmark return",
                       "Allocation", "Selection", "Total"])
    for i, row in enumerate((("Treasuries", 0.6, 0.7, 0.032, 0.03), ("Corporates", 0.4, 0.3, 0.048, 0.05)), k + 2):
        put(ws, f"A{i}", row[0])
        for c, value in zip("BCDE", row[1:]):
            given(ws, f"{c}{i}", value, PCT1)
        put(ws, f"F{i}", f"=(B{i}-C{i})*(E{i}-E${k + 4})", PCT2)
        put(ws, f"G{i}", f"=B{i}*(D{i}-E{i})", PCT2)
        put(ws, f"H{i}", f"=F{i}+G{i}", PCT2)
    span = lambda c: f"{c}{k + 2}:{c}{k + 3}"
    for c, formula in (("A", "Total"), ("B", f"=SUM({span('B')})"), ("C", f"=SUM({span('C')})"),
                       ("D", f"=SUMPRODUCT({span('B')},{span('D')})"), ("E", f"=SUMPRODUCT({span('C')},{span('E')})"),
                       ("F", f"=SUM({span('F')})"), ("G", f"=SUM({span('G')})"), ("H", f"=SUM({span('H')})")):
        put(ws, f"{c}{k + 4}", formula, PCT2, bold=True, fill=BAND_FILL)
    header(ws, k + 6, ["Result", "Known answer", "This workbook", "Difference", "Allowed", "Status"])
    for i, (label, answer, formula) in enumerate((
            ("Excess return", 0.0024, f"=D{k + 4}-E{k + 4}"), ("Allocation", 0.002, f"=F{k + 4}"),
            ("Selection", 0.0004, f"=G{k + 4}")), k + 7):
        put(ws, f"A{i}", label)
        given(ws, f"B{i}", answer, PCT2)
        put(ws, f"C{i}", formula, PCT2)
        known_answer(ws, i, 0.000001)
    widths(ws, [22, 16, 17, 19, 18, 18, 15, 14, 12, 12, 12])
    ws.freeze_panes = "A4"
    return {"rows": (first, last), "total": t, "notes": (n_row, n_last), "test": (k + 7, k + 9)}


# ---------- 7. Checks ----------

def write_checks(ws, rec, by_statement, r2, r3, r4, r5, r6):
    title(ws, "Checks", "One line for every tab, then the tests behind it.")
    tabs = [(DATA, "Every row arrived from the database"),
            (REC, "The totals match SQL"),
            (BOND, "Prices, DV01 and totals agree with a second method"),
            (SHOCK, "Repricing and DV01 behave as they should"),
            (RETURN, "Both returns are confirmed a second way"),
            (ATTR, "The parts add up to the total")]
    header(ws, 5, ["Tab", "Status", "What a PASS means", "Tests run", "Failed"])
    first = 16
    tests, row = [], first

    def test(tab, label, expected, formula, fmt, allowed, why=""):
        nonlocal row
        put(ws, f"A{row}", tab)
        put(ws, f"C{row}", label, wrap=True)
        typed = not str(expected).startswith("=")
        put(ws, f"D{row}", expected, fmt, color=BLUE if typed else "000000")
        put(ws, f"E{row}", formula, fmt)
        put(ws, f"F{row}", allowed, "0.##########", color=BLUE)
        put(ws, f"B{row}", f'=IF(ISNUMBER(E{row}-D{row}),IF(ABS(E{row}-D{row})<=F{row},"PASS","FAIL"),"FAIL")',
            bold=True, align="center")
        put(ws, f"G{row}", why, color=GREY)
        row += 1

    def known(tab, label, sheet, where):
        """Counts the known-answer tests on a tab that do not say PASS."""
        lo, hi = where
        area = on(sheet, f"F{lo}:F{hi}")
        test(tab, label, 0, f'=ROWS({area})-COUNTIF({area},"PASS")', "0", 0, "Known answers beside the workbook's own.")

    header(ws, first - 1, ["Tab", "Status", "Test", "Expected", "This workbook", "Allowed difference", "Why"])
    test(DATA, "Tables whose rows, totals and cells all pass", 4, f'=COUNTIF({on(DATA, "G5:G8")},"PASS")', "0", 0,
         "Row counts and totals from SQL sit beside Excel's own on the Data tab.")

    s_first, s_total = r2["by_statement"]
    at = lambda c, r: on(REC, f"{c}{r}")
    lines, breaks, lower, net, gap, missing, distinct, compared, logged = rec
    sql = "SQL result from audit.auction_reconciliation"
    test(REC, "Lines", lines, f"={at('B', s_total)}", NUM, 0, sql)
    for r, (day, _, count) in enumerate(by_statement, s_first):
        test(REC, f"Breaks, {day:%b %Y}", count, f"=SUM({at('E', r)}:{f'G{r}'})", NUM, 0, sql)
    test(REC, "Breaks where the statement is lower", lower, f"={at('E', s_total)}", NUM, 0, sql)
    test(REC, "Net difference ($)", net, f"={at('I', s_total)}", USD, 0.005, sql)
    test(REC, "Total gap ($)", gap, f"={at('J', s_total)}", USD, 0.005, sql)
    test(REC, "Auctions missing from a statement", missing, f"={at('K', s_total)}-{at('B', s_total)}", NUM, 0, sql)
    n = r2["counts"]
    test(REC, "Different auctions compared", compared, f"={at('D', n + 1)}", NUM, 0, sql)
    test(REC, "Different auctions that break", distinct, f"={at('D', n + 3)}", NUM, 0,
         "Counts an auction once even if several statements list it.")
    test(REC, "Open entries in the exceptions log", logged, f"={at('D', n + 4)}", NUM, 0,
         "From audit.exception_status. One more than the auctions, because one statement amount changed.")
    c = r2["col"]
    chosen = f'IF({on(REC, "$C$5")}="All","*",{on(REC, "$C$5")})'
    for label, r in (("maturity", r2["term_total"]), ("year", r2["year_total"])):
        test(REC, f"The {label} table counts every line", f"=COUNTIFS({c('T')},{chosen})", f"={at('B', r)}", NUM, 0,
             "Shows that no maturity or year was left out of the table.")

    b = lambda ref: on(BOND, ref)
    test(BOND, "Notes with a problem", 0, f'=ROWS({b(f"Q{B_FIRST}:Q{B_LAST}")})-COUNTIF({b(f"Q{B_FIRST}:Q{B_LAST}")},"OK")', "0", 0)
    def reprice(r, move):
        return (f"PRICE(ValueDate,{b(f'E{r}')},{b(f'D{r}')},{b(f'H{r}')}{move},Par,Freq,DayCount)")
    bump = "+".join(f"{b(f'B{r}')}/Par*AVERAGE({reprice(r, '-OneBp')}-{reprice(r, '')},"
                    f"{reprice(r, '')}-{reprice(r, '+OneBp')})" for r in range(B_FIRST, B_LAST + 1))
    test(BOND, "Portfolio DV01 ($)", "=" + bump, f"={b(f'O{B_TOTAL}')}", "$#,##0.0000", 0.01,
         "Expected: reprice every note 0.01% up and down. Workbook: MDURATION.")
    test(BOND, "Portfolio duration", f"={b(f'O{B_TOTAL}')}/{b(f'L{B_TOTAL}')}/OneBp", f"={b(f'N{B_TOTAL}')}",
         "0.000000", 0.000001, "The weighted average must agree with total DV01.")
    lo, hi = r3["test_b"]
    test(BOND, "Largest gap to Treasury's auction prices", 0, f"=MAX({b(f'N{lo}:N{hi}')})", "0.000000", 0.001,
         "PRICE, fed the auction yield, against the price Treasury published, per $100.")
    known(BOND, "Test bond: answers that do not match", BOND, r3["test_a"])

    lo, hi = r4["grid"]
    s = lambda ref: on(SHOCK, ref)
    zero = lo + SHOCKS.index(0)
    test(SHOCK, "Gain or loss when yields do not move", 0, f"={s(f'C{zero}')}", USD, 0.005)
    test(SHOCK, "Moves where repricing is below the DV01 estimate", 0, f'=COUNTIF({s(f"D{lo}:D{hi}")},"<"&-{on(DATA, "$N$10")})', "0", 0,
         "Convexity always helps the holder of these notes.")
    test(SHOCK, "Gap left after convexity, as a share of market value", 0,
         f"=MAX(ABS(MIN({s(f'F{lo}:F{hi}')})),MAX({s(f'F{lo}:F{hi}')}))/{b(f'L{B_TOTAL}')}", PCT3, 0.001,
         "DV01 plus convexity should explain nearly everything.")
    lo, hi = r4["grid"]
    test(SHOCK, "Full repricing, all moves ($)", f"=SUM({s(f'H{lo}:{letter(7 + len(PORTFOLIO))}{hi}')})",
         f"=SUM({s(f'C{lo}:C{hi}')})", USD, 0.01, "The total column must equal the notes added up.")
    known(SHOCK, "Test bond: losses that do not match", SHOCK, r4["test"])
    lo, hi = r4["table"]
    table = s(f"D{lo}:D{hi}")
    test(SHOCK, "Largest gap between the Data Table and the grid ($)", 0,
         f'=IF(COUNT({table})=0,"no table",IF(COUNT({table})<ROWS({table}),"part missing",'
         f"MAX(ABS(MIN({table})),MAX({table}))))", USD, 0.01, "Google Sheets has no Data Tables, so there it is skipped.")
    skip = row - 1
    ws[f"B{skip}"].value = f'=IF(E{skip}="no table","SKIPPED",' + ws[f"B{skip}"].value[1:] + ")"

    f, l = R_FIRST, R_LAST
    q = lambda ref: on(RETURN, ref)
    test(RETURN, "Time-weighted return", f"={q(f'B{l}')}/{q(f'B{f}')}-1", f"={q('B5')}", PCT3, 1e-9,
         "Expected: end value over start value. Workbook: 12 monthly returns multiplied.")
    test(RETURN, "Cash flows discounted at the money-weighted return ($)", 0,
         f"=SUMPRODUCT({q(f'I{f}:I{l}')}/(1+{q('C6')})^(({q(f'A{f}:A{l}')}-{q(f'A{f}')})/XirrDays))", "$#,##0.00", 1,
         "This is what a money-weighted return means: the flows add up to zero.")
    test(RETURN, "Gains plus deposits equal the final balance ($)", f"={q(f'G{l}')}",
         f"=SUM({q(f'F{f}:F{l}')})+SUM({q(f'H{f + 1}:H{l}')})", USD, 0.01)
    k1, k2 = letter(r5["coupon"]), letter(r5["coupon"] + len(PORTFOLIO) - 1)
    coupons = f"SUMPRODUCT({q(f'{k1}11:{k2}11')},{q(f'{k1}{l}:{k2}{l}')})/Par"
    own = f"COUNT({b(f'C{B_FIRST}:C{B_LAST}')})"
    test(RETURN, "Portfolio value on the last day ($)",
         f"=IF({own}>0,{q(f'B{l}')},{b(f'L{B_TOTAL}')}+{coupons})", f"={q(f'B{l}')}", USD, 0.01,
         "Expected: tab 3 market value plus coupons received. Skipped if you typed your own yields.")
    known(RETURN, "Test account: answers that do not match", RETURN, r5["test"])

    t = r6["total"]
    z = lambda ref: on(ATTR, ref)
    test(ATTR, "Allocation plus selection", f"={z(f'B{t + 1}')}", f"={z(f'F{t}')}+{z(f'G{t}')}", "0.000000%", 1e-9,
         "Must equal the excess return.")
    lo, hi = r6["rows"]
    test(ATTR, "Portfolio weights", 1, f"={z(f'B{t}')}", PCT1, 1e-9, "Must add up to 100%.")
    test(ATTR, "Benchmark weights", 1, f"={z(f'C{t}')}", PCT1, 1e-9, "Must add up to 100%.")
    known(ATTR, "Test portfolio: answers that do not match", ATTR, r6["test"])
    test(ATTR, "Portfolio return", f"={q('B5')}", f"={z(f'D{t}')}", PCT3, 1e-9,
         "Must equal the time-weighted return in tab 5.")

    last = row - 1
    area = lambda c: f"${c}${first}:${c}${last}"
    for r, (tab, meaning) in enumerate(tabs, 6):
        put(ws, f"A{r}", tab, bold=True)
        put(ws, f"D{r}", f'=COUNTIF({area("A")},$A{r})', "0", align="center")
        put(ws, f"E{r}", f'=COUNTIFS({area("A")},$A{r},{area("B")},"FAIL")', "0", align="center")
        put(ws, f"B{r}", f'=IF(E{r}=0,"PASS","FAIL")', bold=True, align="center")
        put(ws, f"C{r}", meaning, color=GREY)
    put(ws, "A3", "Overall", bold=True, size=12)
    put(ws, "B3", '=IF(COUNTIF(B6:B11,"PASS")=ROWS(B6:B11),"PASS","FAIL")', bold=True, size=12, align="center")
    put(ws, "C3", '=SUM(D6:D11)&" tests run, "&SUM(E6:E11)&" failed, "&COUNTIF(B16:B{0},"SKIPPED")&" skipped"'.format(row - 1))
    put(ws, "A13", "Open breaks", bold=True)
    put(ws, "B13", f'=IF({on(REC, "D{0}")}>0,"OPEN","NONE")'.format(r2["counts"] + 3), bold=True, align="center")
    put(ws, "C13", ('={0}&" auctions break, logged as "&{1}&" entries. The cause is not confirmed. A PASS above '
                    'means the workbook counts them correctly, not that they are solved."').format(
                        on(REC, f"D{r2['counts'] + 3}"), on(REC, f"D{r2['counts'] + 4}")))
    status_colours(ws, f"B3:B{last}")
    widths(ws, [22, 12, 54, 22, 22, 20, 74])
    ws.freeze_panes = "A6"


def build():
    rows, counts, rec, by_statement = read_database()
    wb = Workbook()
    wb.active.title = DATA
    sheets = {DATA: wb.active, **{n: wb.create_sheet(n) for n in (REC, BOND, SHOCK, RETURN, ATTR, CHECK)}}
    data = write_data(sheets[DATA], rows, counts)
    r2 = write_reconciliation(wb, sheets[REC], rows, by_statement, data)
    r3 = write_bonds(wb, sheets[BOND], rows, data)
    r4 = write_shocks(sheets[SHOCK], r3["bond"])
    r5 = write_returns(sheets[RETURN], data)
    r6 = write_attribution(sheets[ATTR], data, r5)
    write_checks(sheets[CHECK], rec, by_statement, r2, r3, r4, r5, r6)
    for ws in wb:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.calculation.fullCalcOnLoad = True

    if OUTPUT.exists():                             # never overwrite your inputs
        stamp = datetime.fromtimestamp(OUTPUT.stat().st_mtime).strftime("%Y%m%d_%H%M%S")
        OUTPUT.rename(OUTPUT.with_name(f"{OUTPUT.stem}_{stamp}.xlsx"))
    wb.save(OUTPUT)
    print(f"Wrote {OUTPUT.name}. Open it and look at the Checks tab first.")


if __name__ == "__main__":
    build()
