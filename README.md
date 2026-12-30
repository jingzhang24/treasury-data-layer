# Treasury Data Layer

A PostgreSQL database of US Treasury yields, note auctions and debt statements, loaded
from Treasury's own files. It keeps every raw value, records every load, checks the data
after each one, and reconciles auction results against the government's debt statement.

## What it shows
**Auctions against the debt statement.** I reconciled 837 note auctions to four monthly
debt statements. 686 agree within $1 million and 151 do not. The gaps follow the
small-investor part of the auction more closely than any other part. The cause is not
confirmed. Method, tests and limits: [reconciliation_report.md](reconciliation_report.md).

**2s10s slope.** The 10-year yield minus the 2-year yield, for 4,245 trading days from
January 2010 to December 22, 2026. The curve was inverted (below zero) on 544 days,
including every trading day of 2023. The lowest slope was -108 basis points, on July 3,
2023.

**Yields around auctions.** Over 1,018 auctions, 10-year yields rose 2.3 basis points
on average in the 5 trading days before an auction, against a usual 5-day change of 0.1.
No maturity clearly shows the full pattern of rising before and falling after.

**Excel workbook.** [Treasury_Analytics_Workbook.xlsx](Treasury_Analytics_Workbook.xlsx) has
seven tabs: the data, the reconciliation with a PivotTable, a bond calculator, rate shocks,
returns, attribution, and checks. The notes and yields are real. The amounts held, the
deposits and the benchmark are made up. The checks compare every tab with SQL, a second
method, or a worked example with known answers. The 151 breaking auctions are logged as 152
entries, because the statement amount of one (912828B66) changed by $100. The copy here was
built on December 30, 2026, so it has a few more days of data than the figures above.

## What is in it
| Data | Source | Coverage |
|---|---|---|
| Par yields, 2, 3, 5, 7 and 10 years | Treasury daily par yield curve | 21,225 yields, January 2010 to December 22, 2026 |
| Note auctions | Fiscal Data, Treasury Securities Auctions | 1,224 auctions of 1,040 notes, issued since December 2004 |
| Debt statement, note lines | Fiscal Data, MSPD Table III | November 2014, 2016, 2018 and 2026 |
| Bond market holidays | SIFMA | Weekdays, 2010 to 2026 |

Nominal notes only: no bills, bonds, inflation-protected or floating-rate notes.

## How it is built
| Schema | Holds |
|---|---|
| `raw` | Every value exactly as received |
| `clean` | Typed, deduplicated data for analysis |
| `audit` | Loads, checks, exceptions and the reconciliation |

- **Lineage:** every row points to a load, and every load records its source address,
  file name, file fingerprint (SHA-256) and row counts.
- **Revisions:** a changed yield or auction result is added as a new version. The old
  one stays, and a view shows the latest.
- **Checks:** row counts, duplicates, missing business days, unit errors and
  reconciliation breaks. Each run is recorded, even when it finds nothing.
- **Exceptions:** every problem is logged. It cannot be closed without a cause, an
  explanation and evidence.
- **Access:** a read-only role can query `clean` and `audit` but change nothing.

Tables and columns: [data_dictionary.md](data_dictionary.md).

## Run it
You need PostgreSQL and Python 3.

1. Create a database named `treasury`.
2. Run the SQL files in number order, from `01` to `19`, but skip `16` for now.
3. Install the packages: `pip install -r requirements.txt`
4. Load and check:

```
python load_yields.py
python load_auctions.py
python load_debt_statement.py
python run_checks.py
```

Built from an empty database on December 26, 2026, these steps gave the results above,
plus two newer trading days. Running a load again adds nothing unless Treasury changed a value.
`16_investigate_breaks.sql` records a decision about the logged breaks, so it runs last.

5. Build the workbook: `python build_workbook.py`. Excel for Mac has no PostgreSQL
   connection, so the script copies the data in through the read-only role. The results
   are Excel formulas.

## Limits
- "Small investors" is an estimate: noncompetitive awards other than those to foreign
  central banks.
- Par yields are fitted by Treasury, not traded prices. The calculator therefore gives
  model prices unless you type in a market yield.
- The calculator's funding rate is typed in (SOFR, from the New York Fed), and one rate
  covers the whole holding period.
- The averages around auctions are small next to the move around any single auction.
- The market calendar ends in 2026 and must be extended before 2027 data is loaded.

## How I worked
I designed the project and made the analytical decisions, from the data checks to the hypotheses and the classification of each break. I used Claude, an AI assistant, for most of the code, and reviewed and tested it against Treasury's source totals.
