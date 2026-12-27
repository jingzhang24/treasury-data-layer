"""Load Treasury note auctions into clean.security and clean.auction_version."""

from datetime import date
from decimal import Decimal

import psycopg

import fiscal_data
from load_yields import DATABASE

ENDPOINT = "v1/accounting/od/treasury_securities_auctions_v2"
FIRST_ISSUE_DATE = "2004-12-01"     # covers every note outstanding in Nov 2014


def to_months(term):
    """Turn '2-Year' or '9-Year 11-Month' into a number of months."""
    months = 0
    for part in term.split():
        number, unit = part.split("-")
        months += int(number) * {"Year": 12, "Month": 1}[unit]
    return months


def save_clean(conn, load_id, records):
    known_securities = {
        row[0]: row[1:] for row in conn.execute("SELECT * FROM clean.security")
    }
    known_auctions = {
        (row[0], row[1]): row[2:]
        for row in conn.execute(
            """SELECT cusip, issue_date, auction_date, term_months, is_reopening,
                      high_yield_pct, bid_to_cover, total_awarded_usd
               FROM clean.auction"""
        )
    }

    added = 0
    for r in records:
        # Keep nominal notes only, and only once the auction has a result.
        if r["inflation_protected"] != "No" or r["floating_rate"] != "No":
            continue
        if fiscal_data.is_empty(r["high_yield"]):
            continue

        cusip = r["cusip"]
        security = (r["security_type"], to_months(r["original_security_term"]),
                    Decimal(r["int_rate"]),
                    date.fromisoformat(r["maturity_date"]))
        if cusip not in known_securities:
            conn.execute(
                "INSERT INTO clean.security VALUES (%s, %s, %s, %s, %s)",
                (cusip, *security),
            )
            known_securities[cusip] = security
        elif known_securities[cusip] != security:
            raise ValueError(f"{cusip} no longer matches clean.security")

        issue_date = date.fromisoformat(r["issue_date"])
        auction = (date.fromisoformat(r["comp_auction_close_date"]),
                   to_months(r["security_term"]), r["reopening"] == "Yes",
                   Decimal(r["high_yield"]),
                   Decimal(r["bid_to_cover_ratio"]),
                   Decimal(r["grand_total_par_awarded"]))
        if known_auctions.get((cusip, issue_date)) != auction:
            conn.execute(
                """INSERT INTO clean.auction_version
                   VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)""",
                (cusip, issue_date, load_id, *auction),
            )
            added += 1
    return added


if __name__ == "__main__":
    with psycopg.connect(DATABASE, autocommit=True) as connection:
        fiscal_data.load(
            connection, "Fiscal Data auctions", "auctions", ENDPOINT,
            f"security_type:eq:Note,issue_date:gte:{FIRST_ISSUE_DATE}",
            save_clean,
        )
