"""Load the note lines of Treasury's monthly debt statement (MSPD Table III)."""

from datetime import date
from decimal import Decimal

import psycopg

import fiscal_data
from load_yields import DATABASE

ENDPOINT = "v1/debt/mspd/mspd_table_3_market"

# The three older statements are the test data described in hypotheses.md.
STATEMENTS = ["2026-11-30", "2018-11-30", "2016-11-30", "2014-11-30"]

TOTAL_LINE = "Total Unmatured Treasury Notes"
MILLION = 1_000_000                 # the statement is in millions of dollars


def save_clean(conn, load_id, records):
    known = {
        (row[0], row[1], row[2]): row[3:]
        for row in conn.execute(
            """SELECT statement_date, cusip, issue_date, maturity_date,
                      issued_usd, redeemed_usd, outstanding_usd
               FROM clean.mspd_position"""
        )
    }

    added = 0
    issued_sum = Decimal(0)
    published_total = None
    for r in records:
        issued = Decimal(r["issued_amt"]) * MILLION
        if r["security_class2_desc"] == TOTAL_LINE:
            published_total = issued
        if len(r["security_class2_desc"]) != 9:     # a total, not a note
            continue

        issued_sum += issued
        key = (date.fromisoformat(r["record_date"]), r["security_class2_desc"],
               date.fromisoformat(r["issue_date"]))
        outstanding = None
        if not fiscal_data.is_empty(r["outstanding_amt"]):
            outstanding = Decimal(r["outstanding_amt"]) * MILLION
        values = (date.fromisoformat(r["maturity_date"]), issued,
                  Decimal(r["redeemed_amt"]) * MILLION, outstanding)

        if key not in known:
            conn.execute(
                """INSERT INTO clean.mspd_position
                   VALUES (%s, %s, %s, %s, %s, %s, %s, %s)""",
                (*key, load_id, *values),
            )
            added += 1
        elif known[key] != values:
            raise ValueError(f"{key[1]} changed since the last load")

    # Our lines must add up to the total Treasury prints on the statement.
    # The November 2016 total is one cent off, because Treasury's file stores it as
    # 8645054.70439999 million. So a difference of less than $1 is allowed.
    if published_total is None or abs(issued_sum - published_total) >= 1:
        raise ValueError(
            f"lines add up to {issued_sum}, statement says {published_total}"
        )
    return added


if __name__ == "__main__":
    with psycopg.connect(DATABASE, autocommit=True) as connection:
        for statement in STATEMENTS:
            fiscal_data.load(
                connection, "Fiscal Data MSPD", f"debt_statement_{statement}",
                ENDPOINT,
                f"record_date:eq:{statement},security_class1_desc:eq:Notes",
                save_clean,
            )
