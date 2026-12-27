"""Run every data check and log any new problem. Run it after each load."""

import psycopg

DATABASE = "host=localhost port=5432 dbname=treasury"

# check name: (the view that lists problems, severity, what the check looks at)
CHECKS = {
    "row_counts": ("audit.check_row_counts", "high", "audit.load_log"),
    "duplicates": ("audit.check_duplicates", "high", "raw.rate"),
    "missing_days": ("audit.check_missing_days", "medium", "clean.market_calendar"),
    "units": ("audit.check_units", "high", "clean.rate_latest"),
    "reconciliation": ("audit.check_reconciliation", "medium",
                       "audit.auction_reconciliation"),
}


def run_check(conn, name, view, severity, table):
    # The names below come from the list above, never from outside data.
    rows_checked = conn.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0]
    problems = conn.execute(
        f"SELECT record_key, observed_value, expected_value FROM {view}"
    ).fetchall()

    run_id = conn.execute(
        """INSERT INTO audit.check_run (check_name, rows_checked, problems_found)
           VALUES (%s, %s, %s) RETURNING check_run_id""",
        (name, rows_checked, len(problems)),
    ).fetchone()[0]

    new = 0
    for record_key, observed, expected in problems:
        row = conn.execute(
            """INSERT INTO audit.data_exception
                   (check_run_id, check_name, record_key,
                    observed_value, expected_value, severity)
               VALUES (%s, %s, %s, %s, %s, %s)
               ON CONFLICT DO NOTHING
               RETURNING exception_id""",
            (run_id, name, record_key, observed, expected, severity),
        ).fetchone()
        if row:                                     # not logged before
            conn.execute(
                """INSERT INTO audit.exception_event (exception_id, event_no, status)
                   VALUES (%s, 1, 'open')""",
                (row[0],),
            )
            new += 1
    print(f"{name}: {rows_checked} rows checked, "
          f"{len(problems)} problems, {new} new")


if __name__ == "__main__":
    with psycopg.connect(DATABASE) as connection:   # all checks save, or none
        for check_name, settings in CHECKS.items():
            run_check(connection, check_name, *settings)
