"""Download Treasury's daily par yields and load them into PostgreSQL.

For each year: save the file, copy every cell to raw.rate, then add new or
changed yields to clean.rate_version. Every attempt is recorded in
audit.load_log, including the ones that fail.
"""

import csv
import hashlib
import io
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

import psycopg
import requests

# ---- Settings you can change ----
YEARS = range(2010, 2027)
DATABASE = "host=localhost port=5432 dbname=treasury"

SOURCE = "US Treasury"          # must match the source column in clean.series
DOWNLOAD_FOLDER = Path(__file__).parent / "downloads"
URL = (
    "https://home.treasury.gov/resource-center/data-chart-center/"
    "interest-rates/daily-treasury-rates.csv/{year}/all"
    "?type=daily_treasury_yield_curve&field_tdr_date_value={year}"
    "&page&_format=csv"
)


def start_log(conn, url):
    """Record the attempt as failed. It becomes ok only if the load finishes."""
    with conn.transaction():
        row = conn.execute(
            """INSERT INTO audit.load_log (source, source_url, status, note)
               VALUES (%s, %s, 'failed', 'started but did not finish')
               RETURNING load_id""",
            (SOURCE, url),
        ).fetchone()
    return row[0]


def download(url, year, load_id):
    """Download one file and save an untouched copy."""
    response = requests.get(url, timeout=60)
    response.raise_for_status()                     # stop on an error page
    DOWNLOAD_FOLDER.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = DOWNLOAD_FOLDER / f"par_yields_{year}_{stamp}_load{load_id}.csv"
    path.write_bytes(response.content)
    return path


def read_file(path):
    """Return the column names and the data rows, all as text."""
    text = path.read_bytes().decode("utf-8-sig")
    rows = list(csv.reader(io.StringIO(text)))
    if not rows or rows[0][0] != "Date":
        raise ValueError("this is not the yield file we expected")
    header, data = rows[0], rows[1:]
    if not data:
        raise ValueError("the file has no data rows")
    for number, row in enumerate(data, start=1):
        if len(row) != len(header):
            raise ValueError(f"row {number} has the wrong number of cells")
    return header, data


def save_raw(conn, load_id, path, header, data):
    """Copy every cell to raw.rate exactly as it arrived."""
    cells = []
    for file_row, row in enumerate(data, start=1):
        for column_name, value_text in zip(header[1:], row[1:]):
            cells.append((load_id, file_row, column_name, row[0], value_text))

    with conn.transaction():
        with conn.cursor() as cur:
            cur.executemany(
                "INSERT INTO raw.rate VALUES (%s, %s, %s, %s, %s)", cells
            )
        conn.execute(
            """UPDATE audit.load_log
               SET rows_received = %s, file_name = %s, file_sha256 = %s
               WHERE load_id = %s""",
            (len(data), path.name,
             hashlib.sha256(path.read_bytes()).hexdigest(), load_id),
        )


def save_clean(conn, load_id, header, data):
    """Add yields that are new or changed. All of them go in, or none."""
    wanted = conn.execute(
        "SELECT series_id, column_name FROM clean.series WHERE source = %s",
        (SOURCE,),
    ).fetchall()
    if not wanted:
        raise ValueError("clean.series has no Treasury series to load")

    latest = {
        (series_id, obs_date): value
        for series_id, obs_date, value in conn.execute(
            "SELECT series_id, obs_date, value FROM clean.rate_latest"
        )
    }

    new_rows = []
    for series_id, column_name in wanted:
        if column_name not in header:
            raise ValueError(f"the file has no column called {column_name}")
        position = header.index(column_name)
        for row in data:
            obs_date = datetime.strptime(row[0], "%m/%d/%Y").date()
            value_text = row[position].strip()
            if value_text in ("", "N/A"):
                continue                            # raw.rate still shows the gap
            try:
                value = Decimal(value_text)
            except InvalidOperation:
                raise ValueError(
                    f"{column_name} on {row[0]} is not a number: {value_text!r}"
                )
            if latest.get((series_id, obs_date)) != value:
                new_rows.append((series_id, obs_date, load_id, value))

    with conn.transaction():
        with conn.cursor() as cur:
            cur.executemany(
                "INSERT INTO clean.rate_version VALUES (%s, %s, %s, %s)", new_rows
            )
        conn.execute(
            """UPDATE audit.load_log
               SET status = 'ok', rows_loaded = %s, note = NULL
               WHERE load_id = %s""",
            (len(new_rows), load_id),
        )
    return len(new_rows)


def load_year(conn, year):
    url = URL.format(year=year)
    load_id = start_log(conn, url)
    try:
        path = download(url, year, load_id)
        header, data = read_file(path)
        save_raw(conn, load_id, path, header, data)
        loaded = save_clean(conn, load_id, header, data)
        print(f"{year}: load {load_id} ok. "
              f"{len(data)} days received, {loaded} yields added.")
    except Exception as error:
        with conn.transaction():
            conn.execute(
                "UPDATE audit.load_log SET note = %s WHERE load_id = %s",
                (f"{type(error).__name__}: {error}"[:500], load_id),
            )
        print(f"{year}: load {load_id} FAILED. {error}")


if __name__ == "__main__":
    with psycopg.connect(DATABASE, autocommit=True) as connection:
        for year in YEARS:
            load_year(connection, year)
