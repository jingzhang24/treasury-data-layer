"""Shared steps for loading any dataset from Treasury's Fiscal Data service.

Each load: log the attempt, download the file, copy every record to raw.record,
then run one function that fills the clean tables.
"""

import hashlib
import json
from datetime import datetime
from pathlib import Path

import requests
from psycopg.types.json import Jsonb

BASE_URL = "https://api.fiscaldata.treasury.gov/services/api/fiscal_service/"
DOWNLOAD_FOLDER = Path(__file__).parent / "downloads"


def is_empty(text):
    """Fiscal Data writes a missing value as the word null."""
    return text is None or text.strip() in ("", "null")


def load(conn, source, name, endpoint, filters, save_clean):
    """Run one load. save_clean(conn, load_id, records) returns rows added."""
    url = f"{BASE_URL}{endpoint}?filter={filters}&page[size]=10000"
    with conn.transaction():
        load_id = conn.execute(
            """INSERT INTO audit.load_log (source, source_url, status, note)
               VALUES (%s, %s, 'failed', 'started but did not finish')
               RETURNING load_id""",
            (source, url),
        ).fetchone()[0]
    try:
        response = requests.get(url, timeout=120)
        response.raise_for_status()
        DOWNLOAD_FOLDER.mkdir(exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = DOWNLOAD_FOLDER / f"{name}_{stamp}_load{load_id}.json"
        path.write_bytes(response.content)

        content = json.loads(response.content)
        records = content["data"]
        expected = content["meta"]["total-count"]
        if not records or len(records) != expected:
            raise ValueError(f"got {len(records)} of {expected} records")

        with conn.transaction():
            with conn.cursor() as cur:
                cur.executemany(
                    "INSERT INTO raw.record VALUES (%s, %s, %s)",
                    [(load_id, n, Jsonb(r)) for n, r in enumerate(records, 1)],
                )
            conn.execute(
                """UPDATE audit.load_log
                   SET rows_received = %s, file_name = %s, file_sha256 = %s
                   WHERE load_id = %s""",
                (len(records), path.name,
                 hashlib.sha256(response.content).hexdigest(), load_id),
            )

        with conn.transaction():                    # all of it, or none
            added = save_clean(conn, load_id, records)
            conn.execute(
                """UPDATE audit.load_log
                   SET status = 'ok', rows_loaded = %s, note = NULL
                   WHERE load_id = %s""",
                (added, load_id),
            )
        print(f"{name}: load {load_id} ok. "
              f"{len(records)} records received, {added} added.")
    except Exception as error:
        with conn.transaction():
            conn.execute(
                "UPDATE audit.load_log SET note = %s WHERE load_id = %s",
                (f"{type(error).__name__}: {error}"[:500], load_id),
            )
        print(f"{name}: load {load_id} FAILED. {error}")
