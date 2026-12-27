-- Step 3: the record of checks, the exceptions log, and three checks.

-- ---------- Tables ----------

-- One row per check per run. It proves a check ran even if it found nothing.
CREATE TABLE audit.check_run (
    check_run_id   INTEGER GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    check_name     TEXT NOT NULL,
    ran_at         TIMESTAMPTZ NOT NULL DEFAULT now(),
    rows_checked   INTEGER NOT NULL,
    problems_found INTEGER NOT NULL
);

-- One row per problem. Finding the same problem again adds no second row.
CREATE TABLE audit.data_exception (
    exception_id   INTEGER GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    check_run_id   INTEGER NOT NULL REFERENCES audit.check_run (check_run_id),
    check_name     TEXT NOT NULL,
    record_key     TEXT NOT NULL,
    observed_value TEXT NOT NULL,
    expected_value TEXT NOT NULL,
    severity       TEXT NOT NULL CHECK (severity IN ('high', 'medium', 'low')),
    UNIQUE (check_name, record_key, observed_value, expected_value)
);

-- One row per status change, so the history of each problem is kept.
CREATE TABLE audit.exception_event (
    exception_id INTEGER NOT NULL REFERENCES audit.data_exception (exception_id),
    event_no     INTEGER NOT NULL,
    event_at     TIMESTAMPTZ NOT NULL DEFAULT now(),
    status       TEXT NOT NULL CHECK (status IN ('open', 'investigating', 'closed')),
    cause        TEXT,
    explanation  TEXT,
    evidence     TEXT,
    treatment    TEXT CHECK (treatment IN ('use', 'flag', 'exclude')),
    PRIMARY KEY (exception_id, event_no),
    -- Nothing can be closed without a cause, an explanation and evidence.
    CHECK (status <> 'closed'
           OR (cause IS NOT NULL AND explanation IS NOT NULL
               AND evidence IS NOT NULL AND treatment IS NOT NULL))
);

-- The current status of each problem.
CREATE VIEW audit.exception_status AS
SELECT DISTINCT ON (e.exception_id)
    e.exception_id, e.check_name, e.record_key, e.observed_value,
    e.expected_value, e.severity, v.status, v.cause, v.explanation
FROM audit.data_exception AS e
JOIN audit.exception_event AS v ON v.exception_id = e.exception_id
ORDER BY e.exception_id, v.event_no DESC;

-- ---------- Checks ----------
-- Each check is a view that lists problems. No rows means no problems.
-- All of them return: record_key, observed_value, expected_value.

-- Check 1: row counts. Did every row and value survive each stage?
CREATE VIEW audit.check_row_counts AS
WITH latest_load AS (           -- the newest good load of each file
    SELECT source_url, MAX(load_id) AS load_id
    FROM audit.load_log
    WHERE status = 'ok'
    GROUP BY source_url
),
raw_count AS (                  -- cells that hold a yield, per series and year
    SELECT r.load_id, s.series_id,
           EXTRACT(YEAR FROM to_date(r.date_text, 'MM/DD/YYYY')) AS year,
           COUNT(*) FILTER (WHERE TRIM(r.value_text) NOT IN ('', 'N/A')) AS n
    FROM raw.rate AS r
    JOIN latest_load AS l ON l.load_id = r.load_id
    JOIN clean.series AS s ON s.column_name = r.column_name
                          AND s.source = 'US Treasury'
    GROUP BY r.load_id, s.series_id, year
),
clean_count AS (                -- yields in the clean data
    SELECT series_id, EXTRACT(YEAR FROM obs_date) AS year, COUNT(*) AS n
    FROM clean.rate_latest
    GROUP BY series_id, year
)
SELECT 'load ' || r.load_id || ', ' || r.series_id || ', ' || r.year AS record_key,
       COALESCE(c.n, 0) || ' yields in clean' AS observed_value,
       r.n || ' yields in raw' AS expected_value
FROM raw_count AS r
LEFT JOIN clean_count AS c ON c.series_id = r.series_id AND c.year = r.year
WHERE COALESCE(c.n, 0) <> r.n
UNION ALL
SELECT 'load ' || l.load_id || ', all rows',
       COUNT(DISTINCT r.file_row) || ' rows in raw',
       l.rows_received || ' rows in the file'
FROM audit.load_log AS l
LEFT JOIN raw.rate AS r ON r.load_id = l.load_id
WHERE l.rows_received IS NOT NULL
GROUP BY l.load_id, l.rows_received
HAVING COUNT(DISTINCT r.file_row) <> l.rows_received;

-- Check 2: duplicates. Does one file list the same date twice?
CREATE VIEW audit.check_duplicates AS
SELECT 'load ' || load_id || ', ' || column_name || ', ' || date_text AS record_key,
       COUNT(*) || ' values' AS observed_value,
       '1 value' AS expected_value
FROM raw.rate
GROUP BY load_id, column_name, date_text
HAVING COUNT(*) > 1;

-- Check 3: missing days. Is there a yield for every open day, and none for a
-- closed day? It stops the day before the last good load, because Treasury
-- posts each day's yields in the late afternoon.
CREATE VIEW audit.check_missing_days AS
SELECT s.series_id || ', ' || c.calendar_date AS record_key,
       'no yield' AS observed_value,
       'a yield, market open' AS expected_value
FROM clean.market_calendar AS c
CROSS JOIN clean.series AS s
LEFT JOIN clean.rate_latest AS r
       ON r.series_id = s.series_id AND r.obs_date = c.calendar_date
WHERE c.is_open
  AND s.source = 'US Treasury'
  AND c.calendar_date < (SELECT MAX(started_at)::date
                         FROM audit.load_log WHERE status = 'ok')
  AND r.value IS NULL
UNION ALL
SELECT r.series_id || ', ' || r.obs_date,
       r.value || ' percent',
       'no yield, market closed or date not in calendar'
FROM clean.rate_latest AS r
LEFT JOIN clean.market_calendar AS c ON c.calendar_date = r.obs_date
WHERE c.is_open IS NOT TRUE;
