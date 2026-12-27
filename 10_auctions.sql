-- Step 5: securities and auctions, nominal Treasury notes only.
-- Inflation-protected and floating-rate notes stay in raw.record.

-- One record from Treasury's Fiscal Data service, exactly as received.
CREATE TABLE raw.record (
    load_id  INTEGER NOT NULL REFERENCES audit.load_log (load_id),
    file_row INTEGER NOT NULL,
    record   JSONB   NOT NULL,
    PRIMARY KEY (load_id, file_row)
);

-- The security master: one row per note. CUSIP is its ID number.
CREATE TABLE clean.security (
    cusip                TEXT PRIMARY KEY CHECK (LENGTH(cusip) = 9),
    security_type        TEXT NOT NULL,
    original_term_months INTEGER NOT NULL,
    coupon_pct           NUMERIC NOT NULL,
    maturity_date        DATE NOT NULL
);

-- One auction of one note, as first seen in one load. A changed result is
-- added as a new row, the same way clean.rate_version works.
CREATE TABLE clean.auction_version (
    cusip             TEXT NOT NULL REFERENCES clean.security (cusip),
    issue_date        DATE NOT NULL,
    load_id           INTEGER NOT NULL REFERENCES audit.load_log (load_id),
    auction_date      DATE NOT NULL,
    term_months       INTEGER NOT NULL,     -- time to maturity when auctioned
    is_reopening      BOOLEAN NOT NULL,
    high_yield_pct    NUMERIC NOT NULL,
    bid_to_cover      NUMERIC NOT NULL,
    total_awarded_usd NUMERIC NOT NULL,
    PRIMARY KEY (cusip, issue_date, load_id)
);

-- The latest version of each auction.
CREATE VIEW clean.auction AS
SELECT DISTINCT ON (cusip, issue_date) *
FROM clean.auction_version
ORDER BY cusip, issue_date, load_id DESC;

-- Each auction beside Treasury's par yield for the same day and maturity.
-- LEFT JOIN keeps an auction even if it has no par yield. Joining on the date
-- alone would match all five maturities and repeat every auction five times.
-- It matches on the term at auction, not the note's original term: some 2-year
-- auctions sold more of an old 5-year note that had 2 years left. A reopened
-- 10-year note has 9 years 10 or 11 months left, so up to 3 months is allowed.
CREATE VIEW clean.auction_yield AS
SELECT a.cusip, a.auction_date, a.is_reopening, m.series_id,
       a.high_yield_pct,
       r.value AS par_yield_pct,
       (a.high_yield_pct - r.value) * 100 AS difference_bp
FROM clean.auction AS a
LEFT JOIN clean.series AS m
       ON ABS(m.maturity_months - a.term_months) <= 3
      AND m.source = 'US Treasury'
LEFT JOIN clean.rate_latest AS r
       ON r.series_id = m.series_id AND r.obs_date = a.auction_date
WHERE a.auction_date >= DATE '2010-01-01';

-- ---------- Two checks from 07_checks.sql, updated for the new data ----------

-- Row counts now cover both raw tables, and auctions as well as yields.
CREATE OR REPLACE VIEW audit.check_row_counts AS
WITH latest_load AS (
    SELECT source, source_url, MAX(load_id) AS load_id
    FROM audit.load_log
    WHERE status = 'ok'
    GROUP BY source, source_url
),
raw_count AS (
    SELECT r.load_id, s.series_id,
           EXTRACT(YEAR FROM to_date(r.date_text, 'MM/DD/YYYY')) AS year,
           COUNT(*) FILTER (WHERE TRIM(r.value_text) NOT IN ('', 'N/A')) AS n
    FROM raw.rate AS r
    JOIN latest_load AS l ON l.load_id = r.load_id
    JOIN clean.series AS s ON s.column_name = r.column_name
                          AND s.source = 'US Treasury'
    GROUP BY r.load_id, s.series_id, year
),
clean_count AS (
    SELECT series_id, EXTRACT(YEAR FROM obs_date) AS year, COUNT(*) AS n
    FROM clean.rate_latest
    GROUP BY series_id, year
),
raw_rows AS (                   -- rows saved per load, in either raw table
    SELECT load_id, COUNT(DISTINCT file_row) AS n FROM raw.rate GROUP BY load_id
    UNION ALL
    SELECT load_id, COUNT(*) FROM raw.record GROUP BY load_id
),
raw_auctions AS (               -- nominal note auctions that have results
    SELECT r.load_id, COUNT(*) AS n
    FROM raw.record AS r
    JOIN latest_load AS l ON l.load_id = r.load_id
                         AND l.source = 'Fiscal Data auctions'
    WHERE r.record ->> 'security_type' = 'Note'
      AND r.record ->> 'inflation_protected' = 'No'
      AND r.record ->> 'floating_rate' = 'No'
      AND r.record ->> 'high_yield' NOT IN ('', 'null')
    GROUP BY r.load_id
)
SELECT 'load ' || r.load_id || ', ' || r.series_id || ', ' || r.year AS record_key,
       COALESCE(c.n, 0) || ' yields in clean' AS observed_value,
       r.n || ' yields in raw' AS expected_value
FROM raw_count AS r
LEFT JOIN clean_count AS c ON c.series_id = r.series_id AND c.year = r.year
WHERE COALESCE(c.n, 0) <> r.n
UNION ALL
SELECT 'load ' || l.load_id || ', all rows',
       COALESCE(w.n, 0) || ' rows in raw',
       l.rows_received || ' rows in the file'
FROM audit.load_log AS l
LEFT JOIN raw_rows AS w ON w.load_id = l.load_id
WHERE l.rows_received IS NOT NULL AND COALESCE(w.n, 0) <> l.rows_received
UNION ALL
SELECT 'load ' || q.load_id || ', auctions',
       (SELECT COUNT(*) FROM clean.auction) || ' auctions in clean',
       q.n || ' auctions in raw'
FROM raw_auctions AS q
WHERE (SELECT COUNT(*) FROM clean.auction) <> q.n;

-- Missing days now looks only at yield loads when it decides where to stop.
CREATE OR REPLACE VIEW audit.check_missing_days AS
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
                         FROM audit.load_log
                         WHERE status = 'ok' AND source = 'US Treasury')
  AND r.value IS NULL
UNION ALL
SELECT r.series_id || ', ' || r.obs_date,
       r.value || ' percent',
       'no yield, market closed or date not in calendar'
FROM clean.rate_latest AS r
LEFT JOIN clean.market_calendar AS c ON c.calendar_date = r.obs_date
WHERE c.is_open IS NOT TRUE;
