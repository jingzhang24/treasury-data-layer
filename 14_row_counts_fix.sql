-- Replaces the row count check from 10_auctions.sql.
-- The old version treated each download address as a separate file. When the
-- auction download was widened to start in 2004, its address changed, and the
-- check kept comparing the old, smaller file with the new table. Now only the
-- newest auction load is compared.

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
    WHERE r.load_id = (SELECT MAX(load_id) FROM latest_load
                       WHERE source = 'Fiscal Data auctions')
      AND r.record ->> 'security_type' = 'Note'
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
