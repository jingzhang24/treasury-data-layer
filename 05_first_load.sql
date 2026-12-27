-- Step 2: prepare for the first real load.

-- 1. Four more facts about each download.
ALTER TABLE audit.load_log
    ADD COLUMN source_url  TEXT,
    ADD COLUMN file_name   TEXT,
    ADD COLUMN file_sha256 TEXT,
    ADD COLUMN rows_loaded INTEGER;

-- 2. The latest version of each yield. This is what analysis will read.
CREATE VIEW clean.rate_latest AS
SELECT DISTINCT ON (series_id, obs_date)
    series_id, obs_date, value, load_id
FROM clean.rate_version
ORDER BY series_id, obs_date, load_id DESC;
