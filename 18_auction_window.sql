-- Step 7: how yields move in the 5 trading days before and after an auction.

-- One row per auction. LAG and LEAD look at other rows of the same maturity, so
-- "5 days" means 5 days that have a yield, not 5 calendar days.
CREATE VIEW clean.auction_window AS
WITH nearby AS (
    SELECT series_id, obs_date, value,
           LAG(value, 5)  OVER w AS value_5_before,
           LEAD(value, 5) OVER w AS value_5_after
    FROM clean.rate_latest
    WINDOW w AS (PARTITION BY series_id ORDER BY obs_date)
)
SELECT a.cusip, a.auction_date, a.series_id, a.is_reopening,
       n.value AS yield_on_day,
       (n.value - n.value_5_before) * 100 AS change_before_bp,
       (n.value_5_after - n.value) * 100 AS change_after_bp
FROM clean.auction_yield AS a           -- already matched on term at auction
JOIN nearby AS n ON n.series_id = a.series_id AND n.obs_date = a.auction_date;

-- The average for each maturity, beside the average 5-day change over all days.
-- Without that second number, a general rise in yields could look like an
-- effect of the auctions.
CREATE VIEW clean.auction_window_summary AS
WITH all_days AS (
    SELECT series_id, AVG(change_bp) AS usual_change_bp
    FROM (SELECT series_id,
                 (value - LAG(value, 5) OVER (PARTITION BY series_id
                                              ORDER BY obs_date)) * 100 AS change_bp
          FROM clean.rate_latest) AS five_days
    GROUP BY series_id
)
SELECT w.series_id,
       COUNT(*) AS auctions,
       ROUND(AVG(w.change_before_bp), 2) AS avg_before_bp,
       ROUND(AVG(w.change_after_bp), 2) AS avg_after_bp,
       ROUND(d.usual_change_bp, 2) AS usual_5_day_bp,
       ROUND(100.0 * COUNT(*) FILTER (WHERE w.change_before_bp > 0) / COUNT(*), 0)
           AS pct_rose_before
FROM clean.auction_window AS w
JOIN all_days AS d ON d.series_id = w.series_id
WHERE w.change_before_bp IS NOT NULL AND w.change_after_bp IS NOT NULL
GROUP BY w.series_id, d.usual_change_bp;
