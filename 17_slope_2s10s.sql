CREATE VIEW clean.slope_2s10s AS
SELECT c.obs_date,
       c.value AS UST_10Y,
       t.value AS UST_2Y,
       (c.value - t.value) * 100 AS slope_bp
FROM clean.rate_latest AS c                         -- one copy, for 10-year yield
JOIN clean.rate_latest AS t                         -- a second copy, 2-year yield
  ON t.obs_date = c.obs_date
WHERE c.series_id = 'UST_10Y'
  AND t.series_id = 'UST_2Y'
ORDER BY c.obs_date DESC;
