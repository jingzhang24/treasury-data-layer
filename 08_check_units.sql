CREATE OR REPLACE VIEW audit.check_units AS
WITH with_previous AS (
    SELECT series_id, obs_date, value,
           LAG(value) OVER (PARTITION BY series_id ORDER BY obs_date) AS previous_value
    FROM clean.rate_latest
)
SELECT series_id || ', ' || obs_date AS record_key,
       value || ' percent' AS observed_value,
       'near ' || previous_value || ' percent' AS expected_value
FROM with_previous
WHERE value < previous_value / 4
   OR value > previous_value * 4;
