-- Every version of every yield. A corrected value is added, never overwritten.
CREATE TABLE clean.rate_version (
    series_id TEXT    NOT NULL REFERENCES clean.series (series_id),
    obs_date  DATE    NOT NULL,
    load_id   INTEGER NOT NULL REFERENCES audit.load_log (load_id),
    value     NUMERIC NOT NULL,
    PRIMARY KEY (series_id, obs_date, load_id)
);
