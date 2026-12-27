-- The three schemas: data as received, data for analysis, and the records of
-- loads, checks and problems.
CREATE SCHEMA raw;
CREATE SCHEMA clean;
CREATE SCHEMA audit;

-- One row per download, whether it worked or not.
CREATE TABLE audit.load_log (
    load_id       INTEGER GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    source        TEXT NOT NULL,
    started_at    TIMESTAMPTZ NOT NULL DEFAULT now(),
    rows_received INTEGER,
    status        TEXT NOT NULL CHECK (status IN ('ok', 'failed')),
    note          TEXT
);
