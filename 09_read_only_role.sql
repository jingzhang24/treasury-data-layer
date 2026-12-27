-- Step 3: a role that can read the clean and audit data but change nothing.
-- Use it for analysis and dashboards, so a mistake there cannot damage data.

CREATE ROLE treasury_reader NOLOGIN;

GRANT USAGE ON SCHEMA clean, audit TO treasury_reader;
GRANT SELECT ON ALL TABLES IN SCHEMA clean, audit TO treasury_reader;

-- Give the same read access to tables made later.
ALTER DEFAULT PRIVILEGES IN SCHEMA clean, audit
    GRANT SELECT ON TABLES TO treasury_reader;
