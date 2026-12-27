-- Step 6: what Treasury's debt statement says about each note.
-- Source: Monthly Statement of the Public Debt (MSPD), Table III.

-- One line of the statement: one issue of one note at one month-end.
-- A reopened note has several lines, one per issue date.
--
-- cusip has no foreign key to clean.security on purpose. If the statement
-- lists a note we have no auction for, the reconciliation must show it. A
-- foreign key would refuse the row and hide the problem.
CREATE TABLE clean.mspd_position (
    statement_date  DATE NOT NULL,
    cusip           TEXT NOT NULL,
    issue_date      DATE NOT NULL,
    load_id         INTEGER NOT NULL REFERENCES audit.load_log (load_id),
    maturity_date   DATE NOT NULL,
    issued_usd      NUMERIC NOT NULL,
    redeemed_usd    NUMERIC NOT NULL,   -- negative, as published
    outstanding_usd NUMERIC,            -- only on the first line of each note
    PRIMARY KEY (statement_date, cusip, issue_date)
);
