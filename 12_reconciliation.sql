-- Step 6: what each auction sold against what the debt statement says was issued.
-- The main join and the match/break rule are Jing's. The only change is that
-- the statement date is a column instead of being typed in, so one view works
-- for every statement that has been loaded.

CREATE VIEW audit.auction_reconciliation AS
WITH statement_dates AS (
    SELECT DISTINCT statement_date FROM clean.mspd_position
),
sold AS (                       -- notes still outstanding on each statement date
    SELECT d.statement_date, a.cusip, a.issue_date, a.total_awarded_usd
    FROM clean.auction AS a
    JOIN clean.security AS s ON s.cusip = a.cusip
    JOIN statement_dates AS d ON a.issue_date <= d.statement_date
                             AND s.maturity_date > d.statement_date
),
stated AS (
    SELECT statement_date, cusip, issue_date, issued_usd
    FROM clean.mspd_position
)
SELECT COALESCE(a.statement_date, m.statement_date) AS statement_date,
       COALESCE(a.cusip, m.cusip) AS cusip,
       COALESCE(a.issue_date, m.issue_date) AS issue_date,
       a.total_awarded_usd,
       m.issued_usd,
       m.issued_usd - a.total_awarded_usd AS difference_usd,
       CASE WHEN a.cusip IS NULL THEN 'not in auctions'
            WHEN m.cusip IS NULL THEN 'not in statement'
            WHEN ABS(m.issued_usd - a.total_awarded_usd) < 1000000 THEN 'match'
            ELSE 'break' END AS result
FROM sold AS a
FULL OUTER JOIN stated AS m
    ON m.statement_date = a.statement_date
    AND m.cusip = a.cusip
    AND m.issue_date = a.issue_date;
