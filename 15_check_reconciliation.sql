-- Step 6: a check that puts every reconciliation break in the exceptions log.
-- The same auction appears in several statements. DISTINCT logs it once, unless
-- the amount on the statement changed between them.
CREATE VIEW audit.check_reconciliation AS
SELECT DISTINCT
       cusip || ', issued ' || issue_date AS record_key,
       COALESCE('statement $' || TO_CHAR(issued_usd, 'FM999,999,999,999'),
                'not in statement') AS observed_value,
       COALESCE('auction $' || TO_CHAR(total_awarded_usd, 'FM999,999,999,999'),
                'not in auctions') AS expected_value
FROM audit.auction_reconciliation
WHERE result <> 'match';
