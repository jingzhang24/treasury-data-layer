-- Step 6: Jing's decision on the reconciliation breaks, December 25, 2026:
-- a likely lead, not a confirmed cause. So they are not closed.
-- It adds a new event and keeps the first one, so the history stays.
-- Only breaks still marked 'open' change, so running it again adds nothing.
INSERT INTO audit.exception_event
    (exception_id, event_no, status, cause, explanation, evidence, treatment)
SELECT s.exception_id,
       (SELECT MAX(event_no) + 1 FROM audit.exception_event AS e
        WHERE e.exception_id = s.exception_id),
       'investigating',
       'not confirmed, likely lead: small-investor awards',
       'The gap follows the amount awarded to small investors more closely than '
       || 'any other part of the auction. Why it does is not known.',
       'hypotheses.md and reconciliation_report.md: H1 passed (0.52, next 0.21)',
       'flag'
FROM audit.exception_status AS s
WHERE s.check_name = 'reconciliation' AND s.status = 'open';
