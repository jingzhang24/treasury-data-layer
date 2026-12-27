-- Step 6: the tests written in hypotheses.md. Do not change the rules here.

-- One row per compared line per sample. There are two main samples:
--   '2026'  the lines the ideas came from
--   'test'  older lines, each auction counted once and none of them in '2026'
-- The test lines also appear a second time under the year of their statement,
-- so each statement can be shown on its own.
CREATE VIEW audit.hypothesis_line AS
WITH compared AS (              -- every line, with the parts of its auction
    SELECT r.statement_date, r.cusip, r.issue_date,
           a.term_months = 24 AS is_two_year,
           ABS(r.difference_usd) AS gap,
           r.result = 'break' AS is_break,
           r.total_awarded_usd AS auction_size,
           -- NULLIF turns the text 'null' into a real NULL
           NULLIF(w.record ->> 'subtot_noncomp_inside_awrd', 'null')::NUMERIC
         - NULLIF(w.record ->> 'fima_noncomp_par_awarded', 'null')::NUMERIC
               AS small_investors,
           NULLIF(w.record ->> 'fima_noncomp_par_awarded', 'null')::NUMERIC
               AS foreign_central_banks,
           NULLIF(w.record ->> 'soma_noncomp_par_awarded', 'null')::NUMERIC
               AS federal_reserve,
           NULLIF(w.record ->> 'prim_deal_comp_par_awarded', 'null')::NUMERIC
               AS dealers,
           NULLIF(w.record ->> 'dir_bid_comp_par_awarded', 'null')::NUMERIC
               AS direct_bidders,
           NULLIF(w.record ->> 'indir_bid_comp_par_awarded', 'null')::NUMERIC
               AS indirect_bidders
    FROM audit.auction_reconciliation AS r
    JOIN clean.auction AS a ON a.cusip = r.cusip AND a.issue_date = r.issue_date
    JOIN raw.record AS w ON w.load_id = a.load_id
                        AND w.record ->> 'cusip' = a.cusip
                        AND w.record ->> 'issue_date' = a.issue_date::TEXT
    WHERE r.result IN ('match', 'break')
),
test_line AS (                  -- the first older statement that lists each line
    SELECT DISTINCT ON (o.cusip, o.issue_date) o.*
    FROM compared AS o
    LEFT JOIN compared AS n ON n.statement_date = DATE '2026-11-30'
                           AND n.cusip = o.cusip AND n.issue_date = o.issue_date
    WHERE o.statement_date < DATE '2026-11-30' AND n.cusip IS NULL
    ORDER BY o.cusip, o.issue_date, o.statement_date
)
SELECT '2026' AS sample, * FROM compared WHERE statement_date = DATE '2026-11-30'
UNION ALL
SELECT 'test', * FROM test_line
UNION ALL
SELECT 'test, ' || EXTRACT(YEAR FROM statement_date) || ' only', * FROM test_line;

-- H1: how closely the gap follows each part, with auction size held equal.
CREATE VIEW audit.h1_scores AS
WITH measured AS (              -- one row per line per part
    SELECT l.sample, p.part, l.gap, l.auction_size, p.amount
    FROM audit.hypothesis_line AS l
    CROSS JOIN LATERAL (VALUES
        ('small investors', l.small_investors),
        ('foreign central banks', l.foreign_central_banks),
        ('Federal Reserve', l.federal_reserve),
        ('dealers', l.dealers),
        ('direct bidders', l.direct_bidders),
        ('indirect bidders', l.indirect_bidders)
    ) AS p (part, amount)
    WHERE l.small_investors IS NOT NULL
),
ranked AS (                     -- equal values share the average of their ranks
    SELECT sample, part,
           RANK() OVER (PARTITION BY sample, part ORDER BY gap)
             + COUNT(*) OVER (PARTITION BY sample, part, gap) / 2.0 AS gap_rank,
           RANK() OVER (PARTITION BY sample, part ORDER BY auction_size)
             + COUNT(*) OVER (PARTITION BY sample, part, auction_size) / 2.0 AS size_rank,
           RANK() OVER (PARTITION BY sample, part ORDER BY amount)
             + COUNT(*) OVER (PARTITION BY sample, part, amount) / 2.0 AS part_rank
    FROM measured
),
pairs AS (                      -- the three ordinary rank correlations
    SELECT sample, part, COUNT(*) AS lines,
           CORR(gap_rank, part_rank) AS gap_part,
           CORR(gap_rank, size_rank) AS gap_size,
           CORR(part_rank, size_rank) AS part_size
    FROM ranked
    GROUP BY sample, part
)
SELECT sample, part, lines,     -- the partial correlation formula
       ROUND(((gap_part - gap_size * part_size)
              / SQRT((1 - gap_size ^ 2) * (1 - part_size ^ 2)))::NUMERIC, 2) AS score
FROM pairs;

-- H2: 2-year notes against other notes issued over the same period.
CREATE VIEW audit.h2_two_year AS
WITH dated AS (
    SELECT *, MIN(issue_date) FILTER (WHERE is_two_year)
                  OVER (PARTITION BY sample) AS first_two_year
    FROM audit.hypothesis_line
)
SELECT sample,
       CASE WHEN is_two_year THEN '2-year' ELSE 'other' END AS notes,
       COUNT(*) AS lines,
       COUNT(*) FILTER (WHERE is_break) AS breaks,
       ROUND(100.0 * COUNT(*) FILTER (WHERE is_break) / COUNT(*), 1) AS break_pct,
       PERCENTILE_CONT(0.5) WITHIN GROUP (ORDER BY gap) AS middle_gap
FROM dated
WHERE issue_date >= first_two_year
GROUP BY sample, is_two_year;

-- H3: the same comparison inside the quarter of lines with the highest
-- small-investor share of the auction.
CREATE VIEW audit.h3_similar_buyers AS
WITH quarters AS (
    SELECT *, NTILE(4) OVER (PARTITION BY sample
                             ORDER BY small_investors / auction_size) AS share_quarter
    FROM audit.hypothesis_line
    WHERE small_investors IS NOT NULL
)
SELECT sample,
       CASE WHEN is_two_year THEN '2-year' ELSE 'other' END AS notes,
       COUNT(*) AS lines,
       COUNT(*) FILTER (WHERE is_break) AS breaks,
       ROUND(100.0 * COUNT(*) FILTER (WHERE is_break) / COUNT(*), 1) AS break_pct,
       PERCENTILE_CONT(0.5) WITHIN GROUP (ORDER BY gap) AS middle_gap
FROM quarters
WHERE share_quarter = 4
GROUP BY sample, is_two_year;
