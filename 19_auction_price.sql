-- Excel workbook: the price Treasury published for each auction.
-- build_workbook.py uses it to test the workbook's own price formula.
-- It is a view because the price is already in raw.record. A view lets the
-- read-only role see this one value without opening the raw schema.
CREATE VIEW clean.auction_price AS
SELECT a.cusip, a.issue_date,
       (r.record ->> 'high_price')::NUMERIC AS price_per_100
FROM clean.auction AS a
JOIN raw.record AS r ON r.load_id = a.load_id
                    AND r.record ->> 'cusip' = a.cusip
                    AND r.record ->> 'issue_date' = a.issue_date::TEXT
WHERE r.record ->> 'high_price' NOT IN ('', 'null');
