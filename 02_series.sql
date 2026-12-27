-- One row per yield series.
CREATE TABLE clean.series (
    series_id TEXT PRIMARY KEY,
    source TEXT NOT NULL,
    column_name TEXT NOT NULL,
    maturity_months INTEGER,
    unit TEXT NOT NULL CHECK (unit IN ('percent', 'index')),
    description TEXT NOT NULL
);

INSERT INTO clean.series VALUES
    ('UST_2Y',  'US Treasury', '2 Yr',  24,  'percent', '2-year Treasury par yield'),
    ('UST_3Y',  'US Treasury', '3 Yr',  36,  'percent', '3-year Treasury par yield'),
    ('UST_5Y',  'US Treasury', '5 Yr',  60,  'percent', '5-year Treasury par yield'),
    ('UST_7Y',  'US Treasury', '7 Yr',  84,  'percent', '7-year Treasury par yield'),
    ('UST_10Y', 'US Treasury', '10 Yr', 120, 'percent', '10-year Treasury par yield');
