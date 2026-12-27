-- One row per cell of a yield file, kept as text exactly as received.
CREATE TABLE raw.rate(
    load_id INTEGER NOT NULL REFERENCES audit.load_log(load_id),
    file_row     INTEGER NOT NULL,
    column_name TEXT NOT NULL,
    date_text   TEXT,
    value_text  TEXT,
    PRIMARY KEY (load_id, file_row, column_name)
);
