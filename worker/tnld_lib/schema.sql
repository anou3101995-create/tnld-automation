CREATE TABLE IF NOT EXISTS batches (
    batch_id TEXT PRIMARY KEY,
    period TEXT NOT NULL,
    trigger TEXT NOT NULL,
    started_at TEXT NOT NULL,
    finished_at TEXT,
    status TEXT NOT NULL DEFAULT 'running',
    rows_in INTEGER NOT NULL DEFAULT 0,
    rows_added INTEGER NOT NULL DEFAULT 0,
    backup_paths TEXT NOT NULL DEFAULT '[]',
    verify_ok INTEGER,
    message TEXT NOT NULL DEFAULT ''
);

CREATE TABLE IF NOT EXISTS daily_rows (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    batch_id TEXT NOT NULL REFERENCES batches(batch_id),
    period TEXT NOT NULL,
    run_at TEXT NOT NULL,
    source_workbook TEXT NOT NULL DEFAULT '',
    source_sheet TEXT NOT NULL,
    source_row INTEGER NOT NULL,
    source_fingerprint TEXT NOT NULL UNIQUE,
    truck TEXT NOT NULL DEFAULT '',
    refinery TEXT NOT NULL DEFAULT '',
    delivery_no TEXT NOT NULL DEFAULT '',
    invoice_no TEXT NOT NULL DEFAULT '',
    product TEXT NOT NULL DEFAULT '',
    quantity_l REAL,
    lrt30_l REAL,
    temp_orig REAL,
    den_orig REAL,
    loaded_date TEXT,
    received_date TEXT,
    temp_recv REAL,
    den_recv REAL,
    remark TEXT NOT NULL DEFAULT '',
    po TEXT NOT NULL DEFAULT '',
    im4 TEXT NOT NULL DEFAULT '',
    date_s TEXT,
    status TEXT NOT NULL DEFAULT 'pending'
        CHECK (status IN ('pending', 'written', 'verified', 'flagged', 'failed')),
    flags_json TEXT NOT NULL DEFAULT '[]',
    summary_row INTEGER,
    operation_row INTEGER,
    transit_row INTEGER
);

CREATE INDEX IF NOT EXISTS idx_daily_rows_period_status
    ON daily_rows(period, status);
CREATE INDEX IF NOT EXISTS idx_daily_rows_batch_id
    ON daily_rows(batch_id);
CREATE INDEX IF NOT EXISTS idx_batches_period_started_at
    ON batches(period, started_at);
