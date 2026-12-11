-- Optional SQL script to inspect or pre-create the History Log table in DBeaver (PostgreSQL).
-- Note: The Streamlit app also executes CREATE TABLE IF NOT EXISTS automatically on startup.

CREATE TABLE IF NOT EXISTS exported_invoices (
    id SERIAL PRIMARY KEY,
    module TEXT NOT NULL,                  -- 'service' | 'parts' | 'sales'
    invoice_number TEXT NOT NULL,          -- e.g. '01S26120001'
    doc_code TEXT NOT NULL,                -- 'ARI' | 'ARC'
    amount DOUBLE PRECISION NOT NULL,      -- TOTALVALUE (2 decimals)
    doc_date TEXT,
    branch TEXT,
    subaccount TEXT,
    narrative TEXT,
    source TEXT NOT NULL,                  -- 'download' | 'manual_confirm' | 'imported_xlsx'
    batch_token TEXT,
    exported_at TEXT NOT NULL,
    UNIQUE(module, invoice_number, doc_code)
);

CREATE INDEX IF NOT EXISTS idx_exp_mod_inv
    ON exported_invoices (module, invoice_number);
