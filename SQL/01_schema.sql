-- Benefits receivables reconciliation: tables (synthetic data only)
--
-- HR tables are effective-dated, the way an HR system export usually is: a row is true from
-- effective_start_date through effective_end_date, and the current row ends 9999-12-31.
-- Dates are ISO text (YYYY-MM-DD) so BETWEEN works on them. Money is REAL, rounded to cents.

DROP TABLE IF EXISTS person;
CREATE TABLE person (
    person_number  INTEGER PRIMARY KEY,
    first_name     TEXT NOT NULL,
    last_name      TEXT NOT NULL,
    ssn            TEXT NOT NULL UNIQUE,     -- synthetic 900-range; used only to match vendor reports
    date_of_birth  TEXT NOT NULL,
    date_of_death  TEXT
);

DROP TABLE IF EXISTS assignment_history;
CREATE TABLE assignment_history (            -- one row per payroll relationship
    person_number         INTEGER NOT NULL REFERENCES person,
    payroll_relationship  TEXT NOT NULL,
    region                INTEGER NOT NULL,
    division              TEXT NOT NULL,
    legal_entity          TEXT NOT NULL,
    business_unit         TEXT NOT NULL,
    employee_status       TEXT NOT NULL,
    effective_start_date  TEXT NOT NULL,     -- the hire date
    effective_end_date    TEXT NOT NULL,     -- the day before the next hire, or 9999-12-31
    PRIMARY KEY (person_number, effective_start_date)
);

DROP TABLE IF EXISTS benefit_enrollment_history;
CREATE TABLE benefit_enrollment_history (    -- the 12 monthly billing reports, collapsed into date ranges
    person_number         INTEGER NOT NULL REFERENCES person,
    worker_type           TEXT NOT NULL,     -- Retiree or COBRA
    payment_method        TEXT NOT NULL,
    division              TEXT NOT NULL,
    medical               REAL NOT NULL,
    dental                REAL NOT NULL,
    total_premium         REAL NOT NULL,
    medicare_eligible     TEXT NOT NULL,
    dependent_turning_26  TEXT NOT NULL,
    effective_start_date  TEXT NOT NULL,
    effective_end_date    TEXT NOT NULL,
    PRIMARY KEY (person_number, effective_start_date)
);

DROP TABLE IF EXISTS dependent;
CREATE TABLE dependent (
    person_number  INTEGER NOT NULL REFERENCES person,
    first_name     TEXT NOT NULL,
    last_name      TEXT NOT NULL,
    relationship   TEXT NOT NULL,
    date_of_birth  TEXT NOT NULL
);

DROP TABLE IF EXISTS receipt_staging;
CREATE TABLE receipt_staging (               -- every receipt line as it arrived, before matching
    source          TEXT NOT NULL,           -- Vendor 1, Vendor 2, Internal ACH
    file_name       TEXT NOT NULL,
    coverage_month  TEXT NOT NULL,
    person_number   INTEGER,                 -- only Internal ACH sends it
    first_name      TEXT NOT NULL,
    last_name       TEXT NOT NULL,
    ssn_last4       TEXT,                    -- the vendors mask the SSN to the last 4 digits
    amount          REAL NOT NULL,
    draft_date      TEXT NOT NULL
);

DROP TABLE IF EXISTS payment_log;
CREATE TABLE payment_log (
    person_number   INTEGER NOT NULL,
    first_name      TEXT NOT NULL,
    last_name       TEXT NOT NULL,
    account_number  INTEGER NOT NULL,
    action          TEXT NOT NULL,           -- Check, Off-cycle, Return, Refund
    action_date     TEXT NOT NULL,
    amount          REAL NOT NULL
);

DROP TABLE IF EXISTS ledger_detail;
CREATE TABLE ledger_detail (                 -- per person, debits only
    report_month    TEXT NOT NULL,
    person_number   INTEGER NOT NULL,
    account_number  INTEGER NOT NULL,
    business_unit   TEXT NOT NULL,
    debit           REAL NOT NULL
);

DROP TABLE IF EXISTS ledger_posting;
CREATE TABLE ledger_posting (                -- the bulk journal entries
    report_month     TEXT NOT NULL,
    transaction_id   TEXT NOT NULL PRIMARY KEY,
    post_number      TEXT NOT NULL,
    accounting_date  TEXT NOT NULL,
    account_number   INTEGER NOT NULL,
    description      TEXT NOT NULL,
    debit            REAL NOT NULL DEFAULT 0,
    credit           REAL NOT NULL DEFAULT 0
);

DROP TABLE IF EXISTS month_calendar;
CREATE TABLE month_calendar (
    month_start  TEXT PRIMARY KEY,
    month_end    TEXT NOT NULL
);

DROP TABLE IF EXISTS load_log;
CREATE TABLE load_log (                      -- one row per file read: what came in and whether it checked out
    source         TEXT NOT NULL,
    file_name      TEXT NOT NULL,
    report_month   TEXT,
    rows_read      INTEGER NOT NULL,
    amount_total   REAL,
    footer_total   REAL,
    status         TEXT NOT NULL
);
