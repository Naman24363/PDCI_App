# PDC India employee system

Local development uses Flask and SQLite. From the checkout with Python 3.11 or later run

    python -m venv .venv
    .venv/bin/python -m pip install -r requirements.txt
    .venv/bin/python check.py
    .venv/bin/python app.py

Keep port 5000 private. The first visitor can register the administrator on an empty database. After registration sign in, then use Accounts to create people and select each person to configure PF and salary. There are no default credentials. The ignored pdc.db contains all records including the audit log. Back it up securely. PDC_DB can select a different database file. Sessions expire on restart unless SESSION_KEY is supplied securely.

## Working assumptions

- Login IDs are unique, case-sensitive text. Dates use India time. Only a manager can correct a submitted mark or classify a weekly off. Weekly offs accrue at the start of each seven-day interval from joining or month start, capped at four. Prior-month credits are used first and expire at month end.
- Paid leave resets on January 1 and July 1. Approved single-day leave reserves the day immediately. Pending requests do not consume leave. Missing marks are left blank. Review them before payroll.
- Import attendance for the selected person from an Excel sheet with Date and Status headers. Use the exact options listed on the screen.
- Finalize payslips chronologically. For February–December 2026 select each month, enter actual amounts manually and verify net pay before finalizing. No historical balances are fabricated. PF uses the Salary line. ESIC shares require manual entry because the referenced sheet is unavailable. Editing salary recalculates PF and ordinary absence, so apply overrides last.
- Deposit refunds default to the second anniversary month using previously finalized deductions. December retention includes recorded accruals for the calendar year. Review amounts manually for partial contracts, missing months or early exits. Complete final payroll before deactivation, which blocks future payments and login. Frozen slips remain available to management.
- Before live use, obtain legal review of fines, employee explanations, deposit deductions and early-exit forfeiture. Use a private production deployment with HTTPS and backups. The bundled server is for development.
