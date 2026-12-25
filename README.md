# PDC India employee system

## Windows setup with PowerShell

Install [Python 3.11 or newer](https://www.python.org/downloads/windows/) and [Git for Windows](https://gitforwindows.org/). Open PowerShell. If you already have the project, open PowerShell in the folder containing `app.py` and skip the clone step.

### 1. Get the project

```powershell
git clone https://github.com/Naman24363/PDCI_App.git
Set-Location .\PDCI_App
```

### 2. Install and check

Run these commands one at a time in the project folder. Skip the first command if you already created `.venv`.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe check.py
```

These commands use the virtual environment directly. You can leave PowerShell's execution policy unchanged. The requirements include `tzdata` for India time.

The check uses a temporary database and leaves employee records untouched. Wait for this message and a return to the PowerShell prompt without a traceback.

```text
Empty setup, CSRF rejection, exports, time zone and database cleanup passed
```

### 3. Start the app

```powershell
.\.venv\Scripts\python.exe app.py
```

Open [http://127.0.0.1:5000](http://127.0.0.1:5000) on the same computer. Keep PowerShell open while using the app. Press **Ctrl+C** to stop it. To start it again, run just the command above from the project folder.

On first use, select **Create administrator** and choose your own login ID and password. The first visitor can create this account, so keep the server private. Sign in and use **Accounts** to add people and configure salary and PF. There are no default credentials or sample records.

## Update an existing Windows installation

Stop the server with **Ctrl+C**. If you cloned the repository using Git, run these commands from the project folder. This also updates older copies that reported `WinError 32` on `empty.db` after the checks.

```powershell
git pull --ff-only origin main
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe check.py
```

If you downloaded a ZIP instead, get the latest ZIP from **Code → Download ZIP**. Extract it separately and copy the updated source files into your project folder. Preserve your database and virtual environment. Run the install and check commands above, skipping `git pull`. Then start the app using step 3.

## Local data

The default SQLite file `pdc.db` contains employee records and the audit log. Git ignores it. Stop the server before backing it up and keep backups private. Avoid storing a live payroll database in a folder synced by OneDrive. You can set `PDC_DB` to a private local database path before starting the app. Changing the path to a new file starts an empty database and does not transfer existing records.

Sessions expire on restart unless you supply a persistent `SESSION_KEY` securely.

## Working assumptions

- Login IDs are unique, case-sensitive text. Dates use India time. Only a manager can correct a submitted mark or classify a weekly off. Weekly offs accrue at the start of each seven-day interval from joining or month start, capped at four. Prior-month credits are used first and expire at month end.
- Paid leave resets on January 1 and July 1. Approved single-day leave reserves the day immediately. Pending requests do not consume leave. Missing marks are left blank. Review them before payroll.
- Import attendance for the selected person from an Excel sheet with Date and Status headers. Use the exact options listed on the screen.
- Finalize payslips chronologically. For February–December 2026 select each month, enter actual amounts manually and verify net pay before finalizing. No historical balances are fabricated. PF uses the Salary line. ESIC shares require manual entry because the referenced sheet is unavailable. Editing salary recalculates PF and ordinary absence, so apply overrides last.
- Deposit refunds default to the second anniversary month using previously finalized deductions. December retention includes recorded accruals for the calendar year. Review amounts manually for partial contracts, missing months or early exits. Complete final payroll before deactivation, which blocks future payments and login. Frozen slips remain available to management.
- Before live use, obtain legal review of fines, employee explanations, deposit deductions and early-exit forfeiture. Use a private production deployment with HTTPS and backups. The bundled server is for development.
