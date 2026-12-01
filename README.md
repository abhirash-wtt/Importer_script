# DDO++ Attendance Office Agent

One Windows office PC agent (Python) that:

1. Optionally pulls attendance from **eSSL eTimeTrackLite** into Excel  
2. Reads that Excel (or any file dropped in the folder)  
3. Converts it to JSON and POSTs it to the **DDO++ API**

No frontend, database, or Node.js in this repo.

---

## How it works

```
eSSL (optional)  -->  D:\Attendance\{Month} {Location}.xls  -->  importer  -->  DDO++ API
scripts\essl_export.py     e.g. Sep Agra.xls           scripts\importer_script.py
```

- Each office PC has its own `LOCATION_CODE` in `.env` (`AGRA` / `NOIDA` / `HYD`).
- eSSL export saves Excel using **current month + location**, e.g. `Sep Agra.xls`, `Sep Noida.xls`, `Sep Hyd.xls`.
- HR can also drop Excel into the same folder (`ATTENDANCE_DIR`, default `D:\Attendance`). No office subfolders needed.
- The importer tags every file with that PC’s location and uploads it.

---

## Folder layout

```
Importer_script/
  README.md                 <-- this guide + packages + .env template
  Setup.bat                 <-- double-click install package
  Uninstall.bat             <-- remove schedulers + Start Menu shortcuts
  install.ps1               <-- setup engine used by Setup.bat
  scripts/
    essl_export.py          <-- automate eSSL -> Excel
    importer_script.py      <-- Excel -> JSON -> API
    scheduler.ps1           <-- Task Scheduler wrapper for importer
    run_now.ps1             <-- manual "Run Attendance Now" button (export, then import)
    install_daily_scheduler.ps1
    install_essl_export_scheduler.ps1

  (created by Setup.bat, not in the clone)
  .env
  processed/ failed/ logs/ output/
```

### Python packages

`Setup.bat` installs these from this README (no separate `requirements.txt`):

```pip-requirements
xlrd>=2.0.1
openpyxl>=3.1.0
pywinauto>=0.6.8
comtypes>=1.4.0
```

### .env template

`Setup.bat` creates `.env` from this block if `.env` is missing (never commit the real `.env`):

```env-example
# Created by Setup.bat from README.md — edit LOCATION_CODE and token per office.
# Never commit the real .env file.

# REQUIRED per office: AGRA | NOIDA | HYD
# This PC's location — every Excel dropped locally is tagged with this code.
LOCATION_CODE=NOIDA

# Same API URL for every office unless the server team says otherwise
DDO_API_ENDPOINT=https://ddoplusnodeapi.walkingtree.tech/api/attendance/import

# REQUIRED: import token from the server team
ATTENDANCE_INTEGRATION_TOKEN=

# Optional fallback token name (used only if ATTENDANCE_INTEGRATION_TOKEN is empty)
DDO_API_TOKEN=

DDO_API_TIMEOUT_SECONDS=30
DDO_API_MAX_RETRIES=3
# POST at most 100 attendance rows per request, with a pause between chunks.
DDO_API_CHUNK_SIZE=100
DDO_API_CHUNK_DELAY_SECONDS=2

# If this PC hits SSL CERTIFICATE_VERIFY_FAILED (corporate proxy / self-signed chain):
# DDO_API_CA_FILE=C:\path\to\office-root-ca.pem
# Temporary only (disables TLS verify): DDO_API_INSECURE_SSL=1

# SINGLE drop folder for this PC — HR / anyone puts .xls/.xlsx here.
# No AGRA/NOIDA/HYD subfolders needed; location comes from LOCATION_CODE above.
ATTENDANCE_DIR=D:\Attendance

# Optional: wait this many seconds after Excel last-write before importing
DROP_STABLE_SECONDS=15

# Optional webhook when an import batch fails
DDO_ALERT_WEBHOOK_URL=

# Keep newest N batch_* JSON pairs under output/ (older ones auto-deleted)
OUTPUT_BATCH_KEEP=10
# Keep newest N Excel files under processed/ and failed/
ARCHIVE_KEEP=15

# Optional eSSL eTimeTrackLite automation (scripts/essl_export.py)
# ESSL_USER=essl
# ESSL_PASSWORD=essl
# Device Name values must match eSSL Device Management exactly (per office / floor).
# This office example (LGF=Lower ground, UGF=Upper ground); other branches change these:
# ESSL_DEVICES=LGF OUT,LGF IN,UGF OUT
# ESSL_SKIP_DEVICES=USB,UGF IN 1
# ESSL_REPORT=monthly-basic
# ESSL_COMPANY=WalkingTree
# Max seconds to wait for device download; on timeout or "Unable to connect" it continues to the report
# ESSL_DOWNLOAD_TIMEOUT=300

# Rolling export window — number of calendar days each eSSL run covers.
# 2 = yesterday + today (recommended): the next scheduled run re-fetches the
# same days, so a punch that landed just after one save is upserted later.
# 1 = today only (original single-day behaviour).
# ESSL_EXPORT_WINDOW_DAYS=2
```

---

## Setup (new PC / new clone)

### 1. Prerequisites

| Need | Notes |
|------|--------|
| Windows PC | Office machine where Excel is dropped |
| Python 3.10+ | Use normal `python.exe` (not free-threaded `py -3` / `python3.13t`) |
| Git | To clone and commit |
| eTimeTrackLite | Only if you use auto-export from eSSL |

### 2. One-click install package

```powershell
git clone <repo-url>
cd Importer_script
```

Then **double-click `Setup.bat`**.

That install package will:

1. Find Python, or install Python 3.12 with winget if missing  
2. Create runtime folders (`processed/`, `failed/`, `logs/`, `output/`)  
3. Create `.env` from the **.env template** above if missing  
4. `pip install` the packages listed under **Python packages** above  
5. Verify packages import  
6. Create the attendance drop folder (`D:\Attendance` by default)  
7. Open Notepad so you can set `LOCATION_CODE` and the API token  
8. **Register both Task Scheduler jobs** — 4 runs per day. Export only saves the Excel. Five minutes later the importer only uploads it.

   | Export (`DDO-eSSL-Export`) | Import (`DDO-Attendance-Importer`) | Punches this save is meant to include |
   |----------------------------|------------------------------------|----------------------------------------|
   | **10:50 AM** | **10:55 AM** | 12:00 AM – 10:55 AM |
   | **03:55 PM** | **04:00 PM** | 10:56 AM – 03:55 PM |
   | **07:55 PM** | **08:00 PM** | 03:56 PM – 07:55 PM |
   | **11:55 PM** | **12:00 AM** | 07:56 PM – 11:55 PM |

   - eSSL cannot export a punch-time slice. Each save is still **yesterday + today** (`ESSL_EXPORT_WINDOW_DAYS=2`). The API upserts, so the next run refreshes a punch that happened a few minutes after the previous save.
   - A punch after 11:55 PM is on the next calendar day in eSSL, or it waits for the next morning’s 10:50 save of yesterday. On the 1st of a month the morning save does not include the last day of the previous month.
   - If the PC was off at a scheduled time (power cut), both jobs run as soon as the PC is back and logged in. The importer first waits (up to 30 min) while `DDO-eSSL-Export` is running or has not yet run for its latest slot, so it never uploads before the new file exists.
9. Add **Start Menu** shortcuts under `DDO++ Attendance Agent`, plus a **`Run Attendance Now`** button on the Desktop

Skip scheduler registration if you only want packages/config:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\install.ps1 -SkipSchedulers
```

To remove schedulers and Start Menu shortcuts later, double-click **`Uninstall.bat`** (keeps this folder and `.env`).

### 3. Edit `.env` (required)

| Variable | What to put |
|----------|-------------|
| `LOCATION_CODE` | This PC’s office: `AGRA`, `NOIDA`, or `HYD` |
| `DDO_API_ENDPOINT` | Import API URL from the server team |
| `ATTENDANCE_INTEGRATION_TOKEN` | Shared import token from the server team |
| `ATTENDANCE_DIR` | Drop folder, usually `D:\Attendance` |

Full defaults live in the **.env template** above (Setup writes that into `.env`).

Optional eSSL settings (uncomment / set in `.env`; defaults match **this** office’s Device Management names):

| Variable | Example |
|----------|---------|
| `ESSL_USER` / `ESSL_PASSWORD` | `essl` / `essl` |
| `ESSL_DEVICES` | `LGF OUT,LGF IN,UGF OUT` |
| `ESSL_SKIP_DEVICES` | `USB,UGF IN 1` |
| `ESSL_REPORT` | `monthly-basic` |
| `ESSL_COMPANY` | `WalkingTree` |

**Per-branch devices:** each office edits `.env` only — do not hard-code other floors in the script.

| This office (example) | Meaning |
|-----------------------|---------|
| `LGF OUT` / `LGF IN` | Lower ground floor |
| `UGF OUT` / `UGF IN 1` | Upper ground floor (`UGF IN 1` skipped while buggy) |

Another branch with different readers just sets its own names, e.g.:

```env
ESSL_DEVICES=Floor1 IN,Floor1 OUT,Floor2 IN
ESSL_SKIP_DEVICES=USB
```

Names must match the **Device Name** column in eSSL exactly (spacing/spelling).

Notes:

- Export file name comes from `LOCATION_CODE` + current month (see below). You do not need `--export-name` for normal runs.
- When `UGF IN 1` is fixed here: remove it from `ESSL_SKIP_DEVICES` and add it to `ESSL_DEVICES`.

### 4. Create the drop folder

`Setup.bat` creates `ATTENDANCE_DIR` for you. To create it manually:

```powershell
mkdir D:\Attendance
```

Then put `.xls` / `.xlsx` files **directly** in that folder.

---

## Daily use

### Import Excel already in the drop folder

```powershell
python scripts\importer_script.py
```

One file:

```powershell
python scripts\importer_script.py --location NOIDA "C:\path\to\report.xls"
```

### Manual export from eSSL (recommended for smaller Excel)

On **Monthly Status Report** filter dialog, before Generate:

1. Report Type = **Basic Work Duration**
2. **From Date** = **yesterday**, **To Date** = **today**  
   (2-day rolling window so cross-midnight second-shift punch-outs are always captured;  
   use the same date for both only if you are exporting a specific historical day)
3. Tick **Filter Company**
4. Click **Deselect All**
5. Click **WalkingTree** only
6. Tick **Recalculate Attendance** (otherwise eSSL can report stale status / in-out times)
7. Click **Generate**
8. Export / Save As Excel into `D:\Attendance` (old file of the same name is moved to `D:\Attendance\previous\`)
   - Archived name looks like `Sep Agra_20260918_121824.xls`
   - The number is a timestamp: **`YYYYMMDD_HHMMSS`** when it was replaced  
     (e.g. `20260918_121824` = 18 Sep 2026 at 12:18:24). Not an employee/device ID.
9. Run importer: `python scripts\importer_script.py`

Filtering to Walking Tree keeps the file smaller and avoids API payload limits.

### Export from eSSL, then import (automated)

Default report is **Monthly Status → Basic Work Duration**, with **From = yesterday, To = today** (`ESSL_EXPORT_WINDOW_DAYS=2`), **Filter Company → WalkingTree**, then Generate. Previous Excel of the same name is moved to `ATTENDANCE_DIR\previous\` before save (and Confirm Save As → Yes is clicked if Windows still asks).

Optional overrides in `.env`:
- `ESSL_REPORT_DATE=YYYY-MM-DD` — pins the *To Date* to a specific day (From is still computed from the window)
- `ESSL_EXPORT_WINDOW_DAYS=1` — reverts to single-day export (old behaviour)

Full flow (device sync + monthly basic export + save to `D:\Attendance` + logout + Close):

```powershell
python scripts\essl_export.py
python scripts\importer_script.py
```

Saves as **`{Month} {Location}.xls`** in `ATTENDANCE_DIR` (old same-name file goes to `previous\`):

| `LOCATION_CODE` | Example file (September) |
|-----------------|--------------------------|
| `AGRA` | `Sep Agra.xls` |
| `NOIDA` | `Sep Noida.xls` |
| `HYD` | `Sep Hyd.xls` |

When a new export would overwrite that name, the previous file is moved to:

`ATTENDANCE_DIR\previous\{Month} {Location}_YYYYMMDD_HHMMSS.xls`

Example: `D:\Attendance\previous\Sep Agra_20260918_121824.xls`  
→ archived on **2026-09-18** at **12:18:24** (local PC time). The suffix is only a replace timestamp so you can tell older copies apart.

`previous\` keeps at most **5** files (newest). Older archives are deleted automatically after each new export.

Useful variants:

```powershell
python scripts\essl_export.py --skip-sync          # export only, no device download
python scripts\essl_export.py --sync-only          # devices only
python scripts\essl_export.py --login-only         # test login
python scripts\essl_export.py --report monthly-basic   # default: importer-compatible
python scripts\essl_export.py --report detailed        # Daily Detailed (importer does not parse yet)
python scripts\essl_export.py --export-name "Custom Name.xls"   # override default name
```

**Devices synced by default:** `LGF OUT`, `LGF IN`, `UGF OUT`  
**Skipped:** `USB`, `UGF IN 1` (add `UGF IN 1` back in `.env` when the device is fixed)

**Important:** eSSL automation needs an **unlocked** interactive desktop (monitor off is OK; Win+L lock is not). Keep the eSSL window visible while it runs.

### Manual run (if the scheduled run was missed)

HR double-clicks **`Run Attendance Now`** on the Desktop (also in Start Menu → `DDO++ Attendance Agent`). It:

1. Runs the eSSL export and waits for it to finish
2. Runs the importer only if the export succeeded
3. Shows a green **Done** or red **FAILED** message and waits for Enter

It refuses to start if a scheduled run is already in progress. Don't touch the mouse or keyboard while eSSL is being automated.

### Schedule (optional)

(Re-)register the 4-run schedule:

```powershell
# eSSL export — saves Excel at 10:50, 15:55, 19:55, 23:55
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install_essl_export_scheduler.ps1

# Importer — uploads only, 5 min later: 10:55, 16:00, 20:00, 00:00
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install_daily_scheduler.ps1
```

Both jobs catch up after a missed start (power cut / PC off). The importer always waits for `DDO-eSSL-Export` to finish before uploading.

Use custom times if needed:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install_essl_export_scheduler.ps1 -DailyTimes 10:50,15:55,19:55,23:55
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install_daily_scheduler.ps1       -DailyTimes 10:55,16:00,20:00,00:00
```

Unregister:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install_daily_scheduler.ps1 -Unregister
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install_essl_export_scheduler.ps1 -Unregister
```

After a scheduled run, check:

- `output\last_run.txt`
- `output\scheduler_runs.log`
- `logs\essl_export.log` (for eSSL)

---

## What eSSL export does (short)

1. Login to eTimeTrackLite  
2. Utilities → Device Management → select **LGF OUT / LGF IN / UGF OUT** (skip **USB** and **UGF IN 1**) → Start Download → wait  
3. Close dialogs until the main window is plain  
4. Attendance Reports → Monthly Reports → Monthly Status → **Report Type = Basic Work Duration**  
   then set **From Date = yesterday, To Date = today** (rolling 2-day window; controlled by `ESSL_EXPORT_WINDOW_DAYS`; override end date with `ESSL_REPORT_DATE`)  
   then **Filter Company → Deselect All → WalkingTree → tick Recalculate Attendance → Generate**  
5. Export Excel into `ATTENDANCE_DIR` as `{Month} {Location}.xls` (previous file is moved to `ATTENDANCE_DIR\previous\`)  
6. Close dialogs → Log Off (3rd toolbar icon) → Close on login dialog  

App path used by default:

`C:\Program Files (x86)\essl\eTimeTrackLite\eTimeTrackLite.exe`

---

## Commit / share this project safely

**Do commit**

- `scripts/`, `README.md`, `Setup.bat`, `Uninstall.bat`, `install.ps1`, `.gitignore`
- Non-secret code

**Do not commit** (already ignored)

- `.env` (tokens and office location; created by Setup from the README template)
- Excel files (`*.xls`, `*.xlsx`)
- Runtime folders created by Setup: `logs/`, `output/`, `processed/`, `failed/`

`output/` keeps runtime state (`last_run.json`, `processed_hashes.json`, logs) plus the **newest 10** `batch_*` import JSON pairs. Older batches and leftover handoff/sample files are deleted automatically after each import. Override with `OUTPUT_BATCH_KEEP` in `.env` if needed.

`processed/` and `failed/` each keep only the **newest 15** Excel files (override with `ARCHIVE_KEEP`).

Typical commit:

```powershell
git status
git add README.md Setup.bat Uninstall.bat install.ps1 scripts .gitignore
git commit -m "Describe why you changed something, not only what files moved."
```

Never put real tokens in the README `.env` template or in commit messages.

---

## Troubleshooting

| Problem | Fix |
|---------|-----|
| `xlrd` / `pywinauto` missing | Re-run `Setup.bat`, or `python -m pip install xlrd openpyxl pywinauto comtypes` with the same `python` you run scripts with |
| Python missing on a new PC | Run `Setup.bat` (uses winget), or install from https://www.python.org/downloads/ with PATH checked |
| Importer finds no files | Check `ATTENDANCE_DIR` exists and has `.xls`/`.xlsx`; check `LOCATION_CODE` |
| Wrong export name (e.g. `Sep Noida.xls` on Agra PC) | Set `LOCATION_CODE=AGRA` in `.env` and re-run; do not use a UTF-8 BOM-only broken `.env` |
| `CERTIFICATE_VERIFY_FAILED` / self-signed chain | Office proxy TLS inspect. Prefer `DDO_API_CA_FILE=` corporate root `.pem`; temporary: `DDO_API_INSECURE_SSL=1` then re-drop Excel and re-run importer |
| API / auth errors | Confirm token and `DDO_API_ENDPOINT` in `.env` |
| eSSL `Start Download` not found | Close other windows; leave eSSL visible; retry |
| Export file missing | Ensure `D:\Attendance` exists and is writable |
| `UGF IN 1` still selected | Confirm `ESSL_SKIP_DEVICES` includes `UGF IN 1` (default) |
| eSSL does nothing when PC locked | Unlock the session; schedule “Run only when user is logged on” |
| Wrong Python | Prefer `C:\Program Files\Python313\python.exe` over `py -3` free-threaded builds |

Debug UI dump (eSSL):

```powershell
python scripts\essl_export.py --dump-ui
```
