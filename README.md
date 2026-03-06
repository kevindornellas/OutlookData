# OutlookData

Syncs Microsoft Outlook calendar data — individual developer meetings and a shared PTO calendar — into the existing Jira SQL Server database so sprint-capacity models can account for real meeting load and time-off.

Calendar data is read directly from the **locally running Outlook desktop application** via the Windows COM automation interface (`win32com`). No Azure AD app registration, network token, or Microsoft Graph API access is required.

---

## What it does

| Step | Description |
|------|-------------|
| **Read teams** | Queries the `teams` table in the Jira database to get every developer's name, team, role, and email address. |
| **Check Outlook** | Verifies that the local Outlook application is reachable via COM. |
| **Fetch meetings** | Reads each developer's calendar from the locally running Outlook via MAPI. For the current user's own calendar the default folder is used; for other developers Outlook's existing shared/delegate calendar access is used. |
| **Fetch PTO** | Searches all MAPI stores and calendar sub-folders for the shared PTO calendar **"PTO Calendar - Technology and Platform Development Team"** and reads its events. |
| **Normalise** | Converts raw COM appointment data into a flat, typed schema (`developer_email`, `start`, `end`, `duration_hours`, `subject`, `organizer`, `attendees`, `is_all_day`, `source_calendar`, `is_cancelled`). |
| **Compute metrics** | Aggregates per-developer, per-period statistics: total meeting hours, meeting count, context-switch count (consecutive meetings with a gap <= configurable threshold), and PTO hours. |
| **Persist** | Upserts everything into three new tables in the Jira database (created automatically on first run — existing tables are never modified). |

### Database tables created

| Table | Key | Contents |
|-------|-----|----------|
| `calendar_events` | `(graph_event_id, developer_email)` | Raw normalised meeting events per developer |
| `pto_events` | `graph_event_id` | Raw PTO entries from the shared PTO calendar with the sprint date range stored for easy filtering |
| `developer_meeting_metrics` | `(developer_email, period_start, period_end)` | Aggregated metrics: meeting hours, count, context switches, PTO hours |

All upserts use SQL Server `MERGE`, so re-running the same date range updates existing rows rather than inserting duplicates.

---

## Prerequisites

- Python 3.10+
- **Microsoft Outlook desktop** installed and running on this machine
- ODBC Driver 17 (or 18) for SQL Server
- Access to the Jira SQL Server database
- For other developers' calendars: the local Outlook profile must already have delegate/shared-calendar access granted by those developers

---

## Installation

```powershell
# Clone and enter the repo
cd C:\repos\OutlookData

# Create and activate a virtual environment
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# Install dependencies
pip install -r requirements.txt
```

Dependencies: `pandas`, `sqlalchemy`, `pyodbc`, `pywin32`, `python-dateutil`.

---

## Configuration

### `db_config.json`

Sits at the repo root and is read automatically.

```json
{
    "server":   "sqlserver.your.domain",
    "database": "Jira",
    "username": "your_db_user",
    "password": "your_db_password",
    "driver":   "ODBC Driver 17 for SQL Server"
}
```

No authentication environment variables are needed. The app connects to Outlook directly using the current Windows user's MAPI session.

---

## Running the sync

```powershell
python scripts/sync_calendars.py --start 2026-02-16 --end 2026-02-27
```

### All CLI options

| Flag | Default | Description |
|------|---------|-------------|
| `--start` | *(required)* | Period start date, ISO-8601 (e.g. `2026-02-16`) |
| `--end` | *(required)* | Period end date, ISO-8601 (e.g. `2026-02-27`) |
| `--db-config` | `db_config.json` | Path to the database config file |
| `--ctx-threshold` | `30` | Minutes gap between meetings that counts as a context switch |
| `--events-table` | `calendar_events` | SQL table for raw meeting events |
| `--metrics-table` | `developer_meeting_metrics` | SQL table for aggregated metrics |
| `--pto-table` | `pto_events` | SQL table for raw PTO events |
| `--skip-pto` | off | Pass this flag to skip the PTO calendar sync |

### Examples

```powershell
# Standard sprint sync
python scripts/sync_calendars.py --start 2026-02-16 --end 2026-02-27

# Meetings only, skip PTO
python scripts/sync_calendars.py --start 2026-02-16 --end 2026-02-27 --skip-pto

# Custom context-switch threshold (15 minutes)
python scripts/sync_calendars.py --start 2026-02-16 --end 2026-02-27 --ctx-threshold 15

# Write to custom table names
python scripts/sync_calendars.py --start 2026-02-16 --end 2026-02-27 ``
    --events-table cal_raw --metrics-table cal_metrics --pto-table cal_pto
```

---

## How calendar access works

| Calendar | Access method |
|----------|--------------|
| **Own calendar** | `GetDefaultFolder(9)` on the current user's MAPI session |
| **Other developers** | `GetSharedDefaultFolder(recipient, 9)` — requires delegate/shared access already configured in Outlook |
| **PTO calendar** | Recursive folder search across all MAPI stores and sub-folders by display name |

Recurring events are fully expanded: `Items.IncludeRecurrences = True` is set before iteration so every occurrence within the requested date range is captured.

---

## Using the package interactively (notebook)

```python
from src.outlook_sync.db        import get_db_engine, get_developer_emails, PTO_CALENDAR_NAME
from src.outlook_sync.auth      import get_access_token
from src.outlook_sync.graph     import fetch_calendar_events_for_email, fetch_pto_calendar_events
from src.outlook_sync.normalize import normalize_events
from src.outlook_sync.metrics   import aggregate_meeting_metrics
from src.outlook_sync.store     import upsert_events, upsert_pto_events, upsert_metrics
import pandas as pd

engine = get_db_engine()              # reads db_config.json
emails = get_developer_emails(engine)

# Verify Outlook is reachable (raises RuntimeError if not)
get_access_token()

START, END = "2026-02-16", "2026-02-27"

# --- PTO calendar ---
raw_pto = fetch_pto_calendar_events(
    mailbox_email=emails[0],
    start_iso=START,
    end_iso=END,
    calendar_name=PTO_CALENDAR_NAME,
)
df_pto = normalize_events(raw_pto)
upsert_pto_events(engine, df_pto, period_start=START, period_end=END)

# --- Developer meeting calendars ---
all_events = []
for email in emails:
    raw = fetch_calendar_events_for_email(email, START, END)
    if raw:
        all_events.append(normalize_events(raw))

df_events = pd.concat(all_events, ignore_index=True)
upsert_events(engine, df_events)

# --- Aggregated metrics ---
df_metrics = aggregate_meeting_metrics(df_events, START, END, ctx_threshold_minutes=30)
upsert_metrics(engine, df_metrics)
```
