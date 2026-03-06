"""outlook_sync — Local Outlook calendar sync via COM automation."""
from .db        import get_db_engine, read_teams, get_developer_emails, PTO_CALENDAR_NAME, TEAMS_COLUMNS
from .auth      import get_access_token
from .graph     import fetch_calendar_events_for_email, fetch_pto_calendar_events, find_calendar_id_by_name
from .normalize import normalize_events
from .metrics   import aggregate_meeting_metrics
from .store     import upsert_events, upsert_metrics, upsert_pto_events

__all__ = [
    "get_db_engine",
    "read_teams",
    "get_developer_emails",
    "PTO_CALENDAR_NAME",
    "TEAMS_COLUMNS",
    "get_access_token",
    "fetch_calendar_events_for_email",
    "fetch_pto_calendar_events",
    "find_calendar_id_by_name",
    "normalize_events",
    "aggregate_meeting_metrics",
    "upsert_events",
    "upsert_metrics",
    "upsert_pto_events",
]
