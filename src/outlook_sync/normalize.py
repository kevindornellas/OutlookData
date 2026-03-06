"""Normalize raw Microsoft Graph event dicts into a canonical DataFrame.

Output columns:
    graph_event_id  - Graph's immutable event id (used as dedup key in DB)
    developer_email - the mailbox owner's email (from _queried_email tag)
    start           - UTC-aware datetime
    end             - UTC-aware datetime
    duration_hours  - float
    subject         - str
    organizer       - organizer email str
    attendees       - comma-separated attendee emails
    is_all_day      - bool
    source_calendar - 'PTO' if event is detected as PTO, else 'Meeting'
    is_cancelled    - bool
"""
from __future__ import annotations

from datetime import timezone

import pandas as pd
from dateutil import parser as date_parser

_PTO_KEYWORDS = {"pto", "vacation", "ooo", "out of office", "time off", "holiday", "sick"}


def _parse_graph_dt(obj) -> pd.Timestamp | None:
    """Parse a Graph dateTime object {'dateTime': '...', 'timeZone': '...'}."""
    if obj is None:
        return None
    if isinstance(obj, dict):
        raw = obj.get("dateTime")
    else:
        raw = obj
    if not raw:
        return None
    dt = date_parser.parse(raw)
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return pd.Timestamp(dt).tz_convert("UTC")


def _is_pto(subject: str | None) -> bool:
    if not subject:
        return False
    lower = subject.lower()
    return any(kw in lower for kw in _PTO_KEYWORDS)


def normalize_events(raw_events: list[dict]) -> pd.DataFrame:
    """Convert a list of raw Graph event dicts to a normalised DataFrame.

    If raw_events is empty returns an empty DataFrame with the correct columns.
    """
    if not raw_events:
        return pd.DataFrame(
            columns=[
                "graph_event_id", "developer_email", "start", "end",
                "duration_hours", "subject", "organizer", "attendees",
                "is_all_day", "source_calendar", "is_cancelled",
            ]
        )

    rows = []
    for ev in raw_events:
        dev_email = ev.get("_queried_email") or ""
        start_dt  = _parse_graph_dt(ev.get("start"))
        end_dt    = _parse_graph_dt(ev.get("end"))

        if start_dt and end_dt:
            duration_h = (end_dt - start_dt).total_seconds() / 3600.0
        else:
            duration_h = 0.0

        subject = ev.get("subject") or ""

        org_block = ev.get("organizer") or {}
        org_email = (org_block.get("emailAddress") or {}).get("address") or ""

        att_list = ev.get("attendees") or []
        att_emails = [
            (a.get("emailAddress") or {}).get("address", "")
            for a in att_list
            if isinstance(a, dict)
        ]
        att_str = ",".join(e for e in att_emails if e)

        cal_type = ev.get("_source_calendar") or ("PTO" if _is_pto(subject) else "Meeting")

        rows.append(
            {
                "graph_event_id":  ev.get("id", ""),
                "developer_email": dev_email,
                "start":           start_dt,
                "end":             end_dt,
                "duration_hours":  round(duration_h, 4),
                "subject":         subject,
                "organizer":       org_email,
                "attendees":       att_str,
                "is_all_day":      bool(ev.get("isAllDay", False)),
                "source_calendar": cal_type,
                "is_cancelled":    bool(ev.get("isCancelled", False)),
            }
        )

    df = pd.DataFrame(rows)
    df["start"] = pd.to_datetime(df["start"], utc=True)
    df["end"]   = pd.to_datetime(df["end"],   utc=True)
    return df
