"""Idempotent DB persistence for calendar events and meeting metrics.

Uses SQL Server MERGE statements so running the same date range twice
will UPDATE existing rows rather than insert duplicates.

Tables created automatically if they do not exist:
    calendar_events           — raw normalised meeting events, deduped on graph_event_id + developer_email
    pto_events                — raw PTO entries from the shared PTO calendar, deduped on graph_event_id
    developer_meeting_metrics — aggregated metrics, deduped on developer_email + period_start + period_end
"""
from __future__ import annotations

import logging
from datetime import datetime

import pandas as pd
from sqlalchemy import text

log = logging.getLogger(__name__)

# --------------------------------------------------------------------------- #
# DDL                                                                          #
# --------------------------------------------------------------------------- #

_DDL_EVENTS = """
IF NOT EXISTS (
    SELECT 1 FROM sys.tables WHERE name = 'calendar_events'
)
BEGIN
    CREATE TABLE calendar_events (
        id               INT IDENTITY(1,1) PRIMARY KEY,
        graph_event_id   NVARCHAR(255)  NOT NULL,
        developer_email  NVARCHAR(255)  NOT NULL,
        start_utc        DATETIMEOFFSET NULL,
        end_utc          DATETIMEOFFSET NULL,
        duration_hours   FLOAT          NULL,
        subject          NVARCHAR(1000) NULL,
        organizer        NVARCHAR(255)  NULL,
        attendees        NVARCHAR(MAX)  NULL,
        is_all_day       BIT            NOT NULL DEFAULT 0,
        source_calendar  NVARCHAR(50)   NULL,
        is_cancelled     BIT            NOT NULL DEFAULT 0,
        synced_at        DATETIME2      NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT UQ_calendar_events UNIQUE (graph_event_id, developer_email)
    );
END
"""

_DDL_PTO_EVENTS = """
IF NOT EXISTS (
    SELECT 1 FROM sys.tables WHERE name = 'pto_events'
)
BEGIN
    CREATE TABLE pto_events (
        id               INT IDENTITY(1,1) PRIMARY KEY,
        graph_event_id   NVARCHAR(255)  NOT NULL,
        start_utc        DATETIMEOFFSET NULL,
        end_utc          DATETIMEOFFSET NULL,
        duration_hours   FLOAT          NULL,
        subject          NVARCHAR(1000) NULL,
        organizer        NVARCHAR(255)  NULL,
        attendees        NVARCHAR(MAX)  NULL,
        is_all_day       BIT            NOT NULL DEFAULT 0,
        is_cancelled     BIT            NOT NULL DEFAULT 0,
        calendar_name    NVARCHAR(500)  NULL,
        period_start     DATE           NULL,
        period_end       DATE           NULL,
        synced_at        DATETIME2      NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT UQ_pto_events UNIQUE (graph_event_id)
    );
END
"""

_DDL_METRICS = """
IF NOT EXISTS (
    SELECT 1 FROM sys.tables WHERE name = 'developer_meeting_metrics'
)
BEGIN
    CREATE TABLE developer_meeting_metrics (
        id               INT IDENTITY(1,1) PRIMARY KEY,
        developer_email  NVARCHAR(255) NOT NULL,
        period_start     DATE          NOT NULL,
        period_end       DATE          NOT NULL,
        meeting_hours    FLOAT         NULL,
        meeting_count    INT           NULL,
        context_switches INT           NULL,
        pto_hours        FLOAT         NULL,
        updated_at       DATETIME2     NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT UQ_dev_metrics UNIQUE (developer_email, period_start, period_end)
    );
END
"""

# --------------------------------------------------------------------------- #
# Helpers                                                                      #
# --------------------------------------------------------------------------- #

def _ensure_tables(conn) -> None:
    conn.execute(text(_DDL_EVENTS))
    conn.execute(text(_DDL_PTO_EVENTS))
    conn.execute(text(_DDL_METRICS))
    conn.commit()


def _to_datetimeoffset(ts) -> str | None:
    """Convert a pandas Timestamp or None to a SQL Server DATETIMEOFFSET string."""
    if ts is None or (isinstance(ts, float)):
        return None
    try:
        t = pd.Timestamp(ts)
        if t.tzinfo is None:
            t = t.tz_localize("UTC")
        return t.isoformat()
    except Exception:
        return None


# --------------------------------------------------------------------------- #
# Public API                                                                   #
# --------------------------------------------------------------------------- #

def upsert_events(
    engine,
    df: pd.DataFrame,
    table_name: str = "calendar_events",
) -> int:
    """Upsert normalised calendar events. Returns number of rows processed."""
    if df is None or df.empty:
        log.info("No events to upsert.")
        return 0

    with engine.begin() as conn:
        _ensure_tables(conn)

        merge_sql = f"""
MERGE INTO {table_name} WITH (HOLDLOCK) AS target
USING (VALUES (
    :graph_event_id,
    :developer_email,
    CAST(:start_utc AS DATETIMEOFFSET),
    CAST(:end_utc   AS DATETIMEOFFSET),
    :duration_hours,
    :subject,
    :organizer,
    :attendees,
    :is_all_day,
    :source_calendar,
    :is_cancelled
)) AS source (
    graph_event_id, developer_email, start_utc, end_utc, duration_hours,
    subject, organizer, attendees, is_all_day, source_calendar, is_cancelled
)
ON  target.graph_event_id  = source.graph_event_id
AND target.developer_email = source.developer_email
WHEN MATCHED THEN
    UPDATE SET
        start_utc        = source.start_utc,
        end_utc          = source.end_utc,
        duration_hours   = source.duration_hours,
        subject          = source.subject,
        organizer        = source.organizer,
        attendees        = source.attendees,
        is_all_day       = source.is_all_day,
        source_calendar  = source.source_calendar,
        is_cancelled     = source.is_cancelled,
        synced_at        = GETUTCDATE()
WHEN NOT MATCHED THEN
    INSERT (
        graph_event_id, developer_email, start_utc, end_utc, duration_hours,
        subject, organizer, attendees, is_all_day, source_calendar, is_cancelled
    )
    VALUES (
        source.graph_event_id, source.developer_email, source.start_utc,
        source.end_utc, source.duration_hours, source.subject, source.organizer,
        source.attendees, source.is_all_day, source.source_calendar, source.is_cancelled
    );
"""
        count = 0
        for _, row in df.iterrows():
            conn.execute(
                text(merge_sql),
                {
                    "graph_event_id":  row.get("graph_event_id", ""),
                    "developer_email": row.get("developer_email", ""),
                    "start_utc":       _to_datetimeoffset(row.get("start")),
                    "end_utc":         _to_datetimeoffset(row.get("end")),
                    "duration_hours":  row.get("duration_hours"),
                    "subject":         str(row.get("subject") or "")[:1000],
                    "organizer":       str(row.get("organizer") or "")[:255],
                    "attendees":       str(row.get("attendees") or ""),
                    "is_all_day":      int(bool(row.get("is_all_day", False))),
                    "source_calendar": str(row.get("source_calendar") or "")[:50],
                    "is_cancelled":    int(bool(row.get("is_cancelled", False))),
                },
            )
            count += 1
        conn.commit()

    log.info("Upserted %d event rows into %s.", count, table_name)
    return count


def upsert_pto_events(
    engine,
    df: pd.DataFrame,
    table_name: str = "pto_events",
    period_start: str | None = None,
    period_end: str | None = None,
) -> int:
    """Upsert PTO events from the shared PTO calendar. Returns number of rows processed.

    Dedup key: graph_event_id (each PTO entry is unique across all developers).
    *period_start* / *period_end* are stored as metadata so queries can filter by sprint.
    """
    if df is None or df.empty:
        log.info("No PTO events to upsert.")
        return 0

    with engine.begin() as conn:
        _ensure_tables(conn)

        merge_sql = f"""
MERGE INTO {table_name} WITH (HOLDLOCK) AS target
USING (VALUES (
    :graph_event_id,
    CAST(:start_utc AS DATETIMEOFFSET),
    CAST(:end_utc   AS DATETIMEOFFSET),
    :duration_hours,
    :subject,
    :organizer,
    :attendees,
    :is_all_day,
    :is_cancelled,
    :calendar_name,
    CAST(:period_start AS DATE),
    CAST(:period_end   AS DATE)
)) AS source (
    graph_event_id, start_utc, end_utc, duration_hours,
    subject, organizer, attendees, is_all_day, is_cancelled,
    calendar_name, period_start, period_end
)
ON target.graph_event_id = source.graph_event_id
WHEN MATCHED THEN
    UPDATE SET
        start_utc      = source.start_utc,
        end_utc        = source.end_utc,
        duration_hours = source.duration_hours,
        subject        = source.subject,
        organizer      = source.organizer,
        attendees      = source.attendees,
        is_all_day     = source.is_all_day,
        is_cancelled   = source.is_cancelled,
        calendar_name  = source.calendar_name,
        period_start   = source.period_start,
        period_end     = source.period_end,
        synced_at      = GETUTCDATE()
WHEN NOT MATCHED THEN
    INSERT (
        graph_event_id, start_utc, end_utc, duration_hours,
        subject, organizer, attendees, is_all_day, is_cancelled,
        calendar_name, period_start, period_end
    )
    VALUES (
        source.graph_event_id, source.start_utc, source.end_utc, source.duration_hours,
        source.subject, source.organizer, source.attendees, source.is_all_day,
        source.is_cancelled, source.calendar_name, source.period_start, source.period_end
    );
"""
        count = 0
        for _, row in df.iterrows():
            conn.execute(
                text(merge_sql),
                {
                    "graph_event_id": row.get("graph_event_id", ""),
                    "start_utc":      _to_datetimeoffset(row.get("start")),
                    "end_utc":        _to_datetimeoffset(row.get("end")),
                    "duration_hours": row.get("duration_hours"),
                    "subject":        str(row.get("subject") or "")[:1000],
                    "organizer":      str(row.get("organizer") or "")[:255],
                    "attendees":      str(row.get("attendees") or ""),
                    "is_all_day":     int(bool(row.get("is_all_day", False))),
                    "is_cancelled":   int(bool(row.get("is_cancelled", False))),
                    "calendar_name":  str(row.get("source_calendar") or "")[:500],
                    "period_start":   str(period_start) if period_start else None,
                    "period_end":     str(period_end)   if period_end   else None,
                },
            )
            count += 1
        conn.commit()

    log.info("Upserted %d PTO event rows into %s.", count, table_name)
    return count


def upsert_metrics(
    engine,
    df: pd.DataFrame,
    table_name: str = "developer_meeting_metrics",
) -> int:
    """Upsert aggregated meeting metrics. Returns number of rows processed.

    Dedup key: (developer_email, period_start, period_end).
    Running the same date range again will overwrite previous values.
    """
    if df is None or df.empty:
        log.info("No metrics to upsert.")
        return 0

    with engine.begin() as conn:
        _ensure_tables(conn)

        merge_sql = f"""
MERGE INTO {table_name} WITH (HOLDLOCK) AS target
USING (VALUES (
    :developer_email,
    CAST(:period_start AS DATE),
    CAST(:period_end   AS DATE),
    :meeting_hours,
    :meeting_count,
    :context_switches,
    :pto_hours
)) AS source (
    developer_email, period_start, period_end,
    meeting_hours, meeting_count, context_switches, pto_hours
)
ON  target.developer_email = source.developer_email
AND target.period_start    = source.period_start
AND target.period_end      = source.period_end
WHEN MATCHED THEN
    UPDATE SET
        meeting_hours    = source.meeting_hours,
        meeting_count    = source.meeting_count,
        context_switches = source.context_switches,
        pto_hours        = source.pto_hours,
        updated_at       = GETUTCDATE()
WHEN NOT MATCHED THEN
    INSERT (
        developer_email, period_start, period_end,
        meeting_hours, meeting_count, context_switches, pto_hours
    )
    VALUES (
        source.developer_email, source.period_start, source.period_end,
        source.meeting_hours, source.meeting_count, source.context_switches,
        source.pto_hours
    );
"""
        count = 0
        for _, row in df.iterrows():
            conn.execute(
                text(merge_sql),
                {
                    "developer_email": row.get("developer_email", ""),
                    "period_start":    str(row.get("period_start", "")),
                    "period_end":      str(row.get("period_end", "")),
                    "meeting_hours":   row.get("meeting_hours"),
                    "meeting_count":   int(row.get("meeting_count", 0)),
                    "context_switches": int(row.get("context_switches", 0)),
                    "pto_hours":       row.get("pto_hours"),
                },
            )
            count += 1
        conn.commit()

    log.info("Upserted %d metric rows into %s.", count, table_name)
    return count
