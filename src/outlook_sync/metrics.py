"""Compute per-developer meeting & PTO metrics for a time range.

Returns a DataFrame with one row per developer per period suitable for
upsert into the developer_meeting_metrics table.

Output columns:
    developer_email, period_start, period_end,
    meeting_hours, meeting_count, context_switches, pto_hours
"""
from __future__ import annotations

import pandas as pd


def aggregate_meeting_metrics(
    df_events: pd.DataFrame,
    period_start: str,
    period_end: str,
    ctx_threshold_minutes: int = 30,
) -> pd.DataFrame:
    """Aggregate meeting and PTO metrics per developer within [period_start, period_end].

    Args:
        df_events:              Normalised events DataFrame (from normalize.py).
        period_start:           ISO date string for window start (inclusive).
        period_end:             ISO date string for window end (inclusive).
        ctx_threshold_minutes:  Gap <= this value (minutes) between consecutive
                                meetings counts as a context switch.

    Returns:
        DataFrame with columns:
            developer_email, period_start, period_end,
            meeting_hours, meeting_count, context_switches, pto_hours
    """
    if df_events is None or df_events.empty:
        return pd.DataFrame(
            columns=[
                "developer_email", "period_start", "period_end",
                "meeting_hours", "meeting_count", "context_switches", "pto_hours",
            ]
        )

    ps = pd.Timestamp(period_start, tz="UTC")
    pe = pd.Timestamp(period_end,   tz="UTC")

    # Filter to the window and exclude cancelled events
    mask = (
        (df_events["start"] >= ps) &
        (df_events["end"]   <= pe) &
        (~df_events["is_cancelled"])
    )
    df = df_events[mask].copy()

    rows = []
    for dev_email, group in df.groupby("developer_email"):
        meetings = (
            group[group["source_calendar"] == "Meeting"]
            .sort_values("start")
            .reset_index(drop=True)
        )
        pto = group[group["source_calendar"] == "PTO"]

        meeting_hours = float(meetings["duration_hours"].sum())
        meeting_count = len(meetings)

        # Count context switches: consecutive meetings with a gap <= threshold
        ctx = 0
        if len(meetings) > 1:
            prev_end = meetings.at[0, "end"]
            for i in range(1, len(meetings)):
                gap_min = (meetings.at[i, "start"] - prev_end).total_seconds() / 60.0
                if 0 < gap_min <= ctx_threshold_minutes:
                    ctx += 1
                prev_end = meetings.at[i, "end"]

        pto_hours = float(pto["duration_hours"].sum())

        rows.append(
            {
                "developer_email": dev_email,
                "period_start":    period_start,
                "period_end":      period_end,
                "meeting_hours":   round(meeting_hours, 4),
                "meeting_count":   meeting_count,
                "context_switches": ctx,
                "pto_hours":       round(pto_hours, 4),
            }
        )

    return pd.DataFrame(rows)
