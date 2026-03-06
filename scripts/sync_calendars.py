"""CLI entry point for the Outlook calendar sync (COM automation).

Reads calendar data from the locally running Microsoft Outlook application via
the MAPI COM interface — no Azure AD app registration or network token required.

Usage:
  python scripts/sync_calendars.py --start 2026-02-01 --end 2026-02-14

Requirements:
  - Microsoft Outlook must be installed and running on this machine.
  - pywin32 must be installed  (pip install pywin32).
  - For other developers' calendars the local Outlook profile must already have
    delegate / shared-calendar access granted by that developer.
"""
from __future__ import annotations

import argparse
import logging
import sys
import os

# Support running from repo root without installing the package
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import pandas as pd

from src.outlook_sync.db        import get_db_engine, get_developer_emails, PTO_CALENDAR_NAME
from src.outlook_sync.auth      import get_access_token
from src.outlook_sync.graph     import fetch_calendar_events_for_email, fetch_pto_calendar_events
from src.outlook_sync.normalize import normalize_events
from src.outlook_sync.metrics   import aggregate_meeting_metrics
from src.outlook_sync.store     import upsert_events, upsert_metrics, upsert_pto_events

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(name)s — %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("sync_calendars")


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Sync Outlook calendar events into the Jira DB.")
    p.add_argument("--start",      required=True,  help="Start date ISO-8601 e.g. 2026-02-01")
    p.add_argument("--end",        required=True,  help="End date   ISO-8601 e.g. 2026-02-14")
    p.add_argument("--db-config",  default="db_config.json", help="Path to db_config.json")
    p.add_argument("--ctx-threshold", type=int, default=30,
                   help="Context-switch gap threshold in minutes (default 30)")
    p.add_argument("--events-table",  default="calendar_events",
                   help="Target table for raw events (default: calendar_events)")
    p.add_argument("--metrics-table", default="developer_meeting_metrics",
                   help="Target table for aggregated metrics (default: developer_meeting_metrics)")
    p.add_argument("--pto-table", default="pto_events",
                   help="Target table for PTO events (default: pto_events)")
    p.add_argument("--skip-pto", action="store_true",
                   help="Skip fetching and storing PTO calendar events")
    return p.parse_args()


def main() -> None:
    args = parse_args()

    log.info("Connecting to database...")
    engine = get_db_engine(args.db_config)

    emails = get_developer_emails(engine)
    log.info("Found %d developer(s): %s", len(emails), emails)

    if not emails:
        log.warning("No emails found in teams table. Nothing to sync.")
        return

    log.info("Checking local Outlook COM interface...")
    get_access_token()   # raises RuntimeError if Outlook is not reachable

    # Fetch and normalise events for every developer
    all_events: list[pd.DataFrame] = []
    for email in emails:
        log.info("Fetching calendar events for %s  [%s → %s]", email, args.start, args.end)
        try:
            raw = fetch_calendar_events_for_email(email, args.start, args.end)
            if not raw:
                log.info("  No events returned for %s.", email)
                continue
            df_norm = normalize_events(raw)
            all_events.append(df_norm)
            log.info("  Normalised %d events for %s.", len(df_norm), email)
        except Exception as exc:
            log.warning("  Skipping %s due to error: %s", email, exc)

    if not all_events:
        log.warning("No events fetched for any developer. Nothing to write.")
        return

    df_events = pd.concat(all_events, ignore_index=True)
    log.info("Total events to upsert: %d", len(df_events))

    log.info("Upserting events into '%s'...", args.events_table)
    upsert_events(engine, df_events, table_name=args.events_table)

    log.info("Computing meeting metrics...")
    df_metrics = aggregate_meeting_metrics(
        df_events,
        period_start=args.start,
        period_end=args.end,
        ctx_threshold_minutes=args.ctx_threshold,
    )
    log.info("Metrics DataFrame:\n%s", df_metrics.to_string(index=False))

    log.info("Upserting metrics into '%s'...", args.metrics_table)
    upsert_metrics(engine, df_metrics, table_name=args.metrics_table)

    # -------------------------------------------------------------------
    # PTO calendar sync
    # -------------------------------------------------------------------
    if not args.skip_pto:
        log.info(
            "Fetching PTO calendar '%s'  [%s → %s]",
            PTO_CALENDAR_NAME, args.start, args.end,
        )
        try:
            raw_pto = fetch_pto_calendar_events(
                mailbox_email=emails[0],
                start_iso=args.start,
                end_iso=args.end,
                calendar_name=PTO_CALENDAR_NAME,
            )
            if raw_pto:
                df_pto = normalize_events(raw_pto)
                log.info("Normalised %d PTO events.", len(df_pto))
                log.info("Upserting PTO events into '%s'...", args.pto_table)
                upsert_pto_events(
                    engine,
                    df_pto,
                    table_name=args.pto_table,
                    period_start=args.start,
                    period_end=args.end,
                )
            else:
                log.info("No PTO events returned for the period.")
        except Exception as exc:
            log.warning("PTO sync failed: %s", exc)

    log.info("Done.")


if __name__ == "__main__":
    main()
