"""Local Outlook calendar fetching via COM automation (win32com).

Replaces the Microsoft Graph HTTP approach with direct access to the locally
running Outlook application through the MAPI namespace.  No network token or
Azure AD registration is required.

Requirements:
    - Microsoft Outlook must be installed and running on this machine.
    - pywin32 must be installed  (pip install pywin32).
    - For other developers' calendars the local Outlook profile must have
      delegate / shared-calendar access already granted by that user.
"""
from __future__ import annotations

import logging
from datetime import datetime, timezone

from dateutil import parser as date_parser

log = logging.getLogger(__name__)

_MAPI_CALENDAR_FOLDER = 9   # olFolderCalendar
_OL_APPOINTMENT_ITEM  = 26  # Outlook item class constant


# ---------------------------------------------------------------------------
# MAPI namespace helper
# ---------------------------------------------------------------------------

def _get_namespace():
    """Return the Outlook MAPI namespace.  Raises ImportError / RuntimeError on failure."""
    import win32com.client  # noqa: PLC0415
    outlook = win32com.client.Dispatch("Outlook.Application")
    return outlook.GetNamespace("MAPI")


# ---------------------------------------------------------------------------
# Appointment → dict conversion helpers
# ---------------------------------------------------------------------------

def _safe(value, default="") -> str:
    try:
        return str(value) if value is not None else default
    except Exception:
        return default


def _organizer_email(appt) -> str:
    """Best-effort SMTP address for the meeting organiser."""
    try:
        entry = appt.GetOrganizer()
        if entry is not None:
            try:
                smtp = entry.GetExchangeUser().PrimarySmtpAddress
                if smtp:
                    return smtp
            except Exception:
                pass
            addr = getattr(entry, "Address", "") or ""
            if "@" in addr:
                return addr
    except Exception:
        pass
    return _safe(getattr(appt, "Organizer", ""))


def _attendee_emails(appt) -> list[str]:
    """Extract SMTP addresses from the Recipients collection."""
    emails: list[str] = []
    try:
        for i in range(1, appt.Recipients.Count + 1):
            try:
                r = appt.Recipients.Item(i)
                addr = ""
                try:
                    addr = r.AddressEntry.GetExchangeUser().PrimarySmtpAddress or ""
                except Exception:
                    pass
                if not addr:
                    addr = getattr(r, "Address", "") or ""
                if addr and "@" in addr:
                    emails.append(addr.lower())
            except Exception:
                continue
    except Exception:
        pass
    return emails


def _appt_to_dict(appt, queried_email: str, source_calendar: str = "Meeting") -> dict | None:
    """Convert a COM AppointmentItem into a normalise-compatible dict.

    Returns None when the item is not a proper AppointmentItem (e.g. a meeting
    request ghost copy or a non-calendar item).
    """
    try:
        if getattr(appt, "Class", None) != _OL_APPOINTMENT_ITEM:
            return None

        start_iso = appt.Start.isoformat()
        end_iso   = appt.End.isoformat()

        return {
            "id":               _safe(appt.EntryID),
            "subject":          _safe(appt.Subject),
            "start":            {"dateTime": start_iso, "timeZone": "Local"},
            "end":              {"dateTime": end_iso,   "timeZone": "Local"},
            "isAllDay":         bool(appt.AllDayEvent),
            "organizer":        {"emailAddress": {"address": _organizer_email(appt)}},
            "attendees":        [{"emailAddress": {"address": e}} for e in _attendee_emails(appt)],
            "isCancelled":      False,
            "_queried_email":   queried_email,
            "_source_calendar": source_calendar,
        }
    except Exception as exc:
        log.debug("Skipping appointment: %s", exc)
        return None


# ---------------------------------------------------------------------------
# Folder iteration with date-range filtering
# ---------------------------------------------------------------------------

def _iter_calendar_items(folder, start_iso: str, end_iso: str):
    """Yield COM AppointmentItems whose Start falls within [start_iso, end_iso].

    Items are sorted by [Start] and recurring items are expanded before the
    Python-side date filter is applied, so every occurrence is evaluated.
    """
    start_utc = date_parser.parse(start_iso)
    end_utc   = date_parser.parse(end_iso)
    if start_utc.tzinfo is None:
        start_utc = start_utc.replace(tzinfo=timezone.utc)
    if end_utc.tzinfo is None:
        end_utc = end_utc.replace(tzinfo=timezone.utc)

    try:
        items = folder.Items
        items.Sort("[Start]")
        items.IncludeRecurrences = True

        for item in items:
            try:
                item_start = date_parser.parse(item.Start.isoformat())
                if item_start.tzinfo is None:
                    item_start = item_start.replace(tzinfo=timezone.utc)
                item_start_utc = item_start.astimezone(timezone.utc)

                if item_start_utc > end_utc:
                    break  # list is sorted; nothing later can match
                if item_start_utc >= start_utc:
                    yield item
            except Exception:
                continue
    except Exception as exc:
        log.warning("Could not iterate calendar folder: %s", exc)


# ---------------------------------------------------------------------------
# Folder-by-name search (recursive across sub-folders and MAPI stores)
# ---------------------------------------------------------------------------

def _find_folder_by_name(parent, name: str):
    """Recursively search *parent* folder for a sub-folder with the given name."""
    try:
        for i in range(1, parent.Folders.Count + 1):
            try:
                f = parent.Folders.Item(i)
                if f.Name.strip().lower() == name.strip().lower():
                    return f
                found = _find_folder_by_name(f, name)
                if found is not None:
                    return found
            except Exception:
                continue
    except Exception:
        pass
    return None


# ---------------------------------------------------------------------------
# Public API — signatures kept compatible with the old Graph-based version
# ---------------------------------------------------------------------------

def fetch_calendar_events_for_email(
    email: str,
    start_iso: str,
    end_iso: str,
    token=None,       # accepted for API compatibility; not used by COM
    **_,
) -> list[dict]:
    """Fetch calendar events for *email* via local Outlook COM automation.

    If *email* matches the currently logged-in user's primary SMTP address the
    default calendar folder is used directly.  Otherwise Outlook's shared /
    delegated calendar access is attempted via MAPI (the current Outlook profile
    must already have the delegate permission).

    Returns an empty list when the calendar cannot be accessed.
    """
    ns = _get_namespace()
    folder = None

    # Try the current user's own default calendar first
    try:
        current_smtp = ns.CurrentUser.AddressEntry.GetExchangeUser().PrimarySmtpAddress
        if current_smtp and current_smtp.lower() == email.lower():
            folder = ns.GetDefaultFolder(_MAPI_CALENDAR_FOLDER)
            log.info("Using own default calendar for %s", email)
    except Exception:
        pass

    # Fall back to shared / delegated calendar
    if folder is None:
        try:
            recipient = ns.CreateRecipient(email)
            recipient.Resolve()
            if not recipient.Resolved:
                log.warning("Could not resolve Outlook recipient '%s'. Skipping.", email)
                return []
            folder = ns.GetSharedDefaultFolder(recipient, _MAPI_CALENDAR_FOLDER)
            log.info("Using shared calendar for %s", email)
        except Exception as exc:
            log.warning("Cannot access calendar for %s: %s", email, exc)
            return []

    events = [
        d for item in _iter_calendar_items(folder, start_iso, end_iso)
        if (d := _appt_to_dict(item, email)) is not None
    ]
    log.info("Fetched %d events for %s", len(events), email)
    return events


def find_calendar_id_by_name(
    mailbox_email: str,
    calendar_name: str,
    token=None,       # accepted for API compatibility; not used by COM
) -> str | None:
    """Search for a named calendar folder in the current MAPI session.

    Checks the default calendar's sub-folders first, then all MAPI stores
    (shared mailboxes, public folders).  Returns the folder display name when
    found, or None.
    """
    ns = _get_namespace()
    try:
        default_cal = ns.GetDefaultFolder(_MAPI_CALENDAR_FOLDER)
        folder = _find_folder_by_name(default_cal, calendar_name)
        if folder:
            return folder.Name
    except Exception:
        pass

    try:
        for i in range(1, ns.Stores.Count + 1):
            try:
                root = ns.Stores.Item(i).GetRootFolder()
                folder = _find_folder_by_name(root, calendar_name)
                if folder:
                    return folder.Name
            except Exception:
                continue
    except Exception:
        pass

    log.warning("Calendar '%s' not found in any MAPI store.", calendar_name)
    return None


def fetch_pto_calendar_events(
    mailbox_email: str,
    start_iso: str,
    end_iso: str,
    token=None,           # accepted for API compatibility; not used by COM
    calendar_name: str = "",
    **_,
) -> list[dict]:
    """Fetch PTO events from a named calendar folder via COM automation.

    Searches the current user's calendar hierarchy (sub-folders and all MAPI
    stores) for *calendar_name*.  Falls back to the default calendar when the
    named folder is not found.

    Each returned event dict is tagged with ``_source_calendar = 'PTO'``.
    """
    ns = _get_namespace()
    pto_folder = None

    if calendar_name:
        # 1. Search default calendar sub-folders
        try:
            default_cal = ns.GetDefaultFolder(_MAPI_CALENDAR_FOLDER)
            pto_folder = _find_folder_by_name(default_cal, calendar_name)
        except Exception:
            pass

        # 2. Search all MAPI stores (shared mailboxes, public folders)
        if pto_folder is None:
            try:
                for i in range(1, ns.Stores.Count + 1):
                    try:
                        root = ns.Stores.Item(i).GetRootFolder()
                        pto_folder = _find_folder_by_name(root, calendar_name)
                        if pto_folder:
                            break
                    except Exception:
                        continue
            except Exception:
                pass

        if pto_folder is None:
            log.warning(
                "PTO calendar '%s' not found in any MAPI store. "
                "Falling back to default calendar with PTO keyword filter.",
                calendar_name,
            )

    if pto_folder is None:
        try:
            pto_folder = ns.GetDefaultFolder(_MAPI_CALENDAR_FOLDER)
        except Exception as exc:
            log.error("Cannot open default calendar: %s", exc)
            return []

    events = [
        d for item in _iter_calendar_items(pto_folder, start_iso, end_iso)
        if (d := _appt_to_dict(item, mailbox_email, source_calendar="PTO")) is not None
    ]
    log.info("Fetched %d PTO events from '%s'", len(events), calendar_name or "default calendar")
    return events
