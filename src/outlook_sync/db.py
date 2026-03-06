"""Database connection and teams reader.

Reads db_config.json and connects to the Jira SQL Server database.
db_config.json keys expected:
    server, database, username, password, driver (optional, default ODBC Driver 17 for SQL Server)

Teams table schema (read-only, never modified):
    ID              int identity primary key
    Developer       varchar(50)   -- display name
    Team            varchar(50)   -- team / squad name
    Role            varchar(50)   -- job role
    ExperienceLevel varchar(50)   -- seniority level
    emailaddress    varchar(50)   -- Microsoft 365 / Outlook email (used as Graph identity)

Calendar constants:
    PTO_CALENDAR_NAME  -- display name of the shared PTO calendar to query via Microsoft Graph.
"""
from __future__ import annotations

import json
import urllib.parse
from typing import List

import pandas as pd
from sqlalchemy import create_engine, text

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# Display name of the shared PTO calendar in Microsoft 365.
PTO_CALENDAR_NAME: str = "PTO Calendar - Technology and Platform Development Team"

# Explicit column list that mirrors the teams table schema.
TEAMS_COLUMNS: List[str] = [
    "ID",
    "Developer",
    "Team",
    "Role",
    "ExperienceLevel",
    "emailaddress",
]


# ---------------------------------------------------------------------------
# Engine
# ---------------------------------------------------------------------------

def get_db_engine(config_path: str = "db_config.json"):
    """Build and return a SQLAlchemy engine from db_config.json."""
    with open(config_path, encoding="utf-8") as f:
        cfg = json.load(f)

    server   = cfg["server"]
    database = cfg["database"]
    username = cfg["username"]
    password = cfg["password"]
    driver   = cfg.get("driver", "ODBC Driver 17 for SQL Server")

    odbc = (
        f"DRIVER={{{driver}}};"
        f"SERVER={server};"
        f"DATABASE={database};"
        f"UID={username};"
        f"PWD={password};"
        "Encrypt=yes;TrustServerCertificate=yes;"
    )
    conn_str = f"mssql+pyodbc:///?odbc_connect={urllib.parse.quote_plus(odbc)}"
    return create_engine(conn_str, fast_executemany=True)


# ---------------------------------------------------------------------------
# Teams helpers
# ---------------------------------------------------------------------------

_TEAMS_SELECT = (
    "SELECT ID, Developer, Team, Role, ExperienceLevel, emailaddress FROM teams"
)


def read_teams(engine) -> pd.DataFrame:
    """Return every row from the teams table as a DataFrame.

    Columns returned (matching the DB schema exactly):
        ID, Developer, Team, Role, ExperienceLevel, emailaddress

    The DataFrame is indexed by ID for convenient lookup.
    """
    with engine.connect() as conn:
        df = pd.read_sql(text(_TEAMS_SELECT), conn)

    # Normalise email to lowercase for consistent Graph API matching.
    df["emailaddress"] = df["emailaddress"].str.strip().str.lower()
    df = df.set_index("ID")
    return df


def get_developer_emails(engine) -> List[str]:
    """Return a sorted list of unique developer email addresses from the teams table."""
    df = read_teams(engine)
    return sorted(df["emailaddress"].dropna().unique().tolist())
