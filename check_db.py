"""Test the PostgreSQL connection described by the CITL_* environment variables.

Run this from the machine where the values are set, for example before wiring
them into Render:

    set CITL_DATABASE_URL=postgresql://user:password@host/dbname?sslmode=require
    .venv\\Scripts\\python.exe check_db.py

Or with individual values:

    set CITL_DB_HOST=ep-xxx.aws.neon.tech
    set CITL_DB_PORT=5432
    set CITL_DB_USER=user
    set CITL_DB_PASSWORD=...
    set CITL_DB_NAME=neondb
    set CITL_DB_SSLMODE=require

It reports whether the server is reachable, which databases exist and whether
the application tables are present. It never prints the password.
"""

from __future__ import annotations

import os
import sys
from urllib.parse import urlsplit

import psycopg

# Read .env so the script sees the same settings as the application.
try:
    from dotenv import load_dotenv

    load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"))
except ImportError:
    pass

DB_URL = os.environ.get("CITL_DATABASE_URL") or os.environ.get("DATABASE_URL") or ""
DB_HOST = os.environ.get("CITL_DB_HOST", "127.0.0.1")
DB_PORT = int(os.environ.get("CITL_DB_PORT", "5432"))
DB_USER = os.environ.get("CITL_DB_USER", "postgres")
DB_PASSWORD = os.environ.get("CITL_DB_PASSWORD", "")
DB_NAME = os.environ.get("CITL_DB_NAME", "cyrus_invoice")
DB_SSLMODE = os.environ.get("CITL_DB_SSLMODE", "").strip()


def connect(database: str | None = None):
    if DB_URL:
        conninfo = DB_URL
        if database:
            parts = urlsplit(DB_URL)
            conninfo = parts._replace(path="/" + database).geturl()
        return psycopg.connect(conninfo, connect_timeout=15, prepare_threshold=None)
    kw: dict = dict(
        host=DB_HOST,
        port=DB_PORT,
        user=DB_USER,
        password=DB_PASSWORD,
        dbname=database or DB_NAME,
        connect_timeout=15,
        prepare_threshold=None,
    )
    if DB_SSLMODE:
        kw["sslmode"] = DB_SSLMODE
    return psycopg.connect(**kw)


def describe_target() -> dict:
    if DB_URL:
        parts = urlsplit(DB_URL)
        return {
            "host": parts.hostname or "?",
            "port": parts.port or 5432,
            "user": parts.username or "?",
            "database": (parts.path or "/").lstrip("/") or "?",
            "ssl": "from URL" if "sslmode" in (parts.query or "") else "default",
        }
    return {
        "host": DB_HOST,
        "port": DB_PORT,
        "user": DB_USER,
        "database": DB_NAME,
        "ssl": DB_SSLMODE or "default",
    }


def main() -> int:
    target = describe_target()
    print(f"host      : {target['host']}:{target['port']}")
    print(f"user      : {target['user']}")
    print(f"database  : {target['database']}")
    print(f"tls       : {target['ssl']}")
    print("-" * 50)

    try:
        conn = connect()
    except psycopg.Error as e:
        print("FAILED to connect.")
        print(f"  {e}")
        print()
        print("Common causes:")
        print("  * timeout / refused -> wrong host or port, or the provider's")
        print("                         IP allow-list blocks this machine.")
        print("  * 28P01              -> wrong user or password.")
        print("  * 3D000              -> the database name does not exist.")
        print("  * SSL error          -> managed providers require TLS; add")
        print("                         ?sslmode=require to the URL.")
        return 1

    try:
        with conn.cursor() as cur:
            cur.execute("SELECT version()")
            print(f"connected  : {cur.fetchone()[0].split(',')[0]}")
            cur.execute("SELECT current_database(), current_user")
            dbname, user = cur.fetchone()
            print(f"session    : database {dbname!r} as {user!r}")
            cur.execute("SELECT datname FROM pg_database WHERE datistemplate = false ORDER BY datname")
            print("databases  : " + ", ".join(row[0] for row in cur.fetchall()))
            cur.execute(
                "SELECT table_name FROM information_schema.tables "
                "WHERE table_schema = 'public' ORDER BY table_name"
            )
            tables = [row[0] for row in cur.fetchall()]
            print(f"tables     : {len(tables)}" + (f" ({', '.join(tables)})" if tables else " (none - schema not created yet)"))
    finally:
        conn.close()

    print("-" * 50)
    print("OK: the application should be able to use this database.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
