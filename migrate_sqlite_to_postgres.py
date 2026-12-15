"""Copy the old SQLite database (cyrus_invoice.db) into PostgreSQL.

Usage (after the schema has been created by the app or the .sql file):

    py migrate_sqlite_to_postgres.py
    py migrate_sqlite_to_postgres.py --replace

The script reads the same CITL_* environment variables as app.py
(CITL_DATABASE_URL or the individual CITL_DB_* values). Without --replace it
inserts rows and skips records whose primary key already exists. With --replace
it empties the PostgreSQL tables first.

The old build stored its data in cyrus_invoice.db next to this script. Rows are
copied with their original ids, so invoice numbers and links to customers stay
intact; the id sequences are advanced afterwards so new records do not collide.
"""

from __future__ import annotations

import argparse
import os
import sqlite3
import sys

import psycopg
from psycopg import sql

# Read .env so the migration targets the same database as the application.
try:
    from dotenv import load_dotenv

    load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"))
except ImportError:
    pass

APP_DIR = os.path.dirname(os.path.abspath(__file__))
SQLITE_FILE = os.path.join(APP_DIR, "cyrus_invoice.db")
SCHEMA_FILE = os.path.join(APP_DIR, "cyrus_invoice_postgres.sql")

DB_URL = os.environ.get("CITL_DATABASE_URL") or os.environ.get("DATABASE_URL") or ""
DB_HOST = os.environ.get("CITL_DB_HOST", "127.0.0.1")
DB_PORT = int(os.environ.get("CITL_DB_PORT", "5432"))
DB_USER = os.environ.get("CITL_DB_USER", "postgres")
DB_PASSWORD = os.environ.get("CITL_DB_PASSWORD", "")
DB_NAME = os.environ.get("CITL_DB_NAME", "cyrus_invoice")
DB_SSLMODE = os.environ.get("CITL_DB_SSLMODE", "").strip()

# table -> (sqlite columns, postgres columns)
TABLES = {
    "users": (("id", "username", "password", "role"),
              ("id", "username", "password", "role")),
    "customers": (("id", "tin", "name", "address", "phone"),
                  ("id", "tin", "name", "address", "phone")),
    "products": (("id", "code", "description", "price"),
                 ("id", "code", "description", "price")),
    "settings": (("key", "value"),
                 ("setting_key", "setting_value")),
    "invoices": (("id", "invoice_no", "invoice_date", "supply_date", "customer_id",
                  "salesperson", "quote_ref", "customer_po", "delivery_address",
                  "payment_mode", "terms", "subtotal", "vat", "total",
                  "amount_words", "status", "created_by", "created_at"),
                 ("id", "invoice_no", "invoice_date", "supply_date", "customer_id",
                  "salesperson", "quote_ref", "customer_po", "delivery_address",
                  "payment_mode", "terms", "subtotal", "vat", "total",
                  "amount_words", "status", "created_by", "created_at")),
    "invoice_items": (("id", "invoice_id", "item_code", "description",
                       "unit_price", "qty", "extended"),
                      ("id", "invoice_id", "item_code", "description",
                       "unit_price", "qty", "extended")),
    "logs": (("id", "username", "action", "detail", "created_at"),
             ("id", "username", "action", "detail", "created_at")),
}

DELETE_ORDER = ["invoice_items", "invoices", "logs", "products", "customers", "settings", "users"]


def postgres() -> psycopg.Connection:
    if DB_URL:
        return psycopg.connect(DB_URL, connect_timeout=15, prepare_threshold=None)
    kw: dict = dict(host=DB_HOST, port=DB_PORT, user=DB_USER, password=DB_PASSWORD,
                    dbname=DB_NAME, connect_timeout=15, prepare_threshold=None)
    if DB_SSLMODE:
        kw["sslmode"] = DB_SSLMODE
    return psycopg.connect(**kw)


def ensure_database() -> None:
    """Create the target database when a local server does not have it yet."""
    if DB_URL:
        return
    kw: dict = dict(host=DB_HOST, port=DB_PORT, user=DB_USER, password=DB_PASSWORD,
                    dbname="postgres", connect_timeout=15, autocommit=True)
    if DB_SSLMODE:
        kw["sslmode"] = DB_SSLMODE
    try:
        root = psycopg.connect(**kw)
    except psycopg.Error as exc:
        print(f"note: cannot reach the 'postgres' maintenance database ({exc})")
        return
    try:
        with root.cursor() as cur:
            cur.execute(sql.SQL("CREATE DATABASE {}").format(sql.Identifier(DB_NAME)))
        print(f"created database {DB_NAME!r}")
    except psycopg.errors.DuplicateDatabase:
        pass
    except psycopg.Error as exc:
        print(f"note: could not create the database ({exc})")
    finally:
        root.close()


def clean(value):
    """SQLite stores ISO timestamps; PostgreSQL accepts either form, but keep
    them readable in the same 'YYYY-MM-DD HH:MM:SS' shape as the app writes."""
    if isinstance(value, str) and len(value) >= 19 and value[10:11] == "T":
        return value[:10] + " " + value[11:]
    return value


def ensure_schema() -> None:
    """Create the tables when this is a brand-new database, like app.py does."""
    ensure_database()
    with open(SCHEMA_FILE, encoding="utf-8") as fh:
        body = "\n".join(line for line in fh.read().splitlines()
                         if not line.strip().startswith("--"))
    statements = [chunk.strip() for chunk in body.split(";") if chunk.strip()]
    conn = postgres()
    try:
        with conn.cursor() as cur:
            for statement in statements:
                cur.execute(statement)
        conn.commit()
    finally:
        conn.close()


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--replace", action="store_true",
                        help="delete existing PostgreSQL rows before copying")
    args = parser.parse_args()

    if not os.path.exists(SQLITE_FILE):
        print("SQLite database not found:", SQLITE_FILE)
        return 1

    src = sqlite3.connect(SQLITE_FILE)
    src.row_factory = sqlite3.Row
    ensure_schema()
    dst = postgres()
    cur = dst.cursor()

    try:
        if args.replace:
            cur.execute("TRUNCATE TABLE " + ", ".join(DELETE_ORDER) + " CASCADE")
            for table in DELETE_ORDER:
                print("cleared", table)

        for table, (src_cols, dst_cols) in TABLES.items():
            rows = src.execute("SELECT %s FROM %s" % (", ".join(src_cols), table)).fetchall()
            if not rows:
                print("0 rows  ", table)
                continue
            placeholders = ", ".join(["%s"] * len(dst_cols))
            columns = ", ".join('"%s"' % c for c in dst_cols)
            if table == "settings":
                # existing default rows must be replaced by the SQLite values
                statement = ("INSERT INTO settings (%s) VALUES (%s) "
                             "ON CONFLICT (setting_key) DO UPDATE SET setting_value=EXCLUDED.setting_value"
                             % (columns, placeholders))
            else:
                statement = ("INSERT INTO %s (%s) VALUES (%s) "
                             "ON CONFLICT (id) DO NOTHING" % (table, columns, placeholders))
            data = [tuple(clean(row[c]) for c in src_cols) for row in rows]
            cur.executemany(statement, data)
            print("%-4d rows  %s" % (len(rows), table))

        # Explicit ids do not advance the identity sequences; move them past the
        # highest copied id so the first new invoice/customer does not collide.
        # On an empty table the subquery is NULL, setval does nothing and the
        # sequence keeps its initial value of 1.
        for table in ("customers", "products", "invoices", "invoice_items", "logs", "users"):
            cur.execute(
                "SELECT setval(pg_get_serial_sequence(%s, 'id'), m, m IS NOT NULL) "
                "FROM (SELECT MAX(id) AS m FROM " + table + ") s",
                (table,),
            )

        dst.commit()
        print("\nMigration complete into %s on %s:%s" % (DB_NAME, DB_HOST, DB_PORT))
    except Exception:
        dst.rollback()
        raise
    finally:
        cur.close()
        dst.close()
        src.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
