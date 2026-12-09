"""Copy the old SQLite database (cyrus_invoice.db) into MySQL.

Usage (after the schema has been created by the app or the .sql file):

    py migrate_sqlite_to_mysql.py
    py migrate_sqlite_to_mysql.py --replace

The script reads the same CITL_DB_* environment variables as app.py.
Without --replace it inserts rows and skips records whose primary key
already exists. With --replace it empties the MySQL tables first.
"""

import argparse
import os
import sqlite3
import sys

import pymysql
from pymysql.cursors import DictCursor

APP_DIR = os.path.dirname(os.path.abspath(__file__))
SQLITE_FILE = os.path.join(APP_DIR, "cyrus_invoice.db")

DB_HOST = os.environ.get("CITL_DB_HOST", "127.0.0.1")
DB_PORT = int(os.environ.get("CITL_DB_PORT", "3306"))
DB_USER = os.environ.get("CITL_DB_USER", "root")
DB_PASSWORD = os.environ.get("CITL_DB_PASSWORD", "")
DB_NAME = os.environ.get("CITL_DB_NAME", "cyrus_invoice")

# table -> (sqlite columns, mysql columns)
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


def mysql():
    return pymysql.connect(host=DB_HOST, port=DB_PORT, user=DB_USER,
                           password=DB_PASSWORD, database=DB_NAME,
                           charset="utf8mb4", cursorclass=DictCursor)


def clean(value):
    """SQLite stores ISO timestamps; MySQL wants a space instead of 'T'."""
    if isinstance(value, str) and len(value) >= 19 and value[10:11] == "T":
        return value[:10] + " " + value[11:]
    return value


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--replace", action="store_true",
                        help="delete existing MySQL rows before copying")
    args = parser.parse_args()

    if not os.path.exists(SQLITE_FILE):
        print("SQLite database not found:", SQLITE_FILE)
        return 1

    src = sqlite3.connect(SQLITE_FILE)
    src.row_factory = sqlite3.Row
    dst = mysql()
    cur = dst.cursor()

    try:
        if args.replace:
            cur.execute("SET FOREIGN_KEY_CHECKS=0")
            for table in DELETE_ORDER:
                cur.execute("DELETE FROM `%s`" % table)
                print("cleared", table)
            cur.execute("SET FOREIGN_KEY_CHECKS=1")

        for table, (src_cols, dst_cols) in TABLES.items():
            rows = src.execute("SELECT %s FROM %s" % (", ".join(src_cols), table)).fetchall()
            if not rows:
                print("0 rows  ", table)
                continue
            placeholders = ", ".join(["%s"] * len(dst_cols))
            columns = ", ".join("`%s`" % c for c in dst_cols)
            if table == "settings":
                # existing default rows must be replaced by the SQLite values
                sql = ("INSERT INTO `settings` (%s) VALUES (%s) "
                       "ON DUPLICATE KEY UPDATE setting_value=VALUES(setting_value)"
                       % (columns, placeholders))
            else:
                sql = "INSERT IGNORE INTO `%s` (%s) VALUES (%s)" % (table, columns, placeholders)
            data = [tuple(clean(row[c]) for c in src_cols) for row in rows]
            cur.executemany(sql, data)
            print("%-4d rows  %s" % (len(rows), table))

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
