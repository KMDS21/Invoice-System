"""Populate the Cyrus Invoice System with a realistic demonstration dataset.

The script uses the same CITL_* environment variables as the application, so it
can seed the local PostgreSQL server or the hosted database used by Render:

    # local (defaults)
    .venv\\Scripts\\python.exe seed_demo_data.py --replace

    # hosted - paste the URL instead of the individual values
    set CITL_DATABASE_URL=postgresql://user:password@host/dbname?sslmode=require
    .venv\\Scripts\\python.exe seed_demo_data.py --replace

Without --replace the script refuses to touch a database that already contains
customers, products, invoices or quotations, so it is safe to run by accident.

It creates customers, products, five invoices and five quotations (Draft, Sent,
Accepted, Expired, Converted), fills the company settings and writes matching
activity-log entries. Nothing here is real customer data.
"""

from __future__ import annotations

import os
import sys
from datetime import date, timedelta
from decimal import Decimal

import psycopg
from psycopg import sql

# Read .env so the script targets the same database as the application.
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

APP_DIR = os.path.dirname(os.path.abspath(__file__))
SQL_FILE = os.path.join(APP_DIR, "cyrus_invoice_postgres.sql")
VAT_RATE = Decimal("0.18")

# --------------------------------------------------------------------------
# Demo master data
# --------------------------------------------------------------------------
SETTINGS = {
    "company_tin": "102436385",
    "company_name": "Cyrus Information Technologies (Pvt) Ltd",
    "company_address": "No 30, Dharmarama Road,\nColombo - 06\nSri Lanka",
    "company_phone": "(+94) 11 227 8921",
    "footer": "No 30, Dharmarama Road, Colombo-6, Sri Lanka. 00600, Sri Lanka",
    "bank_text": ("Payment should be made by cheque or fund transfer. Cheque to be drawn in "
                  "favour of Cyrus Information Technologies (Pvt) Ltd.\n"
                  "Bank: Commercial Bank of Ceylon PLC, Colombo 06\n"
                  "Account: 8001234567   Branch: 003   Swift: CCEYLKLX"),
    "vat_rate": "18",
    "company_code": "CITL",
    "br_text": "BR - PV 106116",
    "invoice_template": "classic",
    "quotation_template": "modern",
}

CUSTOMERS = [
    ("104123456", "Ceylon Cold Stores PLC", "117 Sir Chittampalam A. Gardiner Mawatha, Colombo 02", "+94 11 230 5305"),
    ("105987321", "Access Engineering PLC", "18, De La Salle Street, Colombo 15", "+94 11 460 7777"),
    ("102774519", "Softlogic Retail (Pvt) Ltd", "14, Galle Road, Colombo 03", "+94 11 775 5000"),
    ("107221864", "Hayleys Advantis Ltd", "400, Deans Road, Colombo 10", "+94 11 262 7000"),
    ("109553042", "Lanka Transformers Ltd", "Kandana Industrial Estate, Kandana", "+94 11 224 5000"),
]

PRODUCTS = [
    ("CIT-LAP-14", "Laptop 14\" Intel Core i5 / 16GB RAM / 512GB SSD", "285000.00"),
    ("CIT-LAP-15", "Laptop 15\" Intel Core i7 / 16GB RAM / 1TB SSD", "412000.00"),
    ("CIT-MON-24", "24\" IPS business monitor, HDMI + DisplayPort", "62500.00"),
    ("CIT-KBM-01", "Wireless keyboard and mouse combo", "8900.00"),
    ("CIT-SW-24", "24-port gigabit managed network switch", "74500.00"),
    ("CIT-AP-W6", "Wi-Fi 6 ceiling access point", "38000.00"),
    ("CIT-NAS-8T", "8TB network attached storage, RAID ready", "210000.00"),
    ("CIT-SRV-SUP", "Annual server support and monitoring (12 months)", "150000.00"),
    ("CIT-CCTV-8", "8-channel IP CCTV kit with 4 cameras and NVR", "96000.00"),
    ("CIT-LIC-365", "Microsoft 365 Business Standard licence (annual)", "24500.00"),
]

# (customer index, days ago, [(product index, qty)], salesperson, payment mode, terms)
INVOICES = [
    (0, 62, [(0, 2), (2, 2), (3, 3)], "K. Silva", "Bank transfer", "30 days from invoice date"),
    (1, 45, [(4, 2), (5, 6), (6, 1)], "N. Fernando", "Cheque", "30 days from invoice date"),
    (2, 28, [(1, 3), (9, 3)], "K. Silva", "Bank transfer", "45 days from invoice date"),
    (3, 11, [(7, 1), (8, 1), (5, 2)], "T. Jayasinghe", "Bank transfer", "30 days from invoice date"),
    (4, 2, [(2, 4), (3, 4)], "N. Fernando", "Cash on delivery", "Due on receipt"),
]

# (customer index, days ago, products, status, salesperson, payment mode)
QUOTATIONS = [
    (0, 40, [(1, 2), (6, 1)], "Draft", "K. Silva", "Bank transfer"),
    (1, 25, [(0, 5), (2, 5)], "Sent", "N. Fernando", "Cheque"),
    (3, 9, [(7, 1), (9, 10)], "Accepted", "T. Jayasinghe", "Bank transfer"),
    (2, 4, [(8, 2)], "Expired", "K. Silva", "Bank transfer"),
    (4, 5, [(2, 4), (3, 4)], "Converted", "N. Fernando", "Cash on delivery"),
]

LOG_ROWS = [
    ("LOGIN", "Signed in", 3),
    ("INVOICE_CREATE", "Created invoice", 2),
    ("QUOTATION_CREATE", "Created quotation", 2),
    ("CUSTOMER_CREATE", "Added customer Ceylon Cold Stores PLC", 5),
    ("PRODUCT_CREATE", "Added product CIT-LAP-14", 5),
    ("INVOICE_EXPORT_PDF", "Exported invoice PDF", 1),
    ("QUOTATION_CONVERT", "Converted quotation to invoice", 1),
]


def connect(database: str | None = None, autocommit: bool = False) -> psycopg.Connection:
    if DB_URL:
        if database:
            from urllib.parse import urlsplit

            parts = urlsplit(DB_URL)
            conninfo = parts._replace(path="/" + database).geturl()
        else:
            conninfo = DB_URL
        return psycopg.connect(conninfo, autocommit=autocommit, connect_timeout=15,
                               prepare_threshold=None)
    kw: dict = dict(
        host=DB_HOST,
        port=DB_PORT,
        user=DB_USER,
        password=DB_PASSWORD,
        dbname=database or DB_NAME,
        autocommit=autocommit,
        connect_timeout=15,
        prepare_threshold=None,
    )
    if DB_SSLMODE:
        kw["sslmode"] = DB_SSLMODE
    return psycopg.connect(**kw)


def sql_statements(text: str):
    body = "\n".join(line for line in text.splitlines() if not line.strip().startswith("--"))
    for chunk in body.split(";"):
        stmt = chunk.strip()
        if stmt and not stmt.upper().startswith(("CREATE DATABASE", "USE ")):
            yield stmt


def ensure_schema() -> None:
    if not DB_URL:
        try:
            root = connect("postgres", autocommit=True)
            try:
                with root.cursor() as cur:
                    cur.execute(sql.SQL("CREATE DATABASE {}").format(sql.Identifier(DB_NAME)))
                print(f"created database {DB_NAME!r}")
            finally:
                root.close()
        except psycopg.errors.DuplicateDatabase:
            pass
        except psycopg.Error as exc:
            print(f"note: could not create the database ({exc}); using the existing one")

    with open(SQL_FILE, encoding="utf-8") as fh:
        statements = list(sql_statements(fh.read()))

    conn = connect()
    try:
        with conn.cursor() as cur:
            for stmt in statements:
                cur.execute(stmt)
        conn.commit()
    finally:
        conn.close()


def existing_rows(cur) -> dict[str, int]:
    counts = {}
    for table in ("customers", "products", "invoices", "quotations"):
        cur.execute(f"SELECT COUNT(*) FROM {table}")
        counts[table] = cur.fetchone()[0]
    return counts


def wipe(cur) -> None:
    cur.execute(
        "TRUNCATE TABLE invoice_items, quotation_items, invoices, quotations, "
        "logs, customers, products RESTART IDENTITY CASCADE"
    )


def money(value: Decimal) -> Decimal:
    return value.quantize(Decimal("0.01"))


def amount_words(n: float) -> str:
    ones = ["zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten",
            "eleven", "twelve", "thirteen", "fourteen", "fifteen", "sixteen", "seventeen",
            "eighteen", "nineteen"]
    tens = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"]

    def under1000(x):
        out = []
        if x >= 100:
            out += [ones[x // 100], "hundred"]
            x %= 100
        if x >= 20:
            out += [tens[x // 10]]
            x %= 10
        if x:
            out.append(ones[x])
        return " ".join(out)

    def whole(x):
        if x < 20:
            return ones[x]
        if x < 100:
            return under1000(x)
        for value, label in ((1000000000, "billion"), (1000000, "million"), (1000, "thousand")):
            if x >= value:
                return whole(x // value) + " " + label + (" " + whole(x % value) if x % value else "")
        return under1000(x)

    rupees = int(n)
    cents = round((n - rupees) * 100)
    text = whole(rupees).title() + " Rupees"
    if cents:
        text += " and " + whole(cents).title() + " Cents"
    return text + " Only"


def number_for(prefix_seq: int, when: date, quotation: bool) -> str:
    base = f"{when.strftime('%y%b').upper()}_CITL_"
    return base + (f"Q{prefix_seq:05d}" if quotation else f"{prefix_seq:05d}")


def seed(replace: bool) -> int:
    ensure_schema()

    conn = connect()
    try:
        with conn.cursor() as cur:
            counts = existing_rows(cur)
            if any(counts.values()) and not replace:
                print("Database already contains data:", counts)
                print("Re-run with --replace to clear customers, products, invoices and")
                print("quotations first (users and settings are kept).")
                return 1

            if replace:
                wipe(cur)
                print("cleared existing customers, products, invoices, quotations and logs")

            for key, value in SETTINGS.items():
                cur.execute(
                    "INSERT INTO settings(setting_key,setting_value) VALUES(%s,%s) "
                    "ON CONFLICT (setting_key) DO UPDATE SET setting_value=EXCLUDED.setting_value",
                    (key, value),
                )

            product_ids = []
            for code, description, price in PRODUCTS:
                cur.execute(
                    "INSERT INTO products(code,description,price) VALUES(%s,%s,%s) RETURNING id",
                    (code, description, Decimal(price)),
                )
                product_ids.append(cur.fetchone()[0])

            customer_ids = []
            for tin, name, address, phone in CUSTOMERS:
                cur.execute(
                    "INSERT INTO customers(tin,name,address,phone) VALUES(%s,%s,%s,%s) RETURNING id",
                    (tin, name, address, phone),
                )
                customer_ids.append(cur.fetchone()[0])

            today = date.today()
            invoice_ids = []
            for seq, (cust, days_ago, lines, salesperson, payment, terms) in enumerate(INVOICES, start=1):
                when = today - timedelta(days=days_ago)
                items = []
                subtotal = Decimal("0.00")
                for prod, qty in lines:
                    code, description, price = PRODUCTS[prod]
                    unit = Decimal(price)
                    extended = money(unit * qty)
                    subtotal += extended
                    items.append((code, description, unit, qty, extended))
                subtotal = money(subtotal)
                vat = money(subtotal * VAT_RATE)
                total = money(subtotal + vat)
                cur.execute(
                    """INSERT INTO invoices(invoice_no,invoice_date,supply_date,customer_id,salesperson,
                       quote_ref,customer_po,delivery_address,payment_mode,terms,subtotal,vat,total,
                       amount_words,status,created_by,created_at)
                       VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                    (number_for(seq, when, False), when, when, customer_ids[cust], salesperson,
                     None, None, CUSTOMERS[cust][2], payment, terms, subtotal, vat, total,
                     amount_words(float(total)), "Issued", "admin",
                     f"{when} 10:15:00"),
                )
                invoice_id = cur.fetchone()[0]
                invoice_ids.append(invoice_id)
                for code, description, unit, qty, extended in items:
                    cur.execute(
                        """INSERT INTO invoice_items(invoice_id,item_code,description,unit_price,qty,extended)
                           VALUES(%s,%s,%s,%s,%s,%s)""",
                        (invoice_id, code, description, unit, qty, extended),
                    )

            for seq, (cust, days_ago, lines, status, salesperson, payment) in enumerate(QUOTATIONS, start=1):
                when = today - timedelta(days=days_ago)
                items = []
                subtotal = Decimal("0.00")
                for prod, qty in lines:
                    code, description, price = PRODUCTS[prod]
                    unit = Decimal(price)
                    extended = money(unit * qty)
                    subtotal += extended
                    items.append((code, description, unit, qty, extended))
                subtotal = money(subtotal)
                vat = money(subtotal * VAT_RATE)
                total = money(subtotal + vat)
                converted = invoice_ids[-1] if status == "Converted" else None
                cur.execute(
                    """INSERT INTO quotations(quotation_no,quotation_date,valid_until,customer_id,
                       salesperson,customer_po,delivery_address,payment_mode,terms,subtotal,vat,total,
                       amount_words,status,converted_invoice_id,created_by,created_at)
                       VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                    (number_for(seq, when, True), when, when + timedelta(days=30), customer_ids[cust],
                     salesperson, None, CUSTOMERS[cust][2], payment, "30 days from quotation date",
                     subtotal, vat, total, amount_words(float(total)), status, converted, "admin",
                     f"{when} 09:40:00"),
                )
                quotation_id = cur.fetchone()[0]
                for code, description, unit, qty, extended in items:
                    cur.execute(
                        """INSERT INTO quotation_items(quotation_id,item_code,description,unit_price,qty,extended)
                           VALUES(%s,%s,%s,%s,%s,%s)""",
                        (quotation_id, code, description, unit, qty, extended),
                    )

            cur.execute(
                "INSERT INTO settings(setting_key,setting_value) VALUES('next_sequence',%s) "
                "ON CONFLICT (setting_key) DO UPDATE SET setting_value=EXCLUDED.setting_value",
                (str(len(INVOICES) + 1),),
            )
            cur.execute(
                "INSERT INTO settings(setting_key,setting_value) VALUES('next_quotation_sequence',%s) "
                "ON CONFLICT (setting_key) DO UPDATE SET setting_value=EXCLUDED.setting_value",
                (str(len(QUOTATIONS) + 1),),
            )

            for action, detail, days_ago in LOG_ROWS:
                when = today - timedelta(days=days_ago)
                cur.execute(
                    "INSERT INTO logs(username,action,detail,created_at) VALUES(%s,%s,%s,%s)",
                    ("admin", action, detail, f"{when} 10:15:00"),
                )

        conn.commit()
    finally:
        conn.close()

    print(f"seeded {DB_NAME}:")
    print(f"  {len(CUSTOMERS)} customers, {len(PRODUCTS)} products")
    print(f"  {len(INVOICES)} invoices, {len(QUOTATIONS)} quotations")
    print("  next invoice sequence:", len(INVOICES) + 1)
    print("  next quotation sequence:", len(QUOTATIONS) + 1)
    return 0


def main() -> int:
    replace = "--replace" in sys.argv[1:]
    unknown = [a for a in sys.argv[1:] if a != "--replace"]
    if unknown:
        print("unknown option(s):", " ".join(unknown))
        print("usage: python seed_demo_data.py [--replace]")
        return 2
    print(f"target: {DB_USER}@{DB_HOST}:{DB_PORT}/{DB_NAME}")
    return seed(replace)


if __name__ == "__main__":
    sys.exit(main())
