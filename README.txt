
CYRUS INVOICE MANAGEMENT SYSTEM — INITIAL WINDOWS BUILD
========================================================

WHAT THIS BUILD DOES
- Runs on a designated Windows computer and is accessed by other office computers through a browser.
- Stores customers, products/services, issued invoices and audit logs in a central PostgreSQL 14+ database.
- Creates the database and tables from cyrus_invoice_postgres.sql on first start.
- Generates invoice numbers in YYMMM_CITL_##### format.
- Issues quotations in a separate YYMMM_CITL_Q##### series, with their own
  status workflow (Draft, Sent, Accepted, Rejected, Expired, Converted) and an
  optional one-click conversion to an invoice.
- Calculates line extensions, supply total, VAT (default 18%), total and amount in words.
- Exports the invoice using the supplied Excel workbook as the formatting template.
- Generates PDF invoices directly with ReportLab (no LibreOffice required) and
  Word/Excel exports with python-docx/openpyxl.
- Keeps the uploaded workbook's cell layout and styles as the basis of the output.

IMPORTANT TEMPLATE NOTES
The supplied workbook has one worksheet named "Table 1", with invoice content in rows 2–52.
It has 11 prepared item rows (24–34). This first build supports up to 11 invoice lines to preserve
the existing template's layout. The workbook itself did not contain an embedded logo image; the
provided logo is included separately and placed in the top-left margin in exported workbooks.
Please visually review and approve logo placement before production use.

INSTALLATION (WINDOWS HOST)
1. Install Python 3.11 or newer from https://www.python.org/downloads/windows/
   During setup, tick "Add Python to PATH".
2. Install PostgreSQL 14 or newer from https://www.postgresql.org/download/windows/
   Keep the PostgreSQL service running. Create the database once, either with
   pgAdmin or psql:
       psql -U postgres -c "CREATE DATABASE cyrus_invoice"
   or simply start the app — when it can reach the server's default "postgres"
   database it creates cyrus_invoice and then the tables and default settings
   from cyrus_invoice_postgres.sql.
3. Extract this ZIP to a folder such as C:\CyrusInvoice.
4. Open Command Prompt in that folder.
5. Run:
      py -m venv .venv
      .venv\Scripts\activate
      pip install -r requirements.txt
6. Set the admin password and database connection before first start:
      set CITL_ADMIN_PASSWORD=Use-A-Strong-Unique-Password
      set CITL_SECRET_KEY=Use-A-Long-Random-Secret
      set CITL_DB_HOST=127.0.0.1
      set CITL_DB_PORT=5432
      set CITL_DB_USER=postgres
      set CITL_DB_PASSWORD=your-postgres-password
      set CITL_DB_NAME=cyrus_invoice
7. Run:
      py app.py
   or double-click START_CYRUS_INVOICE.bat, which checks that PostgreSQL is
   listening on port 5432 first and prints a clear message if it is not.
8. On the host computer open http://127.0.0.1:5000
   Other computers on the same office LAN use http://HOST-COMPUTER-IP:5000
9. Allow Python through Windows Defender Firewall on the private network only.

DATABASE SETTINGS
The app reads these environment variables (defaults shown):
  CITL_DATABASE_URL (empty - wins over the values below when set)
  CITL_DB_HOST      127.0.0.1
  CITL_DB_PORT      5432
  CITL_DB_USER      postgres
  CITL_DB_PASSWORD  (empty)
  CITL_DB_NAME      cyrus_invoice
  CITL_DB_SSLMODE   (empty; use require or verify-full for a remote server)
CITL_DATABASE_URL takes a complete libpq/pg URL such as
  postgresql://user:password@host/dbname?sslmode=require
which is what Neon, Render Postgres and Supabase hand you.
The PostgreSQL password set during installation is stored as the Windows user
variable CITL_DB_PASSWORD (view it with: set CITL_DB_PASSWORD). It is never
written into the repository or the launcher.
The schema in cyrus_invoice_postgres.sql is the single source of truth for
tables and defaults. On this Windows host the PostgreSQL 18 service is named
postgresql-x64-18 and starts automatically; use
"net start postgresql-x64-18" if it is ever stopped.

MIGRATING EXISTING SQLITE DATA
The original build stored data in cyrus_invoice.db. After PostgreSQL is running
and the schema exists, copy that data once:
    py migrate_sqlite_to_postgres.py
Add --replace to empty the PostgreSQL tables first (use this on a fresh database):
    py migrate_sqlite_to_postgres.py --replace
The script copies users, customers, products, settings, invoices, invoice items
and logs, keeping their IDs and the next invoice sequence.

FIRST LOGIN
Username: admin
Password: ChangeMe123!
If environment variable CITL_ADMIN_PASSWORD was set before the first run, use that password instead.
Change the default password before allowing office access. Do not expose port 5000 to the public internet.

FIRST-TIME SETUP
- Open Settings.
- Set "Next Sequence" to the next invoice number to issue (numeric only, e.g. 00852).
  The requested starting number is intentionally not assumed because the user said they will specify it.
- Set "Next quotation sequence" if you want quotations to start at a number other
  than 1; quotations use their own series and never affect invoice numbering.
- Confirm company details, footer, bank instructions, VAT percentage and company code.
- Add customers and products before creating invoices.

USER INTERFACE
- Left sidebar navigation (Dashboard, New invoice, New quotation, Registry, Quotations,
  Customers, Products & services, Activity log, Settings). The top bar holds the current
  page title, the snow toggle, the dark-mode toggle and the user menu.
- Registry lists every invoice newest first. Expand a row (chevron) to see the
  products sold on it, and the search box matches both invoice numbers and
  product descriptions. Products themselves are managed on the separate
  Products & services page. Each row also has a Delete action with a
  confirmation prompt; deleting an invoice does not rewind the number sequence,
  so a deleted invoice number is not reused.
- Quotations lists every quotation newest first, with search, expandable product
  rows, a status badge and an inline status selector. Each quotation has its own
  PDF, print view, a Delete action and a "Convert to invoice" action that copies
  its customer, lines, terms and totals into a new invoice using the next invoice
  number.
- Products & services keeps the catalogue used to prefill invoice lines. Each
  row has a Delete action with a confirmation prompt; invoices and quotations
  already saved keep their own copy of the item code, description and price, so
  deleting a catalogue entry never changes them.
- The Customers page lets you delete an unused customer. Customers that are
  already referenced by an invoice or quotation are marked "In use" and cannot
  be deleted, so historical documents keep their buyer details.
- Light and dark themes: the moon/sun button in the top bar remembers the
  choice in the browser. On a first visit the theme follows the operating
  system setting.
- A December snow effect runs automatically in December and can be switched on
  or off at any time with the snowflake icon. Add ?snow=on to any URL to force
  it on for testing, or ?snow=off to force it off.
- The interface is a shadcn/ui-style design system written as plain CSS, so
  there is no Node.js build step and no internet access is required on the
  office host. Templates live in templates/ and assets in static/; app.py holds
  only the application logic and routes.
- Settings → Document templates lets you pick a layout for invoices and a
  separate one for quotations: Classic (light-blue tables) or Modern (solid navy
  headers and an accent rule). The live preview can be switched between Invoice
  and Quotation and always reflects the selected template. Word and Excel
  exports keep the classic layout.
- The invoice detail page has a print stylesheet: the sidebar, top bar, snow and
  screen-only actions are removed when printing.

BACKUP
Use pg_dump to back up the database, then copy this entire application folder to a secure location:
    pg_dump -U postgres -d cyrus_invoice -f cyrus_invoice_backup.sql
For production, schedule daily dumps and keep at least one off-computer copy.
Do not edit the database manually while the app is running.

MULTI-USER / PRODUCTION
This is an initial working build for a trusted office LAN. It currently has a shared admin login
and no per-employee account management screen. Before production rollout, add named employee
accounts/roles, password reset, invoice cancellation/credit-note workflow, stronger audit controls,
and a managed database/backup strategy. The database is PostgreSQL 14+; grant the app its own user
rather than running as postgres, and restrict network access to the office LAN.
Do not use this initial build as a substitute for review of Sri Lankan IRD tax invoice compliance.
Have your accountant/tax adviser verify mandatory invoice fields and current VAT treatment.

KNOWN FIRST-BUILD LIMITATIONS
- The supplied template has 11 item rows; this version limits invoices to 11 lines.
- Customer/product edit screens and per-user account administration are not yet included.
- Existing invoice records are preserved in the Registry; open any invoice to view, edit, print or download it.
- Excel export uses openpyxl and preserves workbook formatting; PDF invoices are generated with ReportLab.

DEPLOYING THE `demo` BRANCH TO RENDER (demo branch only)
--------------------------------------------------------
The demo branch adds render.yaml, a Procfile, gunicorn in requirements.txt and a
PORT-aware server entry point. Everything is PostgreSQL-based.

1. Create a PostgreSQL database and copy its connection URL. As of December 2026
   the practical free choices are:
     - Neon free plan - permanent free tier, serverless, TLS required. Best
       choice. The dashboard gives a URL like
       postgresql://user:password@ep-xxx.aws.neon.tech/neondb?sslmode=require
     - Render Postgres free - created next to the web service, but the free
       database expires 30 days after creation.
   Supabase and Aiven PostgreSQL also work. The database may be called anything;
   the app creates its tables inside it.
2. Push the branch:  git push -u origin demo
3. Create the Render service: New + > Web Service (or Blueprint if you want
   render.yaml to configure it), repository, branch `demo`,
   Build Command  pip install --upgrade pip && pip install -r requirements.txt
   Start Command  gunicorn app:app --bind 0.0.0.0:$PORT --workers 1 --threads 8 --timeout 120
   Health Check Path  /login
4. Add the environment variables:
       CITL_DATABASE_URL     the full postgresql:// URL from step 1
       CITL_ADMIN_PASSWORD   the password for the admin login
       CITL_SECRET_KEY       a long random string (render.yaml can generate it)
       CITL_SECURE_COOKIES   1
   No individual CITL_DB_* values are needed when the URL is set.
5. Deploy. On first boot the app runs cyrus_invoice_postgres.sql (CREATE TABLE
   IF NOT EXISTS) and creates the admin user from CITL_ADMIN_PASSWORD.
   Managed providers create the database themselves, so the app does not need
   permission to run CREATE DATABASE.
6. Open the service URL and sign in. Change the admin password via
   CITL_ADMIN_PASSWORD before sharing the demo.
   To confirm the URL from this PC before deploying, run: python check_db.py

Notes: the free Render instance sleeps after inactivity and takes ~30s to wake.
The demo has a single shared admin login, so do not put real customer data in it.

DEMONSTRATION DATA (demo branch only)
-------------------------------------
The demo branch includes seed_demo_data.py, which fills an empty database with a
realistic demo dataset:
5 customers, 10 products, 5 invoices and 5 quotations (Draft, Sent, Accepted,
Expired and Converted), plus activity-log entries, company settings and the next
invoice/quotation sequence.

Local database (replaces the throw-away test rows):
    .venv\Scripts\python.exe seed_demo_data.py --replace

Hosted database used by Render, run from this PC with the same variables:
    set CITL_DATABASE_URL=postgresql://user:password@host/dbname?sslmode=require
    .venv\Scripts\python.exe seed_demo_data.py --replace

or, with individual values:
    set CITL_DB_HOST=...        set CITL_DB_PORT=5432
    set CITL_DB_USER=...        set CITL_DB_PASSWORD=...
    set CITL_DB_NAME=...        set CITL_DB_SSLMODE=require
    .venv\Scripts\python.exe seed_demo_data.py --replace

Without --replace the script refuses to touch a database that already contains
customers, products, invoices or quotations, so it cannot wipe real data by
accident.

Preview the demo on its own database and port without touching the live data:
    set CITL_DB_NAME=cyrus_demo
    .venv\Scripts\python.exe seed_demo_data.py --replace
    set PORT=5001
    .venv\Scripts\python.exe app.py
Then open http://127.0.0.1:5001 and sign in as admin.

TROUBLESHOOTING RENDER
----------------------
Symptom: the log shows `Running 'python app.py'` and a traceback at app.py line 65
with "connection to server at 127.0.0.1 ... failed".
  Cause: the service is building the `main` branch, so it has no render.yaml and
  uses Render's default start command. The database variables are also unset.
  Fix:   service Settings -> Branch = demo
         Start Command = gunicorn app:app --bind 0.0.0.0:$PORT --workers 1 --threads 8 --timeout 120
         Health Check Path = /login
         add CITL_DATABASE_URL (and CITL_ADMIN_PASSWORD).
Symptom: "connection ... failed: timeout expired" or
"FATAL: no pg_hba.conf entry for host ... no encryption".
  Cause: wrong host/port, the provider's IP allow-list, or missing TLS.
  Fix:   allow connections from 0.0.0.0/0 (demo only) in the provider console and
         keep ?sslmode=require in CITL_DATABASE_URL (Neon always ends with it).
Symptom: "password authentication failed for user ..." or
"database ... does not exist".
  Cause: the URL or the CITL_DB_* values are wrong, or the database was deleted.
  Fix:   copy the URL again from the provider dashboard (passwords change on
         rotate) and redeploy.
Symptom: site loads but shows "Database unavailable".
  Cause: credentials or database name are wrong, or the schema was never created.
  Fix:   check CITL_DATABASE_URL matches the provider's current URL, then redeploy.
         For the exact reason set CITL_DB_DEBUG=1 in Render and reload the page
         (the diagnostic line also appears in the Render log as "database error:").
         To test the same settings from a PC first, run:  python check_db.py


