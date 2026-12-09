
CYRUS INVOICE MANAGEMENT SYSTEM — INITIAL WINDOWS BUILD
========================================================

WHAT THIS BUILD DOES
- Runs on a designated Windows computer and is accessed by other office computers through a browser.
- Stores customers, products/services, issued invoices and audit logs in a central MySQL 8.0+ database.
- Creates the database and tables from cyrus_invoice_mysql.sql on first start.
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
2. Install MySQL 8.0 or newer (or MariaDB 10.6+). Keep the MySQL service running.
   Create the database once, either by importing the schema:
       mysql -u root -p < cyrus_invoice_mysql.sql
   or simply start the app — it creates the database, tables and default
   settings automatically from cyrus_invoice_mysql.sql.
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
      set CITL_DB_PORT=3306
      set CITL_DB_USER=root
      set CITL_DB_PASSWORD=your-mysql-password
      set CITL_DB_NAME=cyrus_invoice
7. Run:
      py app.py
   or double-click START_CYRUS_INVOICE.bat, which checks that MySQL is
   listening on port 3306 first and prints a clear message if it is not.
8. On the host computer open http://127.0.0.1:5000
   Other computers on the same office LAN use http://HOST-COMPUTER-IP:5000
9. Allow Python through Windows Defender Firewall on the private network only.

DATABASE SETTINGS
The app reads these environment variables (defaults shown):
  CITL_DB_HOST      127.0.0.1
  CITL_DB_PORT      3306
  CITL_DB_USER      root
  CITL_DB_PASSWORD  (empty)
  CITL_DB_NAME      cyrus_invoice
The MySQL root password set during installation is stored as the Windows user
variable CITL_DB_PASSWORD (view it with: set CITL_DB_PASSWORD). It is never
written into the repository or the launcher.
If the database does not exist, it is created with utf8mb4. The schema in
cyrus_invoice_mysql.sql is the single source of truth for tables and defaults.
On this Windows host the MySQL service is named MySQL84 and starts automatically;
use "net start MySQL84" if it is ever stopped.

MIGRATING EXISTING SQLITE DATA
The previous build stored data in cyrus_invoice.db. After MySQL is running and
the schema exists, copy that data once:
    py migrate_sqlite_to_mysql.py
Add --replace to empty the MySQL tables first (use this on a fresh database):
    py migrate_sqlite_to_mysql.py --replace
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
Use mysqldump to back up the database, then copy this entire application folder to a secure location:
    mysqldump -u root -p cyrus_invoice > cyrus_invoice_backup.sql
For production, schedule daily dumps and keep at least one off-computer copy.
Do not edit the database manually while the app is running.

MULTI-USER / PRODUCTION
This is an initial working build for a trusted office LAN. It currently has a shared admin login
and no per-employee account management screen. Before production rollout, add named employee
accounts/roles, password reset, invoice cancellation/credit-note workflow, stronger audit controls,
and a managed database/backup strategy. The database is MySQL 8.0+; grant the app its own user
rather than running as root, and restrict network access to the office LAN.
Do not use this initial build as a substitute for review of Sri Lankan IRD tax invoice compliance.
Have your accountant/tax adviser verify mandatory invoice fields and current VAT treatment.

KNOWN FIRST-BUILD LIMITATIONS
- The supplied template has 11 item rows; this version limits invoices to 11 lines.
- Customer/product edit screens and per-user account administration are not yet included.
- Existing invoice records are preserved in the Registry; open any invoice to view, edit, print or download it.
- Excel export uses openpyxl and preserves workbook formatting; PDF invoices are generated with ReportLab.
