
import os, io, zipfile, time
from PIL import Image as PILImage
from datetime import date, datetime, timedelta
from functools import wraps
import psycopg
from psycopg import sql
from psycopg.rows import dict_row
from flask import Flask, request, redirect, url_for, session, flash, send_file, render_template
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage

APP_DIR=os.path.dirname(os.path.abspath(__file__))
# Load settings from .env (next to this file) for local runs. Real environment
# variables always win, so Render's values are never overwritten by the file.
try:
    from dotenv import load_dotenv
    load_dotenv(os.path.join(APP_DIR,".env"))
except ImportError:
    pass
# A single connection URL wins when it is set (Render and Neon both provide one).
DB_URL=os.environ.get("CITL_DATABASE_URL") or os.environ.get("DATABASE_URL") or ""
DB_HOST=os.environ.get("CITL_DB_HOST","127.0.0.1")
DB_PORT=int(os.environ.get("CITL_DB_PORT","5432"))
DB_USER=os.environ.get("CITL_DB_USER","postgres")
DB_PASSWORD=os.environ.get("CITL_DB_PASSWORD","")
DB_NAME=os.environ.get("CITL_DB_NAME","cyrus_invoice")
# Managed PostgreSQL providers require TLS. Leave blank for local connections;
# set CITL_DB_SSLMODE=require for a remote server without a full URL.
DB_SSLMODE=os.environ.get("CITL_DB_SSLMODE","").strip()
PORT=int(os.environ.get("PORT","5000"))
SQL_FILE=os.path.join(APP_DIR,"cyrus_invoice_postgres.sql")
TEMPLATE=os.path.join(APP_DIR,"invoice_template.xlsx")
LOGO=os.path.join(APP_DIR,"cyrus_logo.png")
app=Flask(__name__)
app.secret_key=os.environ.get("CITL_SECRET_KEY","CHANGE-THIS-SECRET-KEY-BEFORE-USE")
# On a public host such as Render the app is served over HTTPS, so the session
# cookie can be marked secure. Leave disabled for plain-HTTP office LAN use.
app.config["SESSION_COOKIE_SECURE"]=os.environ.get("CITL_SECURE_COOKIES","0")=="1"
app.config["SESSION_COOKIE_HTTPONLY"]=True
app.config["SESSION_COOKIE_SAMESITE"]="Lax"

def _connect(**extra):
    """Open a PostgreSQL connection, using a URL when one is configured.

    Server-side prepared statements are disabled: managed providers such as Neon
    put a PgBouncer-style pooler in front of the database, and prepared statements
    are not safe across pooled connections.
    """
    if DB_URL:
        return psycopg.connect(DB_URL,row_factory=dict_row,connect_timeout=15,
                               prepare_threshold=None,**extra)
    kw=dict(host=DB_HOST,port=DB_PORT,user=DB_USER,password=DB_PASSWORD,dbname=DB_NAME,
            row_factory=dict_row,connect_timeout=15,prepare_threshold=None)
    if DB_SSLMODE:
        kw["sslmode"]=DB_SSLMODE
    kw.update(extra)
    return psycopg.connect(**kw)

class DBConnection:
    """Small adapter so routes can keep using conn.execute(...).fetchone()."""
    def __init__(self):
        self.conn=_connect()
        self.cur=self.conn.cursor()
    def execute(self,sql,params=None):
        self.cur.execute(sql,params)
        return self.cur
    def commit(self): self.conn.commit()
    def rollback(self): self.conn.rollback()
    def close(self):
        try: self.cur.close()
        finally: self.conn.close()

def db():
    return DBConnection()

def _sql_statements(text):
    """Split the schema file into single statements, dropping -- comments."""
    body="\n".join(line for line in text.splitlines() if not line.strip().startswith("--"))
    for chunk in body.split(";"):
        stmt=chunk.strip()
        if stmt:
            yield stmt

def _create_database():
    """Create the database on a local server when it does not exist yet."""
    if DB_URL:
        return  # managed providers create the database for you
    kw=dict(host=DB_HOST,port=DB_PORT,user=DB_USER,password=DB_PASSWORD,dbname="postgres",
            connect_timeout=15,autocommit=True)
    if DB_SSLMODE:
        kw["sslmode"]=DB_SSLMODE
    try:
        root=psycopg.connect(**kw)
    except psycopg.Error as e:
        print("init_db: cannot reach the 'postgres' maintenance database (%s)" % e,flush=True)
        return
    try:
        with root.cursor() as cur:
            cur.execute(sql.SQL("CREATE DATABASE {}").format(sql.Identifier(DB_NAME)))
        print("init_db: created database %r" % DB_NAME,flush=True)
    except psycopg.errors.DuplicateDatabase:
        pass
    except psycopg.Error as e:
        print("init_db: could not create database %r (%s)" % (DB_NAME,e),flush=True)
    finally:
        root.close()

def init_db():
    if not os.path.exists(SQL_FILE):
        raise RuntimeError("Schema file not found: %s" % SQL_FILE)
    with open(SQL_FILE,encoding="utf-8") as fh:
        statements=[s for s in _sql_statements(fh.read())
                    if not s.lstrip().upper().startswith(("CREATE DATABASE","USE "))]

    # On a local server the database may not exist yet. psycopg does not expose
    # a SQLSTATE for connection failures, so attempt the create first and let
    # the connection below report any real problem (wrong password, no server).
    _create_database()

    c=None
    for attempt in range(1,6):
        try:
            c=db()
            break
        except psycopg.OperationalError as e:
            if attempt==5 or "does not exist" in str(e) or "authentication failed" in str(e): raise
            print("init_db: database not ready (attempt %d/5): %s" % (attempt,e),flush=True)
            time.sleep(3)
    try:
        for stmt in statements:
            c.execute(stmt)
        if not c.execute("SELECT id FROM users LIMIT 1").fetchone():
            c.execute("INSERT INTO users(username,password,role) VALUES(%s,%s,%s)",
                      ("admin",generate_password_hash(os.environ.get("CITL_ADMIN_PASSWORD","ChangeMe123!")),"admin"))
        c.commit()
    finally:
        c.close()

def setting(k):
    c=db()
    try:
        r=c.execute("SELECT setting_value AS v FROM settings WHERE setting_key=%s",(k,)).fetchone()
    finally:
        c.close()
    return r["v"] if r and r["v"] is not None else ""

def log(action,detail):
    c=db(); c.execute("INSERT INTO logs(username,action,detail,created_at) VALUES(%s,%s,%s,%s)",
        (session.get("username","system"),action,detail,datetime.now().strftime("%Y-%m-%d %H:%M:%S"))); c.commit(); c.close()

def login_required(f):
    @wraps(f)
    def inner(*a,**kw):
        if not session.get("username"): return redirect(url_for("login"))
        return f(*a,**kw)
    return inner

def amount_words(n):
    ones=["zero","one","two","three","four","five","six","seven","eight","nine","ten","eleven","twelve","thirteen","fourteen","fifteen","sixteen","seventeen","eighteen","nineteen"]
    tens=["","","twenty","thirty","forty","fifty","sixty","seventy","eighty","ninety"]
    def under1000(x):
        out=[]
        if x>=100: out += [ones[x//100],"hundred"]; x%=100
        if x>=20: out += [tens[x//10]]; x%=10
        if x: out += [ones[x]]
        return " ".join(out)
    def whole(x):
        if x<20:return ones[x]
        if x<100:return under1000(x)
        for value,label in [(1000000000,"billion"),(1000000,"million"),(1000,"thousand")]:
            if x>=value:return whole(x//value)+" "+label+(" "+whole(x%value) if x%value else "")
        return under1000(x)
    rupees=int(n); cents=round((n-rupees)*100)
    s=whole(rupees).title()+" Rupees"
    if cents: s+=" and "+whole(cents).title()+" Cents"
    return s+" Only"

def make_invoice_no(inv_date,seq):
    d=datetime.strptime(inv_date,"%Y-%m-%d")
    return f"{d.strftime('%y%b').upper()}_{setting('company_code')}_{seq:05d}"

def make_quotation_no(q_date,seq):
    d=datetime.strptime(q_date,"%Y-%m-%d")
    return f"{d.strftime('%y%b').upper()}_{setting('company_code')}_Q{seq:05d}"

def _fmt_date(val):
    if not val: return ""
    if isinstance(val,(datetime,date)): return val.strftime("%d/%m/%Y")
    try: return datetime.strptime(str(val),"%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError: return str(val)

def _as_date(val):
    if isinstance(val,(datetime,date)): return val
    return datetime.strptime(str(val),"%Y-%m-%d")

def _fmt_num(val):
    return f"{float(val or 0):,.2f}"

def get_invoice_export_data(iid):
    c=db()
    inv=c.execute("""SELECT i.*,cu.tin,cu.name,cu.address,cu.phone FROM invoices i
        LEFT JOIN customers cu ON cu.id=i.customer_id WHERE i.id=%s""",(iid,)).fetchone()
    items=c.execute("SELECT * FROM invoice_items WHERE invoice_id=%s ORDER BY id",(iid,)).fetchall()
    c.close()
    if not inv: return None
    return {
        "inv": inv,
        "items": items,
        "inv_date": _fmt_date(inv["invoice_date"]),
        "supply_date": _fmt_date(inv["supply_date"]),
        "company_name": setting("company_name") or "Cyrus Information Technologies (Pvt) Ltd",
        "company_tin": setting("company_tin"),
        "company_address": setting("company_address").replace("\\n","\n"),
        "company_phone": setting("company_phone"),
        "br_text": setting("br_text"),
        "vat_rate": setting("vat_rate") or "18",
        "bank_text": setting("bank_text").replace("\\n","\n"),
        "footer": setting("footer"),
    }

def get_quotation_export_data(qid):
    c=db()
    q=c.execute("""SELECT q.*,cu.tin,cu.name,cu.address,cu.phone FROM quotations q
        LEFT JOIN customers cu ON cu.id=q.customer_id WHERE q.id=%s""",(qid,)).fetchone()
    items=c.execute("SELECT * FROM quotation_items WHERE quotation_id=%s ORDER BY id",(qid,)).fetchall()
    c.close()
    if not q: return None
    # Reuse the invoice PDF builder: it only needs an "invoice_no" and "quote_ref".
    q["invoice_no"]=q["quotation_no"]
    q["quote_ref"]=None
    return {
        "q": q,
        "items": items,
        "inv_date": _fmt_date(q["quotation_date"]),
        "supply_date": _fmt_date(q["valid_until"]),
        "company_name": setting("company_name") or "Cyrus Information Technologies (Pvt) Ltd",
        "company_tin": setting("company_tin"),
        "company_address": setting("company_address").replace("\\n","\n"),
        "company_phone": setting("company_phone"),
        "br_text": setting("br_text"),
        "vat_rate": setting("vat_rate") or "18",
        "bank_text": setting("bank_text").replace("\\n","\n"),
        "footer": setting("footer"),
    }

QUOTATION_STATUSES=["Draft","Sent","Accepted","Rejected","Converted"]

def _quotation_display_status(q):
    status=q.get("status") or "Draft"
    if status in ("Draft","Sent") and q.get("valid_until"):
        try:
            val=_as_date(q["valid_until"])
            if isinstance(val,datetime): val=val.date()
            if val < date.today(): return "Expired"
        except Exception:
            pass
    return status

def _template_partner_logos():
    if not os.path.exists(TEMPLATE): return None
    try:
        with zipfile.ZipFile(TEMPLATE) as zf:
            if "xl/media/image2.JPG" in zf.namelist():
                return io.BytesIO(zf.read("xl/media/image2.JPG"))
    except Exception:
        return None
    return None

PDF_TEMPLATES = {
    "classic": {
        "label": "Classic",
        "accent": "#174c9c", "dark": "#172d62", "soft": "#edf3ff",
        "band": "#dbeafe", "info": "#e8f0fe", "border": "#c7d2e4",
        "grid": "#e1e7f0", "total_bg": "#edf3ff",
    },
    "modern": {
        "label": "Modern",
        "accent": "#172d62", "dark": "#0f172a", "soft": "#eef2f7",
        "band": "#172d62", "info": "#eef2f7", "border": "#94a3b8",
        "grid": "#e2e8f0", "total_bg": "#e2e8f0",
    },
}

def pdf_template_choices():
    return [(k, v["label"]) for k, v in PDF_TEMPLATES.items()]

def _pdf_palette(name):
    return PDF_TEMPLATES.get(name) or PDF_TEMPLATES["classic"]

def build_invoice_pdf(data, inv, items, *, doc_title="TAX INVOICE", date1_label="Date of Invoice:",
                      number_label="Tax Invoice No.:", date2_label="Date of Supply:", party_to_label="Bill To",
                      party_ref_label="Quote Ref:", total_label="Total Amount Including VAT (LKR)",
                      theme="classic"):
    pal=_pdf_palette(theme)
    modern=theme=="modern"
    accent=colors.HexColor(pal["accent"]); dark=colors.HexColor(pal["dark"])
    soft=colors.HexColor(pal["soft"]); band=colors.HexColor(pal["band"])
    info=colors.HexColor(pal["info"]); border=colors.HexColor(pal["border"])
    grid=colors.HexColor(pal["grid"]); total_bg=colors.HexColor(pal["total_bg"])
    white=colors.white

    out=io.BytesIO()
    styles=getSampleStyleSheet()
    normal=ParagraphStyle("InvNormal",parent=styles["Normal"],fontName="Helvetica",fontSize=9,leading=12)
    small=ParagraphStyle("InvSmall",parent=styles["Normal"],fontName="Helvetica",fontSize=8,leading=10.5,textColor=colors.HexColor("#444444"))
    bold=ParagraphStyle("InvBold",parent=normal,fontName="Helvetica-Bold")
    title_style=ParagraphStyle("InvTitle",parent=styles["Normal"],fontName="Helvetica-Bold",fontSize=15,leading=18,textColor=dark)
    right_style=ParagraphStyle("InvRight",parent=normal,alignment=2)
    right_bold=ParagraphStyle("InvRightBold",parent=bold,alignment=2)
    head_label=ParagraphStyle("InvHeadLabel",parent=bold,textColor=white)
    doc_style=ParagraphStyle("InvDocTitle",parent=bold,fontSize=11,textColor=white,alignment=1)

    addr_tbl=None; addr_h=0
    if data["footer"]:
        addr_style=ParagraphStyle("InvAddr",parent=small,alignment=1,fontSize=8,leading=10.5,
                                  textColor=colors.HexColor("#17233b"))
        addr_tbl=Table([[Paragraph(data["footer"],addr_style)]],colWidths=[182*mm])
        addr_style_cmds=[
            ("BACKGROUND",(0,0),(-1,-1),info),
            ("BOX",(0,0),(-1,-1),0.6,border),
            ("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4),
            ("LEFTPADDING",(0,0),(-1,-1),6),("RIGHTPADDING",(0,0),(-1,-1),6),
        ]
        if modern:
            addr_style_cmds.append(("LINEBEFORE",(0,0),(0,-1),2.4,accent))
        addr_tbl.setStyle(TableStyle(addr_style_cmds))
        _,addr_h=addr_tbl.wrap(182*mm,40*mm)

    partner_stream=_template_partner_logos()
    banner_w=182*mm; banner_h=0; partner_reader=None
    if partner_stream:
        with PILImage.open(partner_stream) as pim:
            pw,ph=pim.size
        partner_stream.seek(0)
        banner_h=banner_w*(ph/pw) if pw else 19*mm
        partner_reader=ImageReader(partner_stream)

    bottom_edge=8*mm
    reserved_bottom=bottom_edge+banner_h+(addr_h+2*mm if addr_tbl else 0)+(2*mm if banner_h and addr_tbl else 0)+4*mm
    doc=SimpleDocTemplate(out,pagesize=A4,leftMargin=14*mm,rightMargin=14*mm,topMargin=12*mm,bottomMargin=max(12*mm,reserved_bottom))

    story=[]
    logo_cell=RLImage(LOGO,width=20*mm,height=20*mm) if os.path.exists(LOGO) else ""
    header_right=[
        Paragraph(data["company_name"],title_style),
        Paragraph(data["br_text"],small),
    ]
    if modern:
        hdr_tbl=Table([[logo_cell,header_right]],colWidths=[24*mm,158*mm])
        hdr_tbl.setStyle(TableStyle([
            ("VALIGN",(0,0),(-1,-1),"MIDDLE"),
            ("LEFTPADDING",(0,0),(-1,-1),0),("RIGHTPADDING",(0,0),(-1,-1),0),
            ("LINEBELOW",(0,0),(-1,-1),2.2,accent),
            ("BOTTOMPADDING",(0,0),(-1,-1),6),
        ]))
        story.append(hdr_tbl)
        doc_tag=Table([[Paragraph("<b>%s</b>" % doc_title,doc_style)]],colWidths=[62*mm],hAlign="RIGHT")
        doc_tag.setStyle(TableStyle([
            ("BACKGROUND",(0,0),(-1,-1),accent),
            ("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4),
            ("LEFTPADDING",(0,0),(-1,-1),4),("RIGHTPADDING",(0,0),(-1,-1),4),
        ]))
        story.extend([doc_tag,Spacer(1,4*mm)])
    else:
        header_right.extend([
            Spacer(1,2*mm),
            Paragraph("<b>%s</b>" % doc_title,ParagraphStyle("TaxTitle",parent=normal,fontName="Helvetica-Bold",fontSize=12,textColor=accent)),
        ])
        hdr_tbl=Table([[logo_cell,header_right]],colWidths=[24*mm,158*mm])
        hdr_tbl.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"TOP"),("LEFTPADDING",(0,0),(-1,-1),0),("RIGHTPADDING",(0,0),(-1,-1),0)]))
        story.extend([hdr_tbl,Spacer(1,4*mm)])

    m_label=head_label if modern else normal
    meta_tbl=Table([
        [Paragraph("<b>%s</b>" % date1_label,m_label),Paragraph(data["inv_date"],normal),
         Paragraph("<b>%s</b>" % number_label,m_label),Paragraph(inv["invoice_no"],bold)],
        [Paragraph("<b>%s</b>" % date2_label,m_label),Paragraph(data["supply_date"],normal),
         Paragraph("<b>Sales Person:</b>",m_label),Paragraph(inv["salesperson"] or "-",normal)],
    ],colWidths=[32*mm,59*mm,34*mm,57*mm])
    meta_tbl.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),0.6,border),
        ("INNERGRID",(0,0),(-1,-1),0.4,grid),
        ("BACKGROUND",(0,0),(0,-1),band if modern else soft),
        ("BACKGROUND",(2,0),(2,-1),band if modern else soft),
        ("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4),
    ]))
    story.extend([meta_tbl,Spacer(1,4*mm)])

    seller_lines="<br/>".join([x for x in [
        f"<b>TIN#:</b> {data['company_tin']}" if data["company_tin"] else "",
        f"<b>{data['company_name']}</b>",
        data["company_address"].replace("\n","<br/>"),
        data["company_phone"],
    ] if x])
    buyer_lines="<br/>".join([x for x in [
        f"<b>Purchaser's TIN:</b> {inv['tin'] or '-'}",
        f"<b>{inv['name'] or 'Walk-in / Not specified'}</b>",
        (inv["address"] or "").replace("\n","<br/>"),
        f"Tel: {inv['phone']}" if inv["phone"] else "",
        f"<b>Delivery Address:</b> {inv['delivery_address']}" if inv["delivery_address"] else "",
    ] if x])
    party_tbl=Table([
        [Paragraph("<b>From</b>",head_label if modern else bold),Paragraph("<b>%s</b>" % party_to_label,head_label if modern else bold)],
        [Paragraph(seller_lines,normal),Paragraph(buyer_lines,normal)],
        [Paragraph(f"<b>{party_ref_label}</b> {inv['quote_ref'] or '-'}",small),Paragraph(f"<b>Customer PO:</b> {inv['customer_po'] or '-'}",small)],
    ],colWidths=[91*mm,91*mm])
    party_tbl.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),0.6,border),
        ("INNERGRID",(0,0),(-1,-1),0.4,grid),
        ("BACKGROUND",(0,0),(-1,0),band if modern else soft),
        ("VALIGN",(0,0),(-1,-1),"TOP"),
        ("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4),
    ]))
    story.extend([party_tbl,Spacer(1,5*mm)])

    cell_head=head_label if modern else bold
    right_head=ParagraphStyle("InvRightHead",parent=head_label,alignment=2)
    rows=[[Paragraph("<b>#</b>",cell_head),Paragraph("<b>Item Code</b>",cell_head),Paragraph("<b>Description</b>",cell_head),
           Paragraph("<b>Unit Price</b>",right_head if modern else right_bold),
           Paragraph("<b>Qty</b>",right_head if modern else right_bold),
           Paragraph("<b>Extended Price</b>",right_head if modern else right_bold)]]
    for idx,it in enumerate(items,start=1):
        rows.append([
            Paragraph(str(idx),normal),
            Paragraph(it["item_code"] or "-",normal),
            Paragraph(it["description"] or "",normal),
            Paragraph(_fmt_num(it["unit_price"]),right_style),
            Paragraph(f"{float(it['qty'] or 0):g}",right_style),
            Paragraph(_fmt_num(it["extended"]),right_style),
        ])
    rows.append(["","","",Paragraph("<b>Total Value of Supply</b>",right_bold),"",Paragraph(_fmt_num(inv["subtotal"]),right_bold)])
    rows.append(["","","",Paragraph(f"<b>VAT ({data['vat_rate']}%)</b>",right_bold),"",Paragraph(_fmt_num(inv["vat"]),right_bold)])
    rows.append(["","","",Paragraph("<b>%s</b>" % total_label,right_bold),"",Paragraph(f"<b>{_fmt_num(inv['total'])}</b>",right_bold)])

    item_tbl=Table(rows,colWidths=[10*mm,24*mm,72*mm,26*mm,16*mm,34*mm],repeatRows=1)
    n_items=len(items)
    item_tbl.setStyle(TableStyle([
        ("BOX",(0,0),(-1,n_items),0.6,border),
        ("INNERGRID",(0,0),(-1,n_items),0.4,grid),
        ("BACKGROUND",(0,0),(-1,0),band),
        ("TEXTCOLOR",(0,0),(-1,0),white if modern else dark),
        ("SPAN",(3,n_items+1),(4,n_items+1)),
        ("SPAN",(3,n_items+2),(4,n_items+2)),
        ("SPAN",(3,n_items+3),(4,n_items+3)),
        ("BOX",(3,n_items+1),(-1,-1),0.6,border),
        ("INNERGRID",(3,n_items+1),(-1,-1),0.4,grid),
        ("BACKGROUND",(3,n_items+3),(-1,n_items+3),total_bg),
        ("VALIGN",(0,0),(-1,-1),"TOP"),
        ("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4),
    ]))
    story.extend([item_tbl,Spacer(1,5*mm)])

    story.append(Paragraph(f"<b>Total Amount in words:</b> {inv['amount_words'] or ''}",normal))
    story.append(Spacer(1,2*mm))
    story.append(Paragraph(f"<b>Mode of Payment:</b> {inv['payment_mode'] or '-'}",normal))
    if inv["terms"]:
        story.append(Paragraph(f"<b>Terms and Conditions:</b> Payment – {inv['terms']}",normal))
    if data["bank_text"]:
        story.append(Spacer(1,1.5*mm))
        story.append(Paragraph(data["bank_text"].replace("\n","<br/>"),small))
    story.append(Spacer(1,12*mm))

    sig_tbl=Table([
        ["____________________","____________________","____________________","____________________"],
        [Paragraph("Prepared By",small),Paragraph("Authorized Signature",small),Paragraph("Customer Signature",small),Paragraph("Date",small)],
    ],colWidths=[45.5*mm,45.5*mm,45.5*mm,45.5*mm])
    sig_tbl.setStyle(TableStyle([("ALIGN",(0,0),(-1,-1),"CENTER"),("TOPPADDING",(0,0),(-1,-1),2),("BOTTOMPADDING",(0,0),(-1,-1),2)]))
    story.extend([sig_tbl,Spacer(1,6*mm)])

    def _draw_bottom_footer(canvas,_doc):
        canvas.saveState()
        y=bottom_edge
        if partner_reader:
            canvas.drawImage(partner_reader,14*mm,y,width=banner_w,height=banner_h,preserveAspectRatio=True,mask="auto")
            y+=banner_h+2*mm
        if addr_tbl:
            addr_tbl.drawOn(canvas,14*mm,y)
        canvas.restoreState()

    doc.build(story,onFirstPage=_draw_bottom_footer,onLaterPages=_draw_bottom_footer)
    out.seek(0)
    return out

def export_pdf(iid):
    data=get_invoice_export_data(iid)
    if not data: return None, None
    return build_invoice_pdf(data, data["inv"], data["items"], theme=setting("invoice_template")), data["inv"]["invoice_no"]

def _set_cell_bg(cell,hex_color):
    shading=OxmlElement("w:shd")
    shading.set(qn("w:fill"),hex_color)
    cell._tc.get_or_add_tcPr().append(shading)

def export_docx(iid):
    data=get_invoice_export_data(iid)
    if not data: return None, None
    inv, items = data["inv"], data["items"]
    doc=Document()
    for sec in doc.sections:
        sec.page_width=Inches(8.27); sec.page_height=Inches(11.69)
        sec.top_margin=Inches(0.5); sec.bottom_margin=Inches(1.55)
        sec.footer_distance=Inches(0.15)
        sec.left_margin=Inches(0.55); sec.right_margin=Inches(0.55)
    doc.styles["Normal"].font.name="Arial"
    doc.styles["Normal"].font.size=Pt(9.5)

    hdr=doc.add_table(rows=1,cols=2)
    hdr.alignment=WD_TABLE_ALIGNMENT.CENTER
    c0,c1=hdr.rows[0].cells
    c0.width=Inches(1.0); c1.width=Inches(6.1)
    if os.path.exists(LOGO):
        c0.paragraphs[0].add_run().add_picture(LOGO,width=Inches(0.85))
    p=c1.paragraphs[0]
    r=p.add_run(data["company_name"]+"\n"); r.bold=True; r.font.size=Pt(14); r.font.color.rgb=RGBColor(0x17,0x2D,0x62)
    if data["br_text"]:
        r2=p.add_run(data["br_text"]+"\n"); r2.font.size=Pt(8.5); r2.font.color.rgb=RGBColor(0x55,0x55,0x55)
    r3=p.add_run("TAX INVOICE"); r3.bold=True; r3.font.size=Pt(11); r3.font.color.rgb=RGBColor(0x17,0x4C,0x9C)

    doc.add_paragraph().paragraph_format.space_after=Pt(4)
    meta=doc.add_table(rows=2,cols=4); meta.style="Table Grid"
    meta_vals=[
        ("Date of Invoice:",data["inv_date"],"Tax Invoice No.:",inv["invoice_no"]),
        ("Date of Supply:",data["supply_date"],"Sales Person:",inv["salesperson"] or "-"),
    ]
    for r_idx,row_vals in enumerate(meta_vals):
        for c_idx,val in enumerate(row_vals):
            cell=meta.rows[r_idx].cells[c_idx]
            p=cell.paragraphs[0]; run=p.add_run(val)
            if c_idx in (0,2):
                run.bold=True; _set_cell_bg(cell,"EDF3FF")
            elif r_idx==0 and c_idx==3:
                run.bold=True

    doc.add_paragraph().paragraph_format.space_after=Pt(4)
    party=doc.add_table(rows=3,cols=2); party.style="Table Grid"
    for col_i,title in enumerate(["From","Bill To"]):
        cell=party.rows[0].cells[col_i]; _set_cell_bg(cell,"EDF3FF")
        cell.paragraphs[0].add_run(title).bold=True
    seller_text="\n".join([x for x in [
        f"TIN#: {data['company_tin']}" if data["company_tin"] else "",
        data["company_name"],
        data["company_address"],
        data["company_phone"],
    ] if x])
    buyer_text="\n".join([x for x in [
        f"Purchaser's TIN: {inv['tin'] or '-'}",
        inv["name"] or "Walk-in / Not specified",
        inv["address"] or "",
        f"Tel: {inv['phone']}" if inv["phone"] else "",
        f"Delivery Address: {inv['delivery_address']}" if inv["delivery_address"] else "",
    ] if x])
    party.rows[1].cells[0].paragraphs[0].add_run(seller_text)
    party.rows[1].cells[1].paragraphs[0].add_run(buyer_text)
    party.rows[2].cells[0].paragraphs[0].add_run(f"Quote Ref: {inv['quote_ref'] or '-'}").font.size=Pt(8.5)
    party.rows[2].cells[1].paragraphs[0].add_run(f"Customer PO: {inv['customer_po'] or '-'}").font.size=Pt(8.5)

    doc.add_paragraph().paragraph_format.space_after=Pt(6)
    tbl=doc.add_table(rows=1,cols=6); tbl.style="Table Grid"
    headers=["#","Item Code","Description","Unit Price","Qty","Extended Price"]
    widths=[Inches(0.4),Inches(0.95),Inches(2.85),Inches(1.0),Inches(0.65),Inches(1.25)]
    for i,h in enumerate(headers):
        cell=tbl.rows[0].cells[i]; cell.width=widths[i]; _set_cell_bg(cell,"DBEAFE")
        p=cell.paragraphs[0]; run=p.add_run(h); run.bold=True; run.font.color.rgb=RGBColor(0x17,0x2D,0x62)
        if i>=3: p.alignment=WD_ALIGN_PARAGRAPH.RIGHT
    for idx,it in enumerate(items,start=1):
        row=tbl.add_row().cells
        vals=[str(idx),it["item_code"] or "-",it["description"] or "",_fmt_num(it["unit_price"]),f"{float(it['qty'] or 0):g}",_fmt_num(it["extended"])]
        for i,v in enumerate(vals):
            row[i].width=widths[i]; p=row[i].paragraphs[0]; p.add_run(v)
            if i>=3: p.alignment=WD_ALIGN_PARAGRAPH.RIGHT

    for label,val,highlight in [
        ("Total Value of Supply",_fmt_num(inv["subtotal"]),False),
        (f"VAT ({data['vat_rate']}%)",_fmt_num(inv["vat"]),False),
        ("Total Amount Including VAT (LKR)",_fmt_num(inv["total"]),True),
    ]:
        row=tbl.add_row().cells
        merged=row[0].merge(row[4])
        p=merged.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.RIGHT; r=p.add_run(label); r.bold=True
        p2=row[5].paragraphs[0]; p2.alignment=WD_ALIGN_PARAGRAPH.RIGHT; r2=p2.add_run(val); r2.bold=True
        if highlight:
            _set_cell_bg(merged,"EDF3FF"); _set_cell_bg(row[5],"EDF3FF")

    p_words=doc.add_paragraph()
    p_words.paragraph_format.space_before=Pt(8)
    p_words.add_run("Total Amount in words: ").bold=True
    p_words.add_run(inv["amount_words"] or "")

    p_mode=doc.add_paragraph()
    p_mode.add_run("Mode of Payment: ").bold=True
    p_mode.add_run(inv["payment_mode"] or "-")
    if inv["terms"]:
        p_terms=doc.add_paragraph()
        p_terms.add_run("Terms and Conditions: ").bold=True
        p_terms.add_run(f"Payment – {inv['terms']}")
    if data["bank_text"]:
        p_bank=doc.add_paragraph(data["bank_text"])
        for run in p_bank.runs: run.font.size=Pt(8.5); run.font.color.rgb=RGBColor(0x44,0x44,0x44)

    doc.add_paragraph().paragraph_format.space_after=Pt(14)
    sig=doc.add_table(rows=2,cols=4); sig.alignment=WD_TABLE_ALIGNMENT.CENTER
    for i,lbl in enumerate(["Prepared By","Authorized Signature","Customer Signature","Date"]):
        p_line=sig.rows[0].cells[i].paragraphs[0]; p_line.alignment=WD_ALIGN_PARAGRAPH.CENTER; p_line.add_run("__________________")
        p_lbl=sig.rows[1].cells[i].paragraphs[0]; p_lbl.alignment=WD_ALIGN_PARAGRAPH.CENTER
        r=p_lbl.add_run(lbl); r.font.size=Pt(8.5); r.font.color.rgb=RGBColor(0x44,0x44,0x44)

    sec=doc.sections[0]
    ftr=sec.footer
    empty_p=ftr.paragraphs[0] if ftr.paragraphs else None
    if data["footer"]:
        ftbl=ftr.add_table(rows=1,cols=1,width=Inches(7.17))
        ftbl.style="Table Grid"
        fcell=ftbl.rows[0].cells[0]
        _set_cell_bg(fcell,"E8F0FE")
        fp=fcell.paragraphs[0]; fp.alignment=WD_ALIGN_PARAGRAPH.CENTER
        fp.paragraph_format.space_before=Pt(2); fp.paragraph_format.space_after=Pt(2)
        fr=fp.add_run(data["footer"]); fr.font.size=Pt(8); fr.font.color.rgb=RGBColor(0x17,0x23,0x3B)
    if empty_p is not None and (data["footer"] or _template_partner_logos()):
        empty_p._element.getparent().remove(empty_p._element)
    partner_stream=_template_partner_logos()
    if partner_stream:
        p_logo=ftr.add_paragraph()
        p_logo.alignment=WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.space_before=Pt(4); p_logo.paragraph_format.space_after=Pt(0)
        p_logo.add_run().add_picture(partner_stream,width=Inches(7.17))

    out=io.BytesIO(); doc.save(out); out.seek(0)
    return out, inv["invoice_no"]

def export_workbook(inv_id):
    c=db()
    inv=c.execute("""SELECT i.*,cu.tin,cu.name,cu.address,cu.phone FROM invoices i
        LEFT JOIN customers cu ON cu.id=i.customer_id WHERE i.id=%s""",(inv_id,)).fetchone()
    items=c.execute("SELECT * FROM invoice_items WHERE invoice_id=%s ORDER BY id",(inv_id,)).fetchall()
    c.close()
    wb=load_workbook(TEMPLATE); ws=wb.active
    # Preserve the supplied spreadsheet's layout and cell styling.
    ws["C2"]="Cyrus Information Technologies (Private) Limited"
    ws["C3"]=setting("br_text"); ws["C7"]=_as_date(inv["invoice_date"])
    ws["C7"].number_format="DD/MM/YYYY"; ws["F7"]=inv["invoice_no"]
    ws["A10"]=f"TIN# : {setting('company_tin')}\n"
    ws["A11"]=setting("company_name"); ws["A12"]="No 30, Dharmarama Road,"
    ws["A13"]="Colombo - 06"; ws["A14"]="Sri Lanka"; ws["A15"]=setting("company_phone")
    ws["C16"]=_as_date(inv["supply_date"]); ws["C16"].number_format="DD/MM/YYYY"
    ws["F10"]=inv["tin"] or ""; ws["F11"]="\n".join(x for x in [inv["name"],inv["address"]] if x)
    ws["F15"]=inv["phone"] or ""; ws["F16"]=inv["delivery_address"] or ""
    ws["C19"]=inv["salesperson"] or ""; ws["C20"]=inv["quote_ref"] or ""; ws["C21"]=inv["customer_po"] or ""
    for r in range(24,35):
        for col in ["A","B","C","E","F","G"]: ws[f"{col}{r}"].value=None
    for i,it in enumerate(items[:11],start=24):
        ws[f"A{i}"]=i-23; ws[f"B{i}"]=it["item_code"] or ""; ws[f"C{i}"]=it["description"]
        ws[f"E{i}"]=it["unit_price"]; ws[f"F{i}"]=it["qty"]; ws[f"G{i}"]=f"=E{i}*F{i}"
    ws["G35"]="=SUM(G24:G34)"; ws["G36"]=f"=G35*{float(setting('vat_rate'))}/100"; ws["G37"]="=G35+G36"
    ws["A39"]="Total Amount in words: - "+inv["amount_words"]
    ws["E40"]=inv["payment_mode"] or ""
    ws["B43"]=inv["terms"] or ""
    bank=setting("bank_text").splitlines()
    ws["B44"]=bank[0] if bank else ""; ws["B45"]="\\n".join(bank[1:])
    ws["A52"]=setting("footer")
    # Logo is included in the workbook margin area; original invoice cells remain unchanged.
    if os.path.exists(LOGO):
        try:
            im=XLImage(LOGO); im.width=85; im.height=85; ws.add_image(im,"A1")
        except Exception: pass
    partner_stream=_template_partner_logos()
    if partner_stream:
        try:
            pim=XLImage(partner_stream); pim.width=640; pim.height=67; ws.add_image(pim,"A53")
        except Exception: pass
    out=io.BytesIO(); wb.save(out); out.seek(0); return out

@app.template_filter("money")
def _money(v):
    return f"{float(v or 0):,.2f}"

@app.template_filter("dmy")
def _dmy(v):
    return _fmt_date(v)

@app.route("/login",methods=["GET","POST"])
def login():
    if request.method=="POST":
        c=db(); u=c.execute("SELECT * FROM users WHERE username=%s",(request.form["username"],)).fetchone(); c.close()
        if u and u["is_active"] and check_password_hash(u["password"],request.form["password"]):
            session["username"]=u["username"]; session["role"]=u["role"]; log("LOGIN","Signed in"); return redirect("/")
        flash("Invalid username or password")
    return render_template("login.html")

@app.route("/logout")
def logout():
    if session.get("username"): log("LOGOUT","Signed out")
    session.clear(); return redirect("/login")

@app.route("/")
@login_required
def home():
    c=db(); count=c.execute("SELECT COUNT(*) n FROM invoices").fetchone()["n"]; cust=c.execute("SELECT COUNT(*) n FROM customers").fetchone()["n"]; prod=c.execute("SELECT COUNT(*) n FROM products").fetchone()["n"]; recent=c.execute("SELECT * FROM invoices ORDER BY id DESC LIMIT 8").fetchall(); c.close()
    return render_template("dashboard.html", active="home",
                           count=count, cust=cust, prod=prod, recent=recent)

@app.route("/customers",methods=["GET","POST"])
@login_required
def customers():
    c=db()
    if request.method=="POST":
        c.execute("INSERT INTO customers(tin,name,address,phone) VALUES(%s,%s,%s,%s)",(request.form.get("tin"),request.form["name"],request.form.get("address"),request.form.get("phone"))); c.commit(); log("CUSTOMER_CREATE",request.form["name"])
    rows=c.execute("""SELECT cu.*,
        (SELECT COUNT(*) FROM invoices i WHERE i.customer_id=cu.id) AS invoice_count,
        (SELECT COUNT(*) FROM quotations q WHERE q.customer_id=cu.id) AS quotation_count
        FROM customers cu ORDER BY cu.name""").fetchall()
    c.close()
    return render_template("customers.html", active="customers", rows=rows)

@app.route("/customer/<int:cid>/delete",methods=["POST"])
@login_required
def delete_customer(cid):
    c=db()
    cust=c.execute("SELECT name FROM customers WHERE id=%s",(cid,)).fetchone()
    if not cust:
        c.close(); flash("Customer not found."); return redirect("/customers")
    inv_count=c.execute("SELECT COUNT(*) AS n FROM invoices WHERE customer_id=%s",(cid,)).fetchone()["n"]
    quote_count=c.execute("SELECT COUNT(*) AS n FROM quotations WHERE customer_id=%s",(cid,)).fetchone()["n"]
    if inv_count or quote_count:
        c.close()
        flash("Cannot delete %s: it is used by %d invoice%s and %d quotation%s." % (
            cust["name"], inv_count, "" if inv_count==1 else "s", quote_count, "" if quote_count==1 else "s"))
        return redirect("/customers")
    try:
        c.execute("DELETE FROM customers WHERE id=%s",(cid,))
        c.commit()
    except Exception as e:
        c.rollback(); c.close()
        flash("Could not delete customer: "+str(e)); return redirect("/customers")
    c.close()
    log("CUSTOMER_DELETE",cust["name"])
    flash("Customer %s deleted." % cust["name"])
    return redirect("/customers")

@app.route("/products",methods=["GET","POST"])
@login_required
def products():
    c=db()
    if request.method=="POST":
        c.execute("INSERT INTO products(code,description,price) VALUES(%s,%s,%s)",(request.form.get("code"),request.form["description"],float(request.form["price"]))); c.commit(); log("PRODUCT_CREATE",request.form["description"])
    rows=c.execute("SELECT * FROM products ORDER BY description").fetchall(); c.close()
    return render_template("products.html", active="products", rows=rows)

@app.route("/product/<int:pid>/delete",methods=["POST"])
@login_required
def product_delete(pid):
    c=db()
    p=c.execute("SELECT id,code,description FROM products WHERE id=%s",(pid,)).fetchone()
    if not p:
        c.close(); flash("Product not found."); return redirect("/products")
    try:
        c.execute("DELETE FROM products WHERE id=%s",(pid,))
        c.commit()
    except Exception as e:
        c.rollback(); c.close()
        flash("Could not delete product: "+str(e)); return redirect("/products")
    c.close()
    label=(p["code"]+" · " if p["code"] else "")+p["description"]
    log("PRODUCT_DELETE",label)
    flash("Product %s deleted." % p["description"])
    return redirect("/products")

def _parse_invoice_form():
    invdate=request.form["invoice_date"]; supply=request.form.get("supply_date") or invdate
    codes=request.form.getlist("item_code[]"); descs=request.form.getlist("description[]")
    prices=request.form.getlist("price[]"); qtys=request.form.getlist("qty[]")
    lines=[]; subtotal=0
    for code,desc,price,qty in zip(codes,descs,prices,qtys):
        if desc.strip():
            p=float(price or 0); q=float(qty or 0); ext=p*q; subtotal+=ext; lines.append((code,desc,p,q,ext))
    vat=subtotal*float(setting("vat_rate"))/100; total=subtotal+vat
    return {
        "invoice_date": invdate, "supply_date": supply,
        "customer_id": request.form.get("customer_id") or None,
        "salesperson": request.form.get("salesperson"), "quote_ref": request.form.get("quote_ref"),
        "customer_po": request.form.get("customer_po"), "delivery_address": request.form.get("delivery_address"),
        "payment_mode": request.form.get("payment_mode"), "terms": request.form.get("terms"),
        "subtotal": subtotal, "vat": vat, "total": total, "amount_words": amount_words(total),
        "lines": lines,
    }

def _render_invoice_form(inv=None,items=None):
    c=db(); customers=c.execute("SELECT * FROM customers ORDER BY name").fetchall(); products=c.execute("SELECT * FROM products ORDER BY description").fetchall(); c.close()
    today=date.today().isoformat()
    rows=items if items else [{"item_code":"","description":"","unit_price":0,"qty":1,"extended":0}]
    products_json=[{"code":p["code"] or "","description":p["description"],"price":float(p["price"] or 0)} for p in products]
    return render_template("invoice_form.html", active=("invoices" if inv else "new_invoice"), inv=inv, rows=rows,
                           customers=customers, products=products, products_json=products_json,
                           today=today, vat=setting("vat_rate"))

@app.route("/invoice/new",methods=["GET","POST"])
@login_required
def new_invoice():
    if request.method=="POST":
        try:
            if not setting("next_sequence"):
                flash("Please set the next invoice sequence in Settings before issuing the first invoice."); return redirect("/settings")
            seq=int(setting("next_sequence")); d=_parse_invoice_form(); number=make_invoice_no(d["invoice_date"],seq)
            c=db(); cur=c.execute("""INSERT INTO invoices(invoice_no,invoice_date,supply_date,customer_id,salesperson,quote_ref,customer_po,delivery_address,payment_mode,terms,subtotal,vat,total,amount_words,created_by,created_at)
                VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",(number,d["invoice_date"],d["supply_date"],d["customer_id"],d["salesperson"],d["quote_ref"],d["customer_po"],d["delivery_address"],d["payment_mode"],d["terms"],d["subtotal"],d["vat"],d["total"],d["amount_words"],session["username"],datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
            iid=cur.fetchone()["id"]
            for line in d["lines"]: c.execute("INSERT INTO invoice_items(invoice_id,item_code,description,unit_price,qty,extended) VALUES(%s,%s,%s,%s,%s,%s)",(iid,*line))
            c.execute("UPDATE settings SET setting_value=%s WHERE setting_key='next_sequence'",(str(seq+1),)); c.commit(); c.close()
            log("INVOICE_ISSUED",number); return redirect(url_for("invoice_detail",iid=iid))
        except Exception as e:
            try: c.rollback(); c.close()
            except Exception: pass
            flash("Could not create invoice: "+str(e)); return redirect("/invoice/new")
    return _render_invoice_form()

@app.route("/invoice/<int:iid>/edit",methods=["GET","POST"])
@login_required
def edit_invoice(iid):
    c=db(); inv=c.execute("SELECT * FROM invoices WHERE id=%s",(iid,)).fetchone()
    items=c.execute("SELECT * FROM invoice_items WHERE invoice_id=%s ORDER BY id",(iid,)).fetchall(); c.close()
    if not inv: return "Not found",404
    if request.method=="POST":
        try:
            d=_parse_invoice_form()
            c=db(); c.execute("""UPDATE invoices SET invoice_date=%s,supply_date=%s,customer_id=%s,salesperson=%s,quote_ref=%s,customer_po=%s,delivery_address=%s,payment_mode=%s,terms=%s,subtotal=%s,vat=%s,total=%s,amount_words=%s WHERE id=%s""",
                (d["invoice_date"],d["supply_date"],d["customer_id"],d["salesperson"],d["quote_ref"],d["customer_po"],d["delivery_address"],d["payment_mode"],d["terms"],d["subtotal"],d["vat"],d["total"],d["amount_words"],iid))
            c.execute("DELETE FROM invoice_items WHERE invoice_id=%s",(iid,))
            for line in d["lines"]: c.execute("INSERT INTO invoice_items(invoice_id,item_code,description,unit_price,qty,extended) VALUES(%s,%s,%s,%s,%s,%s)",(iid,*line))
            c.commit(); c.close()
            log("INVOICE_UPDATED",inv["invoice_no"]); flash("Invoice updated.")
            return redirect(url_for("invoice_detail",iid=iid))
        except Exception as e:
            try: c.rollback(); c.close()
            except Exception: pass
            flash("Could not update invoice: "+str(e)); return redirect(url_for("edit_invoice",iid=iid))
    return _render_invoice_form(inv=inv,items=items)

@app.route("/invoices")
@login_required
def invoices():
    c=db(); rows=c.execute("SELECT * FROM invoices ORDER BY id DESC").fetchall()
    items=c.execute("SELECT * FROM invoice_items ORDER BY id").fetchall(); c.close()
    items_by_invoice={}
    for it in items: items_by_invoice.setdefault(it["invoice_id"],[]).append(it)
    return render_template("invoices.html", active="invoices", rows=rows, items_by_invoice=items_by_invoice)

@app.route("/invoice/<int:iid>/delete",methods=["POST"])
@login_required
def delete_invoice(iid):
    c=db()
    inv=c.execute("SELECT invoice_no,total FROM invoices WHERE id=%s",(iid,)).fetchone()
    if not inv:
        c.close(); flash("Invoice not found."); return redirect("/invoices")
    try:
        # Release any quotation that was converted to this invoice so it can be converted again.
        c.execute("UPDATE quotations SET status='Accepted',converted_invoice_id=NULL WHERE converted_invoice_id=%s",(iid,))
        c.execute("DELETE FROM invoice_items WHERE invoice_id=%s",(iid,))
        c.execute("DELETE FROM invoices WHERE id=%s",(iid,))
        c.commit()
    except Exception as e:
        c.rollback(); c.close()
        flash("Could not delete invoice: "+str(e)); return redirect("/invoices")
    c.close()
    log("INVOICE_DELETED","%s (LKR %s)" % (inv["invoice_no"],_fmt_num(inv["total"])))
    flash("Invoice %s deleted." % inv["invoice_no"])
    return redirect("/invoices")

@app.route("/invoice/<int:iid>")
@login_required
def invoice_detail(iid):
    data=get_invoice_export_data(iid)
    if not data:return "Not found",404
    return render_template("invoice_detail.html", active="invoices", inv=data["inv"], items=data["items"], doc=data)

@app.route("/invoice/<int:iid>/xlsx")
@login_required
def xlsx(iid):
    b=export_workbook(iid); c=db(); inv=c.execute("SELECT invoice_no FROM invoices WHERE id=%s",(iid,)).fetchone(); c.close()
    if not inv: return "Not found",404
    log("INVOICE_EXPORT_XLSX",inv["invoice_no"])
    return send_file(b,as_attachment=True,download_name=inv["invoice_no"]+".xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/invoice/<int:iid>/pdf")
@login_required
def pdf(iid):
    b,inv_no=export_pdf(iid)
    if not b: return "Not found",404
    inline=request.args.get("inline")=="1"
    log("INVOICE_PRINT_PDF" if inline else "INVOICE_EXPORT_PDF",inv_no)
    return send_file(b,as_attachment=not inline,download_name=inv_no+".pdf",mimetype="application/pdf")

@app.route("/invoice/<int:iid>/docx")
@login_required
def docx_export(iid):
    b,inv_no=export_docx(iid)
    if not b: return "Not found",404
    log("INVOICE_EXPORT_DOCX",inv_no)
    return send_file(b,as_attachment=True,download_name=inv_no+".docx",mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

def _parse_quotation_form():
    qdate=request.form["quotation_date"]
    valid=request.form.get("valid_until") or None
    codes=request.form.getlist("item_code[]"); descs=request.form.getlist("description[]")
    prices=request.form.getlist("price[]"); qtys=request.form.getlist("qty[]")
    lines=[]; subtotal=0
    for code,desc,price,qty in zip(codes,descs,prices,qtys):
        if desc.strip():
            p=float(price or 0); q=float(qty or 0); ext=p*q; subtotal+=ext; lines.append((code,desc,p,q,ext))
    vat=subtotal*float(setting("vat_rate"))/100; total=subtotal+vat
    return {
        "quotation_date": qdate, "valid_until": valid,
        "customer_id": request.form.get("customer_id") or None,
        "salesperson": request.form.get("salesperson"),
        "customer_po": request.form.get("customer_po"), "delivery_address": request.form.get("delivery_address"),
        "payment_mode": request.form.get("payment_mode"), "terms": request.form.get("terms"),
        "subtotal": subtotal, "vat": vat, "total": total, "amount_words": amount_words(total),
        "lines": lines,
    }

def _render_quotation_form(q=None,items=None):
    c=db(); customers=c.execute("SELECT * FROM customers ORDER BY name").fetchall(); products=c.execute("SELECT * FROM products ORDER BY description").fetchall(); c.close()
    today=date.today().isoformat()
    default_valid=(date.today()+timedelta(days=30)).isoformat()
    rows=items if items else [{"item_code":"","description":"","unit_price":0,"qty":1,"extended":0}]
    products_json=[{"code":p["code"] or "","description":p["description"],"price":float(p["price"] or 0)} for p in products]
    return render_template("quotation_form.html", active=("quotations" if q else "new_quotation"), q=q, rows=rows,
                           customers=customers, products=products, products_json=products_json,
                           today=today, default_valid=default_valid, vat=setting("vat_rate"),
                           statuses=QUOTATION_STATUSES)

@app.route("/quotations")
@login_required
def quotations():
    c=db(); rows=c.execute("SELECT * FROM quotations ORDER BY id DESC").fetchall()
    items=c.execute("SELECT * FROM quotation_items ORDER BY id").fetchall(); c.close()
    items_by_quotation={}
    for it in items: items_by_quotation.setdefault(it["quotation_id"],[]).append(it)
    for q in rows: q["display_status"]=_quotation_display_status(q)
    return render_template("quotations.html", active="quotations", rows=rows,
                           items_by_quotation=items_by_quotation, statuses=QUOTATION_STATUSES)

@app.route("/quotation/new",methods=["GET","POST"])
@login_required
def new_quotation():
    if request.method=="POST":
        try:
            seq_raw=setting("next_quotation_sequence"); seq=int(seq_raw) if seq_raw else 1
            d=_parse_quotation_form(); number=make_quotation_no(d["quotation_date"],seq)
            status=request.form.get("status") or "Draft"
            if status not in QUOTATION_STATUSES or status=="Converted": status="Draft"
            c=db(); cur=c.execute("""INSERT INTO quotations(quotation_no,quotation_date,valid_until,customer_id,salesperson,customer_po,delivery_address,payment_mode,terms,subtotal,vat,total,amount_words,status,created_by,created_at)
                VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",(number,d["quotation_date"],d["valid_until"],d["customer_id"],d["salesperson"],d["customer_po"],d["delivery_address"],d["payment_mode"],d["terms"],d["subtotal"],d["vat"],d["total"],d["amount_words"],status,session["username"],datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
            qid=cur.fetchone()["id"]
            for line in d["lines"]: c.execute("INSERT INTO quotation_items(quotation_id,item_code,description,unit_price,qty,extended) VALUES(%s,%s,%s,%s,%s,%s)",(qid,*line))
            c.execute("UPDATE settings SET setting_value=%s WHERE setting_key='next_quotation_sequence'",(str(seq+1),)); c.commit(); c.close()
            log("QUOTATION_CREATED",number); flash("Quotation created.")
            return redirect(url_for("quotation_detail",qid=qid))
        except Exception as e:
            try: c.rollback(); c.close()
            except Exception: pass
            flash("Could not create quotation: "+str(e)); return redirect("/quotation/new")
    return _render_quotation_form()

@app.route("/quotation/<int:qid>")
@login_required
def quotation_detail(qid):
    data=get_quotation_export_data(qid)
    if not data: return "Not found",404
    q=data["q"]; q["display_status"]=_quotation_display_status(q)
    return render_template("quotation_detail.html", active="quotations", q=q, items=data["items"],
                           doc=data, statuses=QUOTATION_STATUSES)

@app.route("/quotation/<int:qid>/edit",methods=["GET","POST"])
@login_required
def edit_quotation(qid):
    c=db(); q=c.execute("SELECT * FROM quotations WHERE id=%s",(qid,)).fetchone()
    items=c.execute("SELECT * FROM quotation_items WHERE quotation_id=%s ORDER BY id",(qid,)).fetchall(); c.close()
    if not q: return "Not found",404
    if request.method=="POST":
        try:
            d=_parse_quotation_form()
            status=q["status"]
            if not q["converted_invoice_id"]:
                new_status=request.form.get("status")
                if new_status in QUOTATION_STATUSES and new_status!="Converted": status=new_status
            c=db(); c.execute("""UPDATE quotations SET quotation_date=%s,valid_until=%s,customer_id=%s,salesperson=%s,customer_po=%s,delivery_address=%s,payment_mode=%s,terms=%s,subtotal=%s,vat=%s,total=%s,amount_words=%s,status=%s WHERE id=%s""",
                (d["quotation_date"],d["valid_until"],d["customer_id"],d["salesperson"],d["customer_po"],d["delivery_address"],d["payment_mode"],d["terms"],d["subtotal"],d["vat"],d["total"],d["amount_words"],status,qid))
            c.execute("DELETE FROM quotation_items WHERE quotation_id=%s",(qid,))
            for line in d["lines"]: c.execute("INSERT INTO quotation_items(quotation_id,item_code,description,unit_price,qty,extended) VALUES(%s,%s,%s,%s,%s,%s)",(qid,*line))
            c.commit(); c.close()
            log("QUOTATION_UPDATED",q["quotation_no"]); flash("Quotation updated.")
            return redirect(url_for("quotation_detail",qid=qid))
        except Exception as e:
            try: c.rollback(); c.close()
            except Exception: pass
            flash("Could not update quotation: "+str(e)); return redirect(url_for("edit_quotation",qid=qid))
    return _render_quotation_form(q=q,items=items)

@app.route("/quotation/<int:qid>/status",methods=["POST"])
@login_required
def quotation_status(qid):
    status=request.form.get("status") or "Draft"
    if status not in QUOTATION_STATUSES or status=="Converted":
        flash("Choose a valid quotation status. Use Convert to invoice to mark it Converted.")
        return redirect(url_for("quotation_detail",qid=qid))
    c=db(); q=c.execute("SELECT quotation_no,status,converted_invoice_id FROM quotations WHERE id=%s",(qid,)).fetchone()
    if not q: c.close(); return "Not found",404
    if q["converted_invoice_id"]:
        c.close(); flash("A converted quotation cannot change status."); return redirect(url_for("quotation_detail",qid=qid))
    c.execute("UPDATE quotations SET status=%s WHERE id=%s",(status,qid)); c.commit(); c.close()
    log("QUOTATION_STATUS","%s -> %s" % (q["quotation_no"],status)); flash("Quotation status updated.")
    return redirect(url_for("quotation_detail",qid=qid))

@app.route("/quotation/<int:qid>/pdf")
@login_required
def quotation_pdf(qid):
    data=get_quotation_export_data(qid)
    if not data: return "Not found",404
    b=build_invoice_pdf(data,data["q"],data["items"],doc_title="QUOTATION",
                        date1_label="Quotation Date:",number_label="Quotation No.:",
                        date2_label="Valid Until:",party_to_label="To",
                        party_ref_label="Reference:",total_label="Quotation Total (LKR)",
                        theme=setting("quotation_template"))
    inline=request.args.get("inline")=="1"
    log("QUOTATION_PRINT_PDF" if inline else "QUOTATION_EXPORT_PDF",data["q"]["quotation_no"])
    return send_file(b,as_attachment=not inline,download_name=data["q"]["quotation_no"]+".pdf",mimetype="application/pdf")

@app.route("/quotation/<int:qid>/convert",methods=["POST"])
@login_required
def quotation_convert(qid):
    c=db()
    q=c.execute("SELECT * FROM quotations WHERE id=%s",(qid,)).fetchone()
    if not q: c.close(); return "Not found",404
    if q["converted_invoice_id"]:
        iid=q["converted_invoice_id"]; c.close()
        flash("This quotation has already been converted."); return redirect(url_for("invoice_detail",iid=iid))
    seq_raw=setting("next_sequence")
    if not seq_raw:
        c.close(); flash("Please set the next invoice sequence in Settings before converting a quotation."); return redirect("/settings")
    try:
        seq=int(seq_raw); items=c.execute("SELECT * FROM quotation_items WHERE quotation_id=%s ORDER BY id",(qid,)).fetchall()
        today=date.today().isoformat(); number=make_invoice_no(today,seq)
        cur=c.execute("""INSERT INTO invoices(invoice_no,invoice_date,supply_date,customer_id,salesperson,quote_ref,customer_po,delivery_address,payment_mode,terms,subtotal,vat,total,amount_words,created_by,created_at)
            VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",(number,today,today,q["customer_id"],q["salesperson"],q["quotation_no"],q["customer_po"],q["delivery_address"],q["payment_mode"],q["terms"],q["subtotal"],q["vat"],q["total"],q["amount_words"],session["username"],datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        iid=cur.fetchone()["id"]
        for it in items: c.execute("INSERT INTO invoice_items(invoice_id,item_code,description,unit_price,qty,extended) VALUES(%s,%s,%s,%s,%s,%s)",(iid,it["item_code"],it["description"],it["unit_price"],it["qty"],it["extended"]))
        c.execute("UPDATE quotations SET status='Converted',converted_invoice_id=%s WHERE id=%s",(iid,qid))
        c.execute("UPDATE settings SET setting_value=%s WHERE setting_key='next_sequence'",(str(seq+1),))
        c.commit(); c.close()
        log("QUOTATION_CONVERTED","%s -> %s" % (q["quotation_no"],number))
        flash("Quotation converted to invoice "+number+".")
        return redirect(url_for("invoice_detail",iid=iid))
    except Exception as e:
        c.rollback(); c.close()
        flash("Could not convert quotation: "+str(e)); return redirect(url_for("quotation_detail",qid=qid))

@app.route("/quotation/<int:qid>/delete",methods=["POST"])
@login_required
def delete_quotation(qid):
    c=db()
    q=c.execute("SELECT quotation_no,converted_invoice_id FROM quotations WHERE id=%s",(qid,)).fetchone()
    if not q:
        c.close(); flash("Quotation not found."); return redirect("/quotations")
    try:
        c.execute("DELETE FROM quotation_items WHERE quotation_id=%s",(qid,))
        c.execute("DELETE FROM quotations WHERE id=%s",(qid,))
        c.commit()
    except Exception as e:
        c.rollback(); c.close()
        flash("Could not delete quotation: "+str(e)); return redirect("/quotations")
    c.close()
    log("QUOTATION_DELETED",q["quotation_no"])
    flash("Quotation %s deleted." % q["quotation_no"])
    return redirect("/quotations")

SETTING_KEYS=["company_tin","company_name","company_address","company_phone","footer","bank_text","vat_rate","company_code","next_sequence","next_quotation_sequence","br_text","invoice_template","quotation_template"]

def settings_from_form(form):
    """Current form values, falling back to stored settings for missing keys."""
    vals={}
    for k in SETTING_KEYS:
        v=form.get(k)
        vals[k]=setting(k) if v is None else v
    return vals

def _preview_number(vals):
    seq="".join(ch for ch in (vals.get("next_sequence") or "") if ch.isdigit())
    seq=int(seq) if seq else 1
    code=(vals.get("company_code") or "CITL").strip() or "CITL"
    return "%s_%s_%05d" % (date.today().strftime("%y%b").upper(),code,seq)

def preview_invoice_data(vals):
    """Sample invoice used by the Settings live preview (never written to the database)."""
    today=date.today().isoformat()
    items=[
        {"item_code":"SAMPLE-1","description":"Sample product line","unit_price":650.0,"qty":2,"extended":1300.0},
        {"item_code":"SERVICE","description":"Sample service line","unit_price":1000.0,"qty":1,"extended":1000.0},
    ]
    subtotal=sum(it["extended"] for it in items)
    try: rate=float(vals.get("vat_rate") or 0)
    except (TypeError,ValueError): rate=0.0
    vat=subtotal*rate/100
    total=subtotal+vat
    inv={
        "invoice_no":_preview_number(vals),
        "invoice_date":today,"supply_date":today,
        "salesperson":"Sample User","quote_ref":"Q-0001","customer_po":"PO-0001",
        "tin":"000000000","name":"Sample Customer (Pvt) Ltd",
        "address":"No 1, Sample Road\nColombo - 01\nSri Lanka","phone":"(+94) 11 000 0000",
        "delivery_address":"Same as billing address",
        "payment_mode":"Bank Transfer","terms":"30 days",
        "subtotal":subtotal,"vat":vat,"total":total,"amount_words":amount_words(total),
    }
    return {
        "inv":inv,"items":items,
        "inv_date":_fmt_date(today),"supply_date":_fmt_date(today),
        "company_name":vals.get("company_name") or "Cyrus Information Technologies (Pvt) Ltd",
        "company_tin":vals.get("company_tin") or "",
        "company_address":(vals.get("company_address") or "").replace("\\n","\n"),
        "company_phone":vals.get("company_phone") or "",
        "br_text":vals.get("br_text") or "",
        "vat_rate":vals.get("vat_rate") or "18",
        "bank_text":(vals.get("bank_text") or "").replace("\\n","\n"),
        "footer":vals.get("footer") or "",
    }

def _preview_quotation_number(vals):
    seq="".join(ch for ch in (vals.get("next_quotation_sequence") or "") if ch.isdigit())
    seq=int(seq) if seq else 1
    code=(vals.get("company_code") or "CITL").strip() or "CITL"
    return "%s_%s_Q%05d" % (date.today().strftime("%y%b").upper(),code,seq)

@app.route("/settings/preview.pdf",methods=["POST"])
@login_required
def settings_preview_pdf():
    vals=settings_from_form(request.form)
    data=preview_invoice_data(vals)
    if request.form.get("preview_doc")=="quotation":
        data["inv"]["invoice_no"]=_preview_quotation_number(vals)
        pdf=build_invoice_pdf(data,data["inv"],data["items"],doc_title="QUOTATION",
                              date1_label="Quotation Date:",number_label="Quotation No.:",
                              date2_label="Valid Until:",party_to_label="To",
                              party_ref_label="Reference:",total_label="Quotation Total (LKR)",
                              theme=vals.get("quotation_template") or "classic")
        download_name="quotation-preview.pdf"
    else:
        pdf=build_invoice_pdf(data,data["inv"],data["items"],
                              theme=vals.get("invoice_template") or "classic")
        download_name="invoice-preview.pdf"
    resp=send_file(pdf,mimetype="application/pdf",download_name=download_name)
    resp.headers["Cache-Control"]="no-store, max-age=0"
    return resp

@app.route("/settings",methods=["GET","POST"])
@login_required
def settings():
    if request.method=="POST":
        keys=["company_tin","company_name","company_address","company_phone","footer","bank_text","vat_rate","company_code","next_sequence","next_quotation_sequence","br_text","invoice_template","quotation_template"]
        c=db()
        for k in keys:c.execute("INSERT INTO settings(setting_key,setting_value) VALUES(%s,%s) ON CONFLICT (setting_key) DO UPDATE SET setting_value=EXCLUDED.setting_value",(k,request.form.get(k,"")))
        c.commit(); c.close(); log("SETTINGS_UPDATE","Company/invoice settings updated"); flash("Settings saved.")
        return redirect("/settings")
    vals={k:setting(k) for k in SETTING_KEYS}
    return render_template("settings.html", active="settings", vals=vals, doc_templates=pdf_template_choices())

@app.route("/logs")
@login_required
def logs():
    c=db(); rows=c.execute("SELECT * FROM logs ORDER BY id DESC LIMIT 500").fetchall(); c.close()
    return render_template("logs.html", active="logs", rows=rows)

@app.errorhandler(psycopg.Error)
def _database_unavailable(e):
    print("database error: %s" % e,flush=True)
    # Set CITL_DB_DEBUG=1 to print the real reason on the page; useful while
    # wiring up a hosted database. Leave it unset in normal use.
    detail=str(e) if os.environ.get("CITL_DB_DEBUG","0")=="1" else None
    return render_template("db_error.html",detail=detail), 503

# If the database is unreachable we still start so the platform health check can
# pass and the operator sees a readable page instead of a restart loop.
try:
    init_db()
except Exception as _startup_error:
    print("init_db failed at startup: %s" % _startup_error,flush=True)

if __name__=="__main__":
    # Accessible to computers on the same office network. On Render/PaaS the
    # platform supplies PORT and runs the app through gunicorn instead.
    app.run(host="0.0.0.0",port=PORT,debug=False)
