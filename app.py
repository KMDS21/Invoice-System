
import os, sqlite3, io
from datetime import date, datetime
from functools import wraps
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
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage

APP_DIR=os.path.dirname(os.path.abspath(__file__))
DB=os.path.join(APP_DIR,"cyrus_invoice.db")
TEMPLATE=os.path.join(APP_DIR,"invoice_template.xlsx")
LOGO=os.path.join(APP_DIR,"cyrus_logo.png")
app=Flask(__name__)
app.secret_key=os.environ.get("CITL_SECRET_KEY","CHANGE-THIS-SECRET-KEY-BEFORE-USE")

def db():
    c=sqlite3.connect(DB); c.row_factory=sqlite3.Row
    return c

def init_db():
    c=db()
    c.executescript("""
    CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY, username TEXT UNIQUE, password TEXT, role TEXT DEFAULT 'user');
    CREATE TABLE IF NOT EXISTS customers(id INTEGER PRIMARY KEY, tin TEXT, name TEXT NOT NULL, address TEXT, phone TEXT);
    CREATE TABLE IF NOT EXISTS products(id INTEGER PRIMARY KEY, code TEXT, description TEXT NOT NULL, price REAL NOT NULL DEFAULT 0);
    CREATE TABLE IF NOT EXISTS invoices(id INTEGER PRIMARY KEY, invoice_no TEXT UNIQUE, invoice_date TEXT, supply_date TEXT, customer_id INTEGER, salesperson TEXT, quote_ref TEXT, customer_po TEXT, delivery_address TEXT, payment_mode TEXT, terms TEXT, subtotal REAL, vat REAL, total REAL, amount_words TEXT, status TEXT DEFAULT 'Issued', created_by TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS invoice_items(id INTEGER PRIMARY KEY, invoice_id INTEGER, item_code TEXT, description TEXT, unit_price REAL, qty REAL, extended REAL);
    CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT);
    CREATE TABLE IF NOT EXISTS logs(id INTEGER PRIMARY KEY, username TEXT, action TEXT, detail TEXT, created_at TEXT);
    """)
    if not c.execute("SELECT id FROM users LIMIT 1").fetchone():
        c.execute("INSERT INTO users(username,password,role) VALUES(?,?,?)",
                  ("admin",generate_password_hash(os.environ.get("CITL_ADMIN_PASSWORD","ChangeMe123!")),"admin"))
    defaults={"company_tin":"102436385","company_name":"Cyrus Information Technologies (Pvt) Ltd",
    "company_address":"No 30, Dharmarama Road,\\nColombo - 06\\nSri Lanka",
    "company_phone":"(+94) 11 227 8921","footer":"No 30, Dharmarama Road, Colombo-6, Sri Lanka. 00600, Sri Lanka. Tel: (94) 011 22 78 921 Email: sales@cyrusit.lk",
    "bank_text":"Payment should be made by cheque or fund transfer. Cheque to be drawn in favour of “\\nPayment - “Cyrus Information Technologies (Pvt) Ltd” / Sampath Bank PLC / Battaramulla Branch / AC# 106114025425 / AC # 006110011383",
    "vat_rate":"18","company_code":"CITL","next_sequence":"","sequence_year":"","sequence_month":"",
    "br_text":"BR - PV 106116"}
    for k,v in defaults.items(): c.execute("INSERT OR IGNORE INTO settings(key,value) VALUES(?,?)",(k,v))
    c.commit(); c.close()

def setting(k):
    c=db(); r=c.execute("SELECT value FROM settings WHERE key=?",(k,)).fetchone(); c.close()
    return r["value"] if r else ""

def log(action,detail):
    c=db(); c.execute("INSERT INTO logs(username,action,detail,created_at) VALUES(?,?,?,?)",
        (session.get("username","system"),action,detail,datetime.now().isoformat(timespec="seconds"))); c.commit(); c.close()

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

def _fmt_date(val):
    if not val: return ""
    try: return datetime.strptime(val,"%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError: return val

def _fmt_num(val):
    return f"{float(val or 0):,.2f}"

def get_invoice_export_data(iid):
    c=db()
    inv=c.execute("""SELECT i.*,cu.tin,cu.name,cu.address,cu.phone FROM invoices i
        LEFT JOIN customers cu ON cu.id=i.customer_id WHERE i.id=?""",(iid,)).fetchone()
    items=c.execute("SELECT * FROM invoice_items WHERE invoice_id=? ORDER BY id",(iid,)).fetchall()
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

def export_pdf(iid):
    data=get_invoice_export_data(iid)
    if not data: return None, None
    inv, items = data["inv"], data["items"]
    out=io.BytesIO()
    doc=SimpleDocTemplate(out,pagesize=A4,leftMargin=14*mm,rightMargin=14*mm,topMargin=12*mm,bottomMargin=12*mm)
    styles=getSampleStyleSheet()
    normal=ParagraphStyle("InvNormal",parent=styles["Normal"],fontName="Helvetica",fontSize=9,leading=12)
    small=ParagraphStyle("InvSmall",parent=styles["Normal"],fontName="Helvetica",fontSize=8,leading=10.5,textColor=colors.HexColor("#444444"))
    bold=ParagraphStyle("InvBold",parent=normal,fontName="Helvetica-Bold")
    title_style=ParagraphStyle("InvTitle",parent=styles["Normal"],fontName="Helvetica-Bold",fontSize=15,leading=18,textColor=colors.HexColor("#172d62"))
    right_style=ParagraphStyle("InvRight",parent=normal,alignment=2)
    right_bold=ParagraphStyle("InvRightBold",parent=bold,alignment=2)

    story=[]
    logo_cell=RLImage(LOGO,width=20*mm,height=20*mm) if os.path.exists(LOGO) else ""
    header_right=[
        Paragraph(data["company_name"],title_style),
        Paragraph(data["br_text"],small),
        Spacer(1,2*mm),
        Paragraph("<b>TAX INVOICE</b>",ParagraphStyle("TaxTitle",parent=normal,fontName="Helvetica-Bold",fontSize=12,textColor=colors.HexColor("#174c9c"))),
    ]
    hdr_tbl=Table([[logo_cell,header_right]],colWidths=[24*mm,158*mm])
    hdr_tbl.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"TOP"),("LEFTPADDING",(0,0),(-1,-1),0),("RIGHTPADDING",(0,0),(-1,-1),0)]))
    story.extend([hdr_tbl,Spacer(1,4*mm)])

    meta_tbl=Table([
        [Paragraph("<b>Date of Invoice:</b>",normal),Paragraph(data["inv_date"],normal),
         Paragraph("<b>Tax Invoice No.:</b>",normal),Paragraph(inv["invoice_no"],bold)],
        [Paragraph("<b>Date of Supply:</b>",normal),Paragraph(data["supply_date"],normal),
         Paragraph("<b>Sales Person:</b>",normal),Paragraph(inv["salesperson"] or "-",normal)],
    ],colWidths=[32*mm,59*mm,34*mm,57*mm])
    meta_tbl.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),0.6,colors.HexColor("#c7d2e4")),
        ("INNERGRID",(0,0),(-1,-1),0.4,colors.HexColor("#e1e7f0")),
        ("BACKGROUND",(0,0),(0,-1),colors.HexColor("#edf3ff")),
        ("BACKGROUND",(2,0),(2,-1),colors.HexColor("#edf3ff")),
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
        [Paragraph("<b>From</b>",bold),Paragraph("<b>Bill To</b>",bold)],
        [Paragraph(seller_lines,normal),Paragraph(buyer_lines,normal)],
        [Paragraph(f"<b>Quote Ref:</b> {inv['quote_ref'] or '-'}",small),Paragraph(f"<b>Customer PO:</b> {inv['customer_po'] or '-'}",small)],
    ],colWidths=[91*mm,91*mm])
    party_tbl.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),0.6,colors.HexColor("#c7d2e4")),
        ("INNERGRID",(0,0),(-1,-1),0.4,colors.HexColor("#e1e7f0")),
        ("BACKGROUND",(0,0),(-1,0),colors.HexColor("#edf3ff")),
        ("VALIGN",(0,0),(-1,-1),"TOP"),
        ("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4),
    ]))
    story.extend([party_tbl,Spacer(1,5*mm)])

    rows=[[Paragraph("<b>#</b>",bold),Paragraph("<b>Item Code</b>",bold),Paragraph("<b>Description</b>",bold),
           Paragraph("<b>Unit Price</b>",right_bold),Paragraph("<b>Qty</b>",right_bold),Paragraph("<b>Extended Price</b>",right_bold)]]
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
    rows.append(["","","",Paragraph("<b>Total Amount Including VAT (LKR)</b>",right_bold),"",Paragraph(f"<b>{_fmt_num(inv['total'])}</b>",right_bold)])

    item_tbl=Table(rows,colWidths=[10*mm,24*mm,72*mm,26*mm,16*mm,34*mm],repeatRows=1)
    n_items=len(items)
    item_tbl.setStyle(TableStyle([
        ("BOX",(0,0),(-1,n_items),0.6,colors.HexColor("#c7d2e4")),
        ("INNERGRID",(0,0),(-1,n_items),0.4,colors.HexColor("#e1e7f0")),
        ("BACKGROUND",(0,0),(-1,0),colors.HexColor("#172d62")),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("SPAN",(3,n_items+1),(4,n_items+1)),
        ("SPAN",(3,n_items+2),(4,n_items+2)),
        ("SPAN",(3,n_items+3),(4,n_items+3)),
        ("BOX",(3,n_items+1),(-1,-1),0.6,colors.HexColor("#c7d2e4")),
        ("INNERGRID",(3,n_items+1),(-1,-1),0.4,colors.HexColor("#e1e7f0")),
        ("BACKGROUND",(3,n_items+3),(-1,n_items+3),colors.HexColor("#edf3ff")),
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
    if data["footer"]:
        story.append(Paragraph(data["footer"],ParagraphStyle("InvFoot",parent=small,alignment=1)))

    doc.build(story)
    out.seek(0)
    return out, inv["invoice_no"]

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
        sec.top_margin=Inches(0.5); sec.bottom_margin=Inches(0.5)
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
        cell=tbl.rows[0].cells[i]; cell.width=widths[i]; _set_cell_bg(cell,"172D62")
        p=cell.paragraphs[0]; run=p.add_run(h); run.bold=True; run.font.color.rgb=RGBColor(0xFF,0xFF,0xFF)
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

    if data["footer"]:
        p_foot=doc.add_paragraph(data["footer"])
        p_foot.alignment=WD_ALIGN_PARAGRAPH.CENTER
        p_foot.paragraph_format.space_before=Pt(10)
        for run in p_foot.runs: run.font.size=Pt(8); run.font.color.rgb=RGBColor(0x55,0x55,0x55)

    out=io.BytesIO(); doc.save(out); out.seek(0)
    return out, inv["invoice_no"]

def export_workbook(inv_id):
    c=db()
    inv=c.execute("""SELECT i.*,cu.tin,cu.name,cu.address,cu.phone FROM invoices i
        LEFT JOIN customers cu ON cu.id=i.customer_id WHERE i.id=?""",(inv_id,)).fetchone()
    items=c.execute("SELECT * FROM invoice_items WHERE invoice_id=? ORDER BY id",(inv_id,)).fetchall()
    c.close()
    wb=load_workbook(TEMPLATE); ws=wb.active
    # Preserve the supplied spreadsheet's layout and cell styling.
    ws["C2"]="Cyrus Information Technologies (Private) Limited"
    ws["C3"]=setting("br_text"); ws["C7"]=datetime.strptime(inv["invoice_date"],"%Y-%m-%d")
    ws["C7"].number_format="DD/MM/YYYY"; ws["F7"]=inv["invoice_no"]
    ws["A10"]=f"TIN# : {setting('company_tin')}\n"
    ws["A11"]=setting("company_name"); ws["A12"]="No 30, Dharmarama Road,"
    ws["A13"]="Colombo - 06"; ws["A14"]="Sri Lanka"; ws["A15"]=setting("company_phone")
    ws["C16"]=datetime.strptime(inv["supply_date"],"%Y-%m-%d"); ws["C16"].number_format="DD/MM/YYYY"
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
        c=db(); u=c.execute("SELECT * FROM users WHERE username=?",(request.form["username"],)).fetchone(); c.close()
        if u and check_password_hash(u["password"],request.form["password"]):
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
        c.execute("INSERT INTO customers(tin,name,address,phone) VALUES(?,?,?,?)",(request.form.get("tin"),request.form["name"],request.form.get("address"),request.form.get("phone"))); c.commit(); log("CUSTOMER_CREATE",request.form["name"])
    rows=c.execute("SELECT * FROM customers ORDER BY name").fetchall(); c.close()
    return render_template("customers.html", active="customers", rows=rows)

@app.route("/products",methods=["GET","POST"])
@login_required
def products():
    c=db()
    if request.method=="POST":
        c.execute("INSERT INTO products(code,description,price) VALUES(?,?,?)",(request.form.get("code"),request.form["description"],float(request.form["price"]))); c.commit(); log("PRODUCT_CREATE",request.form["description"])
    rows=c.execute("SELECT * FROM products ORDER BY description").fetchall(); c.close()
    return render_template("products.html", active="products", rows=rows)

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
    products_json=[{"code":p["code"] or "","description":p["description"],"price":p["price"]} for p in products]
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
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",(number,d["invoice_date"],d["supply_date"],d["customer_id"],d["salesperson"],d["quote_ref"],d["customer_po"],d["delivery_address"],d["payment_mode"],d["terms"],d["subtotal"],d["vat"],d["total"],d["amount_words"],session["username"],datetime.now().isoformat(timespec="seconds")))
            iid=cur.lastrowid
            for line in d["lines"]: c.execute("INSERT INTO invoice_items(invoice_id,item_code,description,unit_price,qty,extended) VALUES(?,?,?,?,?,?)",(iid,*line))
            c.execute("UPDATE settings SET value=? WHERE key='next_sequence'",(str(seq+1),)); c.commit(); c.close()
            log("INVOICE_ISSUED",number); return redirect(url_for("invoice_detail",iid=iid))
        except Exception as e:
            flash("Could not create invoice: "+str(e)); return redirect("/invoice/new")
    return _render_invoice_form()

@app.route("/invoice/<int:iid>/edit",methods=["GET","POST"])
@login_required
def edit_invoice(iid):
    c=db(); inv=c.execute("SELECT * FROM invoices WHERE id=?",(iid,)).fetchone()
    items=c.execute("SELECT * FROM invoice_items WHERE invoice_id=? ORDER BY id",(iid,)).fetchall(); c.close()
    if not inv: return "Not found",404
    if request.method=="POST":
        try:
            d=_parse_invoice_form()
            c=db(); c.execute("""UPDATE invoices SET invoice_date=?,supply_date=?,customer_id=?,salesperson=?,quote_ref=?,customer_po=?,delivery_address=?,payment_mode=?,terms=?,subtotal=?,vat=?,total=?,amount_words=? WHERE id=?""",
                (d["invoice_date"],d["supply_date"],d["customer_id"],d["salesperson"],d["quote_ref"],d["customer_po"],d["delivery_address"],d["payment_mode"],d["terms"],d["subtotal"],d["vat"],d["total"],d["amount_words"],iid))
            c.execute("DELETE FROM invoice_items WHERE invoice_id=?",(iid,))
            for line in d["lines"]: c.execute("INSERT INTO invoice_items(invoice_id,item_code,description,unit_price,qty,extended) VALUES(?,?,?,?,?,?)",(iid,*line))
            c.commit(); c.close()
            log("INVOICE_UPDATED",inv["invoice_no"]); flash("Invoice updated.")
            return redirect(url_for("invoice_detail",iid=iid))
        except Exception as e:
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

@app.route("/invoice/<int:iid>")
@login_required
def invoice_detail(iid):
    data=get_invoice_export_data(iid)
    if not data:return "Not found",404
    return render_template("invoice_detail.html", active="invoices", inv=data["inv"], items=data["items"], doc=data)

@app.route("/invoice/<int:iid>/xlsx")
@login_required
def xlsx(iid):
    b=export_workbook(iid); c=db(); inv=c.execute("SELECT invoice_no FROM invoices WHERE id=?",(iid,)).fetchone(); c.close()
    if not inv: return "Not found",404
    log("INVOICE_EXPORT_XLSX",inv["invoice_no"])
    return send_file(b,as_attachment=True,download_name=inv["invoice_no"]+".xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/invoice/<int:iid>/pdf")
@login_required
def pdf(iid):
    b,inv_no=export_pdf(iid)
    if not b: return "Not found",404
    log("INVOICE_EXPORT_PDF",inv_no)
    return send_file(b,as_attachment=True,download_name=inv_no+".pdf",mimetype="application/pdf")

@app.route("/invoice/<int:iid>/docx")
@login_required
def docx_export(iid):
    b,inv_no=export_docx(iid)
    if not b: return "Not found",404
    log("INVOICE_EXPORT_DOCX",inv_no)
    return send_file(b,as_attachment=True,download_name=inv_no+".docx",mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

@app.route("/settings",methods=["GET","POST"])
@login_required
def settings():
    if request.method=="POST":
        keys=["company_tin","company_name","company_address","company_phone","footer","bank_text","vat_rate","company_code","next_sequence","br_text"]
        c=db()
        for k in keys:c.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",(k,request.form.get(k,"")))
        c.commit(); c.close(); log("SETTINGS_UPDATE","Company/invoice settings updated"); flash("Settings saved.")
        return redirect("/settings")
    vals={k:setting(k) for k in ["company_tin","company_name","company_address","company_phone","footer","bank_text","vat_rate","company_code","next_sequence","br_text"]}
    return render_template("settings.html", active="settings", vals=vals)

@app.route("/logs")
@login_required
def logs():
    c=db(); rows=c.execute("SELECT * FROM logs ORDER BY id DESC LIMIT 500").fetchall(); c.close()
    return render_template("logs.html", active="logs", rows=rows)

init_db()
if __name__=="__main__":
    # Accessible to computers on the same office network.
    app.run(host="0.0.0.0",port=5000,debug=False)
