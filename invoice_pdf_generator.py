"""Invoice PDF Generator - Tkinter, SQLite, ReportLab."""
import csv
import json
import sqlite3
import subprocess
import sys
import tempfile
import webbrowser
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from xml.sax.saxutils import escape

APP_DIR = Path.home() / '.invoice_pdf_generator'
APP_DIR.mkdir(exist_ok=True)
DB = APP_DIR / 'invoices.sqlite3'
CENT = Decimal('0.01')

def money(v):
    return Decimal(str(v)).quantize(CENT, rounding=ROUND_HALF_UP)

def calculate(items, tax, discount):
    subtotal = sum((money(i['quantity']) * money(i['unit_price']) for i in items), Decimal('0'))
    subtotal = money(subtotal)
    discount_value = money(subtotal * money(discount) / 100)
    taxable = subtotal - discount_value
    tax_value = money(taxable * money(tax) / 100)
    return subtotal, discount_value, tax_value, money(taxable + tax_value)

def init_db():
    with sqlite3.connect(DB) as c:
        c.execute('''CREATE TABLE IF NOT EXISTS invoices (id INTEGER PRIMARY KEY AUTOINCREMENT, number TEXT UNIQUE NOT NULL, client TEXT NOT NULL, issue_date TEXT NOT NULL, due_date TEXT NOT NULL, status TEXT NOT NULL, currency TEXT NOT NULL, total TEXT NOT NULL, payload TEXT NOT NULL)''')

def next_number():
    with sqlite3.connect(DB) as c:
        n = c.execute('SELECT COALESCE(MAX(id),0)+1 FROM invoices').fetchone()[0]
    return f'INV-{date.today().year}-{n:05d}'

def build_pdf(data, destination):
    items = data['items']
    subtotal, disc, tax, total = calculate(items, data['tax'], data['discount'])
    doc = SimpleDocTemplate(str(destination), pagesize=A4, rightMargin=18*mm, leftMargin=18*mm, topMargin=19*mm, bottomMargin=20*mm)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name='InvoiceTitleCustom', fontName='Helvetica-Bold', fontSize=26, leading=32, textColor=colors.HexColor('#123b79')))
    styles.add(ParagraphStyle(name='SmallCustom', fontName='Helvetica', fontSize=9, leading=14))
    styles.add(ParagraphStyle(name='RightCustom', fontName='Helvetica', fontSize=9, leading=15, alignment=TA_RIGHT))
    def p(v, sty='SmallCustom'): return Paragraph(escape(str(v)).replace('\n','<br/>'), styles[sty])
    story = [p('INVOICE','InvoiceTitleCustom'), Spacer(1, 10)]
    header = Table([[p(data['company_name'] + '\n' + data['company_address'] + '\n' + data['company_email']), p('Invoice: '+data['number']+'\nIssued: '+data['issue_date']+'\nDue: '+data['due_date']+'\nStatus: '+data['status'],'RightCustom')]], colWidths=[95*mm, 79*mm])
    header.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'TOP'),('BOTTOMPADDING',(0,0),(-1,-1),18)]))
    story += [header, p('BILL TO'), Spacer(1,5), p(data['client_name']+'\n'+data['client_address']+'\n'+data['client_email']), Spacer(1,16)]
    rows = [[p('Description'),p('Qty'),p('Unit Price'),p('Amount')]]
    for item in items:
        amount = money(money(item['quantity'])*money(item['unit_price']))
        rows.append([p(item['description']),p(item['quantity']),p(f"{money(item['unit_price']):,.2f}"),p(f'{amount:,.2f}')])
    table = Table(rows, colWidths=[91*mm,20*mm,31*mm,32*mm], repeatRows=1, hAlign='LEFT')
    table.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#123b79')),('TEXTCOLOR',(0,0),(-1,0),colors.white),('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor('#f1f6fd')]),('VALIGN',(0,0),(-1,-1),'TOP'),('BOTTOMPADDING',(0,0),(-1,-1),9),('TOPPADDING',(0,0),(-1,-1),9),('LINEBELOW',(0,-1),(-1,-1),.5,colors.HexColor('#cbd5e1'))]))
    # Header needs white text inside paragraph rather than only cell text color.
    rows[0] = [Paragraph(escape(x), ParagraphStyle(name='head'+str(i),fontName='Helvetica-Bold',fontSize=9,textColor=colors.white)) for i,x in enumerate(['Description','Qty','Unit Price','Amount'])]
    story += [table,Spacer(1,14)]
    totals = [['Subtotal',f'{subtotal:,.2f}'],[f"Discount ({data['discount']}%)",f'-{disc:,.2f}'],[f"Tax ({data['tax']}%)",f'{tax:,.2f}'],[f"TOTAL ({data['currency']})",f'{total:,.2f}']]
    summary = Table(totals,colWidths=[115*mm,59*mm]);summary.setStyle(TableStyle([('ALIGN',(1,0),(1,-1),'RIGHT'),('FONTNAME',(0,-1),(-1,-1),'Helvetica-Bold'),('FONTSIZE',(0,-1),(-1,-1),13),('BACKGROUND',(0,-1),(-1,-1),colors.HexColor('#e0efff')),('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8)]))
    story += [summary,Spacer(1,18),p('NOTES'),Spacer(1,5),p(data['notes'] or 'Thank you for your business!')]
    doc.build(story)

class App:
    def __init__(self, root):
        self.root=root;root.title('Invoice PDF Generator | Python Automation');root.geometry('1160x780');root.minsize(920,650)
        self.items=[];self.selected_id=None
        self.vars={k:tk.StringVar(value=v) for k,v in {'number':next_number(),'issue_date':str(date.today()),'due_date':str(date.today()+timedelta(days=14)),'currency':'USD','tax':'0','discount':'0','status':'Draft','company_name':'My Company','company_address':'','company_email':'','client_name':'','client_address':'','client_email':'','notes':'Thank you for your business!','description':'','quantity':'1','unit_price':'0.00'}.items()}
        self.make_ui();self.refresh_history();self.update_totals()
    def field(self,parent,label,key,row,col=0,width=25):
        ttk.Label(parent,text=label).grid(row=row*2,column=col,sticky='w',padx=5,pady=(7,0))
        ttk.Entry(parent,textvariable=self.vars[key],width=width).grid(row=row*2+1,column=col,sticky='ew',padx=5,pady=(0,5))
    def make_ui(self):
        style=ttk.Style();style.theme_use('clam');style.configure('Treeview',rowheight=27);style.configure('Title.TLabel',font=('Arial',18,'bold'))
        outer=ttk.Frame(self.root,padding=14);outer.pack(fill='both',expand=True)
        ttk.Label(outer,text='Invoice PDF Generator',style='Title.TLabel').pack(anchor='w')
        ttk.Label(outer,text='Create, save, search, and export professional invoices').pack(anchor='w',pady=(0,10))
        notebook=ttk.Notebook(outer);notebook.pack(fill='both',expand=True)
        editor=ttk.Frame(notebook,padding=10);history=ttk.Frame(notebook,padding=10)
        notebook.add(editor,text='Create / Edit Invoice');notebook.add(history,text='Invoice History')
        details=ttk.LabelFrame(editor,text='Invoice Details',padding=8);details.pack(fill='x')
        for c in range(4):details.columnconfigure(c,weight=1)
        for idx,(label,key) in enumerate([('Invoice #','number'),('Issue date (YYYY-MM-DD)','issue_date'),('Due date (YYYY-MM-DD)','due_date'),('Currency code','currency'),('Tax %','tax'),('Discount %','discount')]):self.field(details,label,key,idx//4,idx%4)
        ttk.Label(details,text='Status').grid(row=2,column=2,sticky='w',padx=5)
        ttk.Combobox(details,textvariable=self.vars['status'],values=['Draft','Sent','Paid','Cancelled'],state='readonly',width=20).grid(row=3,column=2,sticky='ew',padx=5)
        parties=ttk.Frame(editor);parties.pack(fill='x',pady=8)
        for title,keys in [('Your Company',['company_name','company_address','company_email']),('Bill To',['client_name','client_address','client_email'])]:
            f=ttk.LabelFrame(parties,text=title,padding=8);f.pack(side='left',fill='x',expand=True,padx=4)
            f.columnconfigure(0,weight=1)
            for r,key in enumerate(keys):self.field(f,key.replace('_',' ').title(),key,r)
        items=ttk.LabelFrame(editor,text='Invoice Items',padding=8);items.pack(fill='both',expand=True)
        add=ttk.Frame(items);add.pack(fill='x')
        for label,key,w in [('Description','description',42),('Quantity','quantity',10),('Unit price','unit_price',12)]:
            ttk.Label(add,text=label).pack(side='left',padx=4)
            ttk.Entry(add,textvariable=self.vars[key],width=w).pack(side='left',padx=3)
        ttk.Button(add,text='Add Item',command=self.add_item).pack(side='left',padx=6)
        ttk.Button(add,text='Remove Selected',command=self.remove_item).pack(side='left')
        self.tree=ttk.Treeview(items,columns=('desc','qty','price','amount'),show='headings',height=6)
        for k,title,w in [('desc','Description',450),('qty','Qty',70),('price','Unit Price',110),('amount','Amount',120)]:self.tree.heading(k,text=title);self.tree.column(k,width=w,anchor='w' if k=='desc' else 'e')
        self.tree.pack(fill='both',expand=True,pady=6)
        bottom=ttk.Frame(editor);bottom.pack(fill='x',pady=7)
        ttk.Label(bottom,text='Notes').pack(side='left');ttk.Entry(bottom,textvariable=self.vars['notes'],width=48).pack(side='left',padx=8,fill='x',expand=True)
        self.total_label=ttk.Label(bottom,text='Total: 0.00',font=('Arial',14,'bold'));self.total_label.pack(side='right')
        buttons=ttk.Frame(editor);buttons.pack(fill='x')
        for label,fn in [('New Invoice',self.new),('Save Invoice',self.save),('Export PDF',self.export_pdf),('Preview PDF',self.preview)]:ttk.Button(buttons,text=label,command=fn).pack(side='left',padx=5)
        ttk.Label(history,text='Saved Invoices',style='Title.TLabel').pack(anchor='w')
        self.history=ttk.Treeview(history,columns=('id','number','client','issue','status','total'),show='headings')
        for k,title,w in [('id','ID',55),('number','Invoice #',160),('client','Client',250),('issue','Issued',120),('status','Status',100),('total','Total',120)]:self.history.heading(k,text=title);self.history.column(k,width=w)
        self.history.pack(fill='both',expand=True,pady=10)
        hb=ttk.Frame(history);hb.pack(fill='x')
        for label,fn in [('Refresh',self.refresh_history),('Load Selected',self.load),('Delete Selected',self.delete),('Export CSV',self.export_csv)]:ttk.Button(hb,text=label,command=fn).pack(side='left',padx=5)
    def collect(self):
        d={k:v.get().strip() for k,v in self.vars.items() if k not in ('description','quantity','unit_price')};d['items']=self.items.copy()
        if not d['number'] or not d['client_name'] or not d['company_name']:raise ValueError('Invoice number, company name, and client name are required.')
        for k in ('issue_date','due_date'):date.fromisoformat(d[k])
        if date.fromisoformat(d['due_date'])<date.fromisoformat(d['issue_date']):raise ValueError('Due date must not precede issue date.')
        if not d['items']:raise ValueError('Add at least one invoice item.')
        for k in ('tax','discount'):
            v=Decimal(d[k]);
            if not v.is_finite() or not 0<=v<=100:raise ValueError(f'{k} must be between 0 and 100.')
        calculate(d['items'],d['tax'],d['discount'])
        return d
    def add_item(self):
        try:
            desc=self.vars['description'].get().strip();q=Decimal(self.vars['quantity'].get());price=Decimal(self.vars['unit_price'].get())
            if not desc or not q.is_finite() or not price.is_finite() or q<=0 or price<0:raise ValueError('Enter description, positive quantity, and nonnegative price.')
            self.items.append({'description':desc,'quantity':str(q),'unit_price':str(money(price))});self.vars['description'].set('');self.render_items()
        except (ValueError,InvalidOperation) as e:messagebox.showerror('Invalid item',str(e))
    def remove_item(self):
        selected=self.tree.selection()
        if selected:self.items.pop(int(selected[0]));self.render_items()
    def render_items(self):
        self.tree.delete(*self.tree.get_children())
        for i,item in enumerate(self.items):
            amount=money(Decimal(item['quantity'])*Decimal(item['unit_price']))
            self.tree.insert('', 'end',iid=str(i),values=(item['description'],item['quantity'],item['unit_price'],f'{amount:,.2f}'))
        self.update_totals()
    def update_totals(self):
        try:self.total_label.config(text=f"Total: {calculate(self.items,self.vars['tax'].get(),self.vars['discount'].get())[3]:,.2f} {self.vars['currency'].get()}")
        except (InvalidOperation,ValueError):self.total_label.config(text='Total: invalid tax/discount')
    def save(self):
        try:
            d=self.collect();total=calculate(d['items'],d['tax'],d['discount'])[3]
            with sqlite3.connect(DB) as c:
                if self.selected_id:
                    c.execute('UPDATE invoices SET number=?,client=?,issue_date=?,due_date=?,status=?,currency=?,total=?,payload=? WHERE id=?',(d['number'],d['client_name'],d['issue_date'],d['due_date'],d['status'],d['currency'],str(total),json.dumps(d),self.selected_id))
                else:
                    cur=c.execute('INSERT INTO invoices (number,client,issue_date,due_date,status,currency,total,payload) VALUES (?,?,?,?,?,?,?,?)',(d['number'],d['client_name'],d['issue_date'],d['due_date'],d['status'],d['currency'],str(total),json.dumps(d)))
                    self.selected_id=cur.lastrowid
            self.refresh_history();messagebox.showinfo('Saved','Invoice saved successfully.')
        except Exception as e:messagebox.showerror('Cannot save',str(e))
    def export_pdf(self):
        try:
            d=self.collect();path=filedialog.asksaveasfilename(defaultextension='.pdf',filetypes=[('PDF','*.pdf')],initialfile=d['number']+'.pdf')
            if path:build_pdf(d,path);messagebox.showinfo('Exported',f'PDF saved to:\n{path}')
        except Exception as e:messagebox.showerror('PDF error',str(e))
    def preview(self):
        try:
            d=self.collect();p=Path(tempfile.gettempdir())/'invoice_preview_python.pdf';build_pdf(d,p);webbrowser.open(p.as_uri())
        except Exception as e:messagebox.showerror('Preview error',str(e))
    def new(self):
        self.selected_id=None;self.items=[];self.vars['number'].set(next_number());self.vars['client_name'].set('');self.vars['client_address'].set('');self.vars['client_email'].set('');self.vars['status'].set('Draft');self.render_items()
    def refresh_history(self):
        self.history.delete(*self.history.get_children())
        with sqlite3.connect(DB) as c:
            for row in c.execute('SELECT id,number,client,issue_date,status,total,currency FROM invoices ORDER BY id DESC'):
                self.history.insert('','end',iid=str(row[0]),values=(row[0],row[1],row[2],row[3],row[4],f'{row[5]} {row[6]}'))
    def chosen_id(self):
        selection=self.history.selection();return int(selection[0]) if selection else None
    def load(self):
        id_=self.chosen_id()
        if not id_:return
        with sqlite3.connect(DB) as c:row=c.execute('SELECT payload FROM invoices WHERE id=?',(id_,)).fetchone()
        if row:
            d=json.loads(row[0]);self.selected_id=id_;self.items=d.pop('items')
            for k,v in d.items():
                if k in self.vars:self.vars[k].set(v)
            self.render_items();messagebox.showinfo('Loaded','Invoice loaded. Switch to Create / Edit Invoice tab.')
    def delete(self):
        id_=self.chosen_id()
        if id_ and messagebox.askyesno('Delete invoice','Delete this saved invoice permanently?'):
            with sqlite3.connect(DB) as c:c.execute('DELETE FROM invoices WHERE id=?',(id_,))
            if self.selected_id==id_:self.new()
            self.refresh_history()
    def export_csv(self):
        path=filedialog.asksaveasfilename(defaultextension='.csv',filetypes=[('CSV','*.csv')])
        if not path:return
        with sqlite3.connect(DB) as c:rows=c.execute('SELECT number,client,issue_date,due_date,status,currency,total FROM invoices ORDER BY id').fetchall()
        with open(path,'w',newline='',encoding='utf-8-sig') as f:
            w=csv.writer(f);w.writerow(['Invoice','Client','Issued','Due','Status','Currency','Total']);w.writerows(rows)
        messagebox.showinfo('Exported',f'CSV saved to:\n{path}')

if __name__=='__main__':
    init_db();root=tk.Tk();App(root);root.mainloop()
