import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import sys, sqlite3, datetime
from openpyxl import load_workbook, Workbook

BASE = Path(sys.executable if getattr(sys,"frozen",False) else __file__).resolve().parent
DATA = BASE / "data"
DATA.mkdir(exist_ok=True)
DB = DATA / "PO_Database.db"
def connect():
    c=sqlite3.connect(DB, timeout=15)
    c.execute("""CREATE TABLE IF NOT EXISTS orders (
        period TEXT NOT NULL, seq INTEGER NOT NULL, created TEXT NOT NULL,
        supplier_id TEXT NOT NULL, supplier TEXT NOT NULL, code TEXT UNIQUE NOT NULL,
        PRIMARY KEY(period,seq))""")
    c.commit()
    return c

def generate(sid,name):
    now=datetime.datetime.now()
    period=now.strftime("%y%m")
    with connect() as c:
        c.execute("BEGIN IMMEDIATE")
        seq=c.execute("SELECT COALESCE(MAX(seq),0)+1 FROM orders WHERE period=?",(period,)).fetchone()[0]
        if seq>999: raise ValueError("Monthly limit reached (999).")
        code=f"PO-{sid}-{period}{seq:03d}"
        c.execute("INSERT INTO orders VALUES (?,?,?,?,?,?)",(period,seq,now.isoformat(timespec="seconds"),sid,name,code))
    return code

def read_suppliers(path):
    w=load_workbook(path,read_only=True,data_only=True)
    try:
        s=w["Suppliers"] if "Suppliers" in w.sheetnames else w.active
        result={}
        for i,row in enumerate(s.iter_rows(min_col=1,max_col=2,values_only=True),1):
            a,b=row
            if a is None and b is None: continue
            if i==1 and str(a).strip().lower() in ("supplier id","id"): continue
            sid=str(a).strip()
            if not sid.isascii() or not sid.isdigit() or b is None or not str(b).strip() or sid in result:
                raise ValueError(f"Invalid or duplicate supplier at row {i}")
            result[sid]=str(b).strip()
        return sorted(result.items(),key=lambda x:x[1].casefold())
    finally: w.close()

def records():
    with connect() as c:
        return c.execute("SELECT created,supplier_id,supplier,code FROM orders ORDER BY period DESC,seq DESC").fetchall()

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PO Generator | Procurement Management")
        self.geometry("900x620"); self.minsize(680,480)
        self.configure(bg="#edf2f7")
        style=ttk.Style(self); style.theme_use("clam")
        style.configure("TButton",padding=8)
        style.configure("Treeview",rowheight=27)
        self.masterfile=DATA/"Supplier_Master.xlsx"
        self.suppliers=[]; self.filtered=[]
        self.search=tk.StringVar(); self.selection=tk.StringVar(); self.code=tk.StringVar(); self.sid=tk.StringVar(); self.status=tk.StringVar()
        header=tk.Frame(self,bg="#18334d",padx=24,pady=18); header.pack(fill="x")
        tk.Label(header,text="PURCHASE ORDER GENERATOR",font=("Segoe UI",19,"bold"),fg="white",bg="#18334d").pack(anchor="w")
        tk.Label(header,text="Supplier master • Monthly sequence • Local history",fg="#c9d9e8",bg="#18334d").pack(anchor="w")
        body=ttk.Frame(self,padding=20); body.pack(fill="both",expand=True)
        bar=ttk.Frame(body); bar.pack(fill="x")
        ttk.Button(bar,text="Select Excel",command=self.browse).pack(side="left")
        ttk.Button(bar,text="Reload suppliers",command=self.load).pack(side="left",padx=6)
        ttk.Label(bar,textvariable=self.status).pack(side="left",padx=8)
        ttk.Label(body,text="Search supplier by name or ID").pack(anchor="w",pady=(12,2))
        ttk.Entry(body,textvariable=self.search).pack(fill="x")
        self.combo=ttk.Combobox(body,textvariable=self.selection,state="readonly"); self.combo.pack(fill="x",pady=6)
        self.combo.bind("<<ComboboxSelected>>",lambda e:self.update_id())
        self.search.trace_add("write",lambda *a:self.filter())
        ttk.Label(body,textvariable=self.sid).pack(anchor="w")
        ttk.Button(body,text="Generate PO Code",command=self.create).pack(fill="x",pady=8)
        result=ttk.Frame(body); result.pack(fill="x",pady=4)
        ttk.Entry(result,textvariable=self.code,state="readonly",font=("Segoe UI",18,"bold")).pack(side="left",fill="x",expand=True)
        ttk.Button(result,text="Copy",command=self.copy).pack(side="left",padx=6)
        bar=ttk.Frame(body); bar.pack(fill="x",pady=8)
        ttk.Label(bar,text="Purchase Order History",font=("Segoe UI",12,"bold")).pack(side="left")
        ttk.Button(bar,text="Export Excel",command=self.export).pack(side="right")
        frame=ttk.Frame(body); frame.pack(fill="both",expand=True)
        self.tree=ttk.Treeview(frame,columns=("date","id","name","code"),show="headings")
        for key,title,width in zip(("date","id","name","code"),("Created","Supplier ID","Supplier","PO Code"),(155,100,220,210)):
            self.tree.heading(key,text=title); self.tree.column(key,width=width)
        scroll=ttk.Scrollbar(frame,command=self.tree.yview); self.tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right",fill="y"); self.tree.pack(fill="both",expand=True)
        self.load(); self.refresh()
    def browse(self):
        path=filedialog.askopenfilename(filetypes=[("Excel workbook","*.xlsx")])
        if path: self.masterfile=Path(path); self.load()
    def load(self):
        try:
            self.suppliers=read_suppliers(self.masterfile); self.status.set(f"{len(self.suppliers)} suppliers loaded")
        except Exception as e:
            self.suppliers=[]; self.status.set("Supplier file unavailable"); messagebox.showerror("Error",str(e))
        self.filter()
    def filter(self):
        q=self.search.get().casefold().strip()
        self.filtered=[(a,b) for a,b in self.suppliers if q in (a+" "+b).casefold()]
        self.combo["values"]=[f"{b} ({a})" for a,b in self.filtered]
        if self.filtered:self.combo.current(0)
        else:self.selection.set("")
        self.update_id()
    def update_id(self):
        i=self.combo.current()
        self.sid.set("Supplier ID: "+(self.filtered[i][0] if i>=0 else "—"))
    def create(self):
        i=self.combo.current()
        if i<0:return
        try:
            self.code.set(generate(*self.filtered[i])); self.refresh()
        except Exception as e:messagebox.showerror("Error",str(e))
    def copy(self):
        if self.code.get():self.clipboard_clear();self.clipboard_append(self.code.get())
    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for r in records():self.tree.insert("","end",values=r)
    def export(self):
        path=filedialog.asksaveasfilename(initialdir=DATA,initialfile="PO_History.xlsx",defaultextension=".xlsx",filetypes=[("Excel","*.xlsx")])
        if not path:return
        try:
            w=Workbook();s=w.active;s.title="History";s.append(["Created","Supplier ID","Supplier Name","PO Code"])
            for r in records():s.append(r)
            for col,width in zip("ABCD",(25,16,40,30)):s.column_dimensions[col].width=width
            s.freeze_panes="A2";s.auto_filter.ref=s.dimensions;w.save(path)
            messagebox.showinfo("Export","History exported successfully.")
        except Exception as e:messagebox.showerror("Error",str(e))
if __name__=="__main__": App().mainloop()
