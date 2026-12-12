"""Excel Bot: local command-driven dataset entry for Windows desktop Excel."""
import ast
import csv
import io
import math
import operator
import re
import statistics
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from pathlib import Path

OPS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul,
       ast.Div: operator.truediv, ast.FloorDiv: operator.floordiv,
       ast.Mod: operator.mod, ast.Pow: operator.pow}
FUNCTIONS = {'sum': lambda *x: sum(x), 'average': lambda *x: statistics.mean(x),
             'mean': lambda *x: statistics.mean(x), 'min': min, 'max': max,
             'round': round, 'abs': abs, 'sqrt': math.sqrt, 'median': lambda *x: statistics.median(x),
             'count': lambda *x: len(x), 'stdev': lambda *x: statistics.stdev(x),
             'percent': lambda a,b: 100*a/b}
CELL = re.compile(r'^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$')
NUM = re.compile(r'^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$')


def calculate(expr):
    if len(expr) > 500: raise ValueError('Calculation too long (500 characters max).')
    expr = expr.replace('^','**')
    tree = ast.parse(expr, mode='eval')
    if sum(1 for _ in ast.walk(tree)) > 150: raise ValueError('Calculation too complex.')
    def visit(n):
        if isinstance(n, ast.Constant) and type(n.value) in (int, float): v = n.value
        elif isinstance(n, ast.Name) and n.id in ('pi','e'): v = getattr(math,n.id)
        elif isinstance(n, ast.UnaryOp) and type(n.op) in (ast.UAdd,ast.USub):
            v = visit(n.operand) * (-1 if isinstance(n.op,ast.USub) else 1)
        elif isinstance(n, ast.BinOp) and type(n.op) in OPS:
            a,b = visit(n.left),visit(n.right)
            if isinstance(n.op, ast.Pow) and (abs(b)>100 or (abs(a)>1e10 and b>10)): raise ValueError('Power too large.')
            v = OPS[type(n.op)](a,b)
        elif isinstance(n, ast.Call) and isinstance(n.func,ast.Name) and n.func.id.lower() in FUNCTIONS and not n.keywords:
            v = FUNCTIONS[n.func.id.lower()](*(visit(a) for a in n.args))
        else: raise ValueError('Use numbers, arithmetic, and supported mathematical functions only.')
        if type(v) not in (int,float) or not math.isfinite(v) or abs(v)>1e100: raise ValueError('Result outside supported numeric range.')
        return v
    return visit(tree.body)


def cell_coords(addr):
    m=CELL.fullmatch(addr.strip())
    if not m: raise ValueError('Enter an Excel cell such as A1 or C12.')
    col=0
    for c in m[1].upper(): col=col*26+ord(c)-64
    row=int(m[2])
    if col>16384 or row>1048576: raise ValueError('Cell exceeds Excel worksheet limits.')
    return row,col


def range_coords(addr):
    parts=addr.split(':')
    if len(parts)>2: raise ValueError('Use a single cell or a rectangular range.')
    r,c=cell_coords(parts[0]); r2,c2=cell_coords(parts[-1])
    if r2<r or c2<c: raise ValueError('Range must run top-left to bottom-right.')
    return r,c,r2,c2


def parse_dataset(raw, delimiter='Auto'):
    if not raw.strip(): raise ValueError('Paste or import a dataset first.')
    if len(raw)>5_000_000: raise ValueError('Dataset exceeds the 5 MB text limit.')
    sep={'Tab':'\t','Comma':',','Semicolon':';','Pipe':'|'}.get(delimiter)
    if sep is None:
        # TSV is the normal clipboard format from Excel.
        try: sep=csv.Sniffer().sniff(raw[:8192],delimiters='\t,;|').delimiter
        except csv.Error: sep='\t' if '\t' in raw else ','
    rows=list(csv.reader(io.StringIO(raw,newline=''),delimiter=sep,strict=True))
    while rows and not any(rows[-1]): rows.pop()
    if not rows: raise ValueError('Dataset is empty.')
    width=max(map(len,rows))
    if width*len(rows)>250000: raise ValueError('Maximum 250,000 cells per dataset.')
    return [row+['']*(width-len(row)) for row in rows]


def typed_value(raw, convert=True):
    if raw=='': return None
    s=raw.strip()
    if convert and NUM.fullmatch(s):
        digits=s.lstrip('+-')
        # Preserve leading-zero IDs and >15-digit identifiers as text.
        if not re.match(r'^0\d',digits) and not (digits.isdigit() and len(digits)>15):
            try:
                value=int(s) if re.fullmatch(r'[+-]?\d+',s) else float(s)
                if math.isfinite(value): return value
            except (ValueError,OverflowError): pass
    # Excel's apostrophe prefix makes pasted strings literal, not executable formulas.
    # Also protects leading zeros, long IDs, date-like text and apostrophes.
    return "'"+raw


def parse_command(command):
    command=command.strip()
    if not command: raise ValueError('Enter a command.')
    m=re.fullmatch(r'(?is)calc(?:ulate)?\s+(.+)',command)
    if m: return ('calc', calculate(m[1]))
    m=re.fullmatch(r'(?is)(set|formula|fill)\s+([^\s=]+)(?:\s*=\s*|\s+)(.+)',command)
    if m:
        kind,addr,value=m[1].lower(),m[2],m[3].strip()
        r,c,r2,c2=range_coords(addr)
        if kind!='fill' and (r,c)!=(r2,c2): raise ValueError('SET and FORMULA require a single cell.')
        if kind=='set':
            if value.startswith('='): value=value[1:].lstrip()
            if value.startswith('"') and value.endswith('"'): value=value[1:-1]
            return ('set',addr,typed_value(value))
        value='='+value.lstrip('=').lstrip()
        if kind=='fill' and c!=c2: raise ValueError('FILL supports one column, e.g. D2:D10.')
        # Formula commands are explicitly authorized, but external links and DDE are blocked.
        if re.search(r'\[|\]|\||\b(?:WEBSERVICE|RTD|HYPERLINK|IMAGE|STOCKHISTORY|CALL|REGISTER\.ID|IMPORTDATA|PY)\s*\(',value,re.I):
            raise ValueError('External links and external-data functions are disabled.')
        return (kind,addr,value)
    m=re.fullmatch(r'(?is)clear\s+(\S+)',command)
    if m: range_coords(m[1]); return ('clear',m[1])
    m=re.fullmatch(r'(?is)go\s+(\S+)',command)
    if m: cell_coords(m[1]); return ('go',m[1])
    return ('calc',calculate(command))


_excel_app = None

def get_excel(create=False):
    global _excel_app
    try: import win32com.client as win32
    except ImportError as e: raise RuntimeError('Install pywin32 first: python -m pip install pywin32 (Windows only).') from e
    try: app=win32.GetActiveObject('Excel.Application')
    except Exception:
        app = _excel_app
        if app is not None:
            try: _ = app.Workbooks.Count
            except Exception: app = None
        if app is None:
            if not create: raise RuntimeError('Open Microsoft Excel and a workbook first, or click Open Excel.')
            app=win32.Dispatch('Excel.Application')
    app.Visible=True
    if app.Workbooks.Count==0:
        if not create: raise RuntimeError('Open or create an Excel workbook first.')
        app.Workbooks.Add()
    _excel_app=app
    return app


def active_sheet(app):
    sheet=app.ActiveSheet
    if sheet is None or sheet.Type!= -4167: raise RuntimeError('Select a normal worksheet in Excel.')
    return sheet


class ExcelBot(tk.Tk):
    def __init__(self):
        super().__init__(); self.title('Excel Bot | Data entry & mathematics'); self.geometry('1000x740'); self.minsize(760,600)
        self.delimiter=tk.StringVar(value='Auto'); self.start=tk.StringVar(value='A1'); self.convert=tk.BooleanVar(value=True)
        self.command=tk.StringVar(); self.status=tk.StringVar(value='Ready • Commands and preview work without Excel.'); self.result=tk.StringVar(value='—')
        style=ttk.Style(self); style.configure('Title.TLabel',font=('Segoe UI',19,'bold')); style.configure('Result.TLabel',font=('Segoe UI',16,'bold'))
        frame=ttk.Frame(self,padding=16); frame.pack(fill='both',expand=True)
        ttk.Label(frame,text='EXCEL BOT',style='Title.TLabel').pack(anchor='w')
        ttk.Label(frame,text='Mathematical operations, structured data entry and native Excel formulas').pack(anchor='w',pady=(0,12))
        top=ttk.Frame(frame); top.pack(fill='x'); ttk.Button(top,text='Open Excel',command=self.open_excel).pack(side='left'); ttk.Button(top,text='Check active workbook',command=self.check_excel).pack(side='left',padx=6); ttk.Button(top,text='Save workbook as…',command=self.save_excel).pack(side='left')
        cmd=ttk.LabelFrame(frame,text='Command console',padding=10); cmd.pack(fill='x',pady=10)
        line=ttk.Frame(cmd); line.pack(fill='x'); ent=ttk.Entry(line,textvariable=self.command); ent.pack(side='left',fill='x',expand=True); ent.bind('<Return>',lambda e:self.run_command()); ttk.Button(line,text='Run',command=self.run_command).pack(side='left',padx=(8,0))
        ttk.Label(cmd,text='Try: calc average(12, 18, 24)   |   set A2 150   |   formula C2 = A2*B2   |   fill C2:C10 = A2*B2',wraplength=850).pack(anchor='w',pady=5)
        ttk.Label(cmd,textvariable=self.result,style='Result.TLabel').pack(anchor='w')
        data=ttk.LabelFrame(frame,text='Dataset entry',padding=10); data.pack(fill='both',expand=True)
        controls=ttk.Frame(data); controls.pack(fill='x'); ttk.Button(controls,text='Import CSV / TSV',command=self.import_data).pack(side='left'); ttk.Button(controls,text='Load example',command=self.example).pack(side='left',padx=5); ttk.Button(controls,text='Preview',command=self.preview).pack(side='left'); ttk.Label(controls,text='Delimiter:').pack(side='left',padx=(12,4)); ttk.Combobox(controls,textvariable=self.delimiter,values=['Auto','Tab','Comma','Semicolon','Pipe'],state='readonly',width=10).pack(side='left')
        self.editor=tk.Text(data,height=7,wrap='none',undo=True,font=('Consolas',10)); self.editor.pack(fill='both',expand=True,pady=8)
        dest=ttk.Frame(data); dest.pack(fill='x'); ttk.Label(dest,text='Start cell:').pack(side='left'); ttk.Entry(dest,textvariable=self.start,width=9).pack(side='left',padx=5); ttk.Checkbutton(dest,text='Convert ordinary numbers',variable=self.convert).pack(side='left',padx=8); ttk.Button(dest,text='Write to active Excel sheet',command=self.write_dataset).pack(side='right')
        self.preview_label=ttk.Label(data,text='Preview (first 20 rows / 12 columns)'); self.preview_label.pack(anchor='w',pady=(8,3))
        holder=ttk.Frame(data); holder.pack(fill='both',expand=True); self.tree=ttk.Treeview(holder,show='headings',height=6); sy=ttk.Scrollbar(holder,orient='vertical',command=self.tree.yview); sx=ttk.Scrollbar(holder,orient='horizontal',command=self.tree.xview); self.tree.configure(yscrollcommand=sy.set,xscrollcommand=sx.set); self.tree.grid(row=0,column=0,sticky='nsew'); sy.grid(row=0,column=1,sticky='ns'); sx.grid(row=1,column=0,sticky='ew'); holder.columnconfigure(0,weight=1); holder.rowconfigure(0,weight=1)
        ttk.Label(frame,textvariable=self.status,wraplength=900).pack(anchor='w',pady=(9,0))
        ent.focus_set()
    def error(self,e): self.status.set(str(e)); messagebox.showerror('Excel Bot',str(e),parent=self)
    def open_excel(self):
        try: self.status.set('Connected to '+get_excel(True).ActiveWorkbook.Name)
        except Exception as e: self.error(e)
    def check_excel(self):
        try:
            app=get_excel(); self.status.set(f'Active: {app.ActiveWorkbook.Name} / {active_sheet(app).Name}')
        except Exception as e: self.error(e)
    def save_excel(self):
        try:
            app=get_excel(); book=app.ActiveWorkbook
            path=filedialog.asksaveasfilename(defaultextension='.xlsx',filetypes=[('Excel workbook','*.xlsx')],parent=self)
            if not path:return
            if Path(path).exists(): raise ValueError('Choose a new filename to avoid overwriting an existing file.')
            if book.FileFormat==52: raise ValueError('Macro-enabled workbook: save manually in Excel as .xlsm to preserve macros.')
            book.SaveAs(str(Path(path).resolve()),51); self.status.set('Saved '+path)
        except Exception as e: self.error(e)
    def run_command(self):
        try:
            cmd=parse_command(self.command.get()); kind=cmd[0]
            if kind=='calc': self.result.set(str(cmd[1])); self.status.set('Calculation completed locally.'); return
            app=get_excel(); sheet=active_sheet(app); address=cmd[1]; target=sheet.Range(address)
            if kind=='go': target.Select(); self.status.set('Selected '+address); return
            if not messagebox.askyesno('Confirm Excel change',f'{kind.upper()} {address}\nWorkbook: {app.ActiveWorkbook.Name}\nSheet: {sheet.Name}\nExisting contents may be replaced. Continue?',parent=self): return
            if kind=='set': target.Value2=cmd[2]
            elif kind=='formula': target.Formula=cmd[2]
            elif kind=='fill': target.Cells(1,1).Formula=cmd[2]; target.FillDown()
            elif kind=='clear': target.ClearContents()
            self.result.set('Done: '+address); self.status.set(f'{kind.upper()} completed in {sheet.Name}!{address}. Save when ready.')
        except Exception as e: self.error(e)
    def import_data(self):
        try:
            path=filedialog.askopenfilename(filetypes=[('Delimited text','*.csv *.tsv *.txt'),('All files','*.*')],parent=self)
            if not path:return
            if Path(path).stat().st_size>5_000_000: raise ValueError('File exceeds 5 MB.')
            content=Path(path).read_text(encoding='utf-8-sig'); self.editor.delete('1.0','end'); self.editor.insert('1.0',content); self.delimiter.set('Tab' if Path(path).suffix.lower()=='.tsv' else 'Auto'); self.preview()
        except Exception as e: self.error(e)
    def example(self):
        self.editor.delete('1.0','end'); self.editor.insert('1.0','Product,Quantity,Unit Price\nLaptop,2,45000\nMouse,10,1200\nKeyboard,5,2500\nMonitor,3,18000'); self.delimiter.set('Comma'); self.preview()
    def rows(self): return parse_dataset(self.editor.get('1.0','end-1c'),self.delimiter.get())
    def preview(self):
        try:
            rows=self.rows(); width=len(rows[0]); columns=[str(i+1) for i in range(min(width,12))]; self.tree.delete(*self.tree.get_children()); self.tree['columns']=columns
            for c in columns:self.tree.heading(c,text='Column '+c); self.tree.column(c,width=120,stretch=True)
            for row in rows[:20]:self.tree.insert('','end',values=row[:12])
            self.preview_label.config(text=f'{len(rows):,} rows × {width:,} columns • preview first 20 rows / 12 columns'); self.status.set('Dataset parsed successfully.')
        except Exception as e: self.error(e)
    def write_dataset(self):
        try:
            rows=self.rows(); r,c=cell_coords(self.start.get()); h,w=len(rows),len(rows[0]);
            if r+h-1>1048576 or c+w-1>16384: raise ValueError('Dataset exceeds worksheet bounds.')
            values=tuple(tuple(typed_value(v,self.convert.get()) for v in row) for row in rows)
            app=get_excel(); sheet=active_sheet(app); dest=sheet.Range(sheet.Cells(r,c),sheet.Cells(r+h-1,c+w-1))
            if not messagebox.askyesno('Confirm dataset entry',f'Write {h:,} rows × {w:,} columns to {app.ActiveWorkbook.Name} / {sheet.Name}!{dest.Address}?\nExisting cells in this range may be replaced.',parent=self):return
            dest.Value2=values[0][0] if h==w==1 else values
            self.status.set(f'Wrote {h:,} rows × {w:,} columns to {sheet.Name}!{dest.Address}. Save when ready.')
        except Exception as e: self.error(e)

if __name__=='__main__': ExcelBot().mainloop()
