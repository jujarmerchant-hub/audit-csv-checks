"""Office Desk: local file tools, with a Windows-friendly graphical interface."""
import json
import os
import queue
import sys
import threading
import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

# Source checkout paths; PyInstaller bundles these modules into the portable app.
ROOT = Path(__file__).resolve().parent.parent
for folder in ('src', 'spreadsheet-tools', 'pdf-tools', 'office-survival-kit'):
    sys.path.insert(0, str(ROOT / folder))

# A field is (parameter, plain-English label, type, default).
def field(key, label, kind, default=''):
    return (key, label, kind, default)


def get_tools():
    from audit_csv_checks import checks as audit
    from excel_tools import core as excel
    import pdf_tools as pdf
    import office_tools as office
    x = lambda k, l: field(k, l, 'xlsx')
    p = lambda k, l: field(k, l, 'pdf')
    c = lambda k, l: field(k, l, 'csv')
    t = lambda k, l, d='': field(k, l, 'text', d)
    o = lambda ext: field('output', 'Save a new file', 'out:' + ext)
    sheet = t('sheet', 'Worksheet name (blank = first sheet)')
    return [
        ('Excel', 'Merge Excel files', 'Combine matching, values-only worksheets. A source-file column is added.', excel.merge, [field('inputs','Choose two or more Excel files','multi:xlsx'),sheet,o('xlsx')]),
        ('Excel', 'Split Excel by category', 'Create a worksheet for each category, plus a summary.', excel.split, [x('source','Choose Excel file'),t('column','Category column header'),sheet,o('xlsx')]),
        ('Excel', 'Compare Excel files', 'Find new, missing and changed records by unique ID.', excel.compare, [x('left','Original Excel file'),x('right','Revised Excel file'),t('column','Unique ID column header'),sheet,o('xlsx')]),
        ('Excel', 'Clean Excel data', 'Trim text and remove blank rows. Duplicate removal is optional.', excel.clean, [x('source','Choose Excel file'),sheet,field('deduplicate','Remove exact duplicate rows','bool'),o('xlsx')]),
        ('Excel', 'Workbook inventory', 'List sheets, hidden tabs, formulas and errors without evaluating formulas.', excel.inventory, [field('inputs','Choose Excel files','multi:xlsx'),o('xlsx')]),
        ('PDF', 'Merge PDFs', 'Combine ordinary PDFs in the selected order. No encrypted or interactive forms.', pdf.merge, [field('inputs','Choose two or more PDFs','multi:pdf'),o('pdf')]),
        ('PDF', 'Extract / reorder pages', 'Use page numbers or ranges, e.g. 3,1-2. Output follows your order.', pdf.extract, [p('source','Choose PDF'),t('pages','Pages to extract','1'),o('pdf')]),
        ('PDF', 'Rotate pages', 'Rotate selected pages clockwise by 90, 180 or 270 degrees.', pdf.rotate, [p('source','Choose PDF'),t('pages','Page numbers or ranges','1'),field('degrees','Degrees clockwise','int','90'),o('pdf')]),
        ('PDF', 'Export PDF text', 'Extract embedded text only. Scanned pages require OCR, which is not included.', pdf.text_export, [p('source','Choose PDF'),o('txt')]),
        ('PDF', 'Fill PDF form', 'Fill existing simple AcroForm text fields; no signatures, scanned forms or checkboxes.', pdf.fill_form, [p('source','Choose fillable PDF'),field('values','Enter form field values','form'),o('pdf')]),
        ('Audit & money', 'Check journal entries', 'CSV headers: entry_id,line_id,account,debit,credit. Findings are not audit assurance.', audit.journal, [c('path','Choose journal CSV')]),
        ('Audit & money', 'Check trial balance', 'CSV headers: account,debit,credit. One row per account.', audit.trial_balance, [c('path','Choose trial balance CSV')]),
        ('Audit & money', 'Reconcile transactions', 'CSV headers: transaction_id,amount. Match unique IDs exactly.', audit.reconcile, [c('left','First CSV'),c('right','Second CSV')]),
        ('Audit & money', 'Trust Me, It Ties', 'CSV headers: id,amount. Show rounding differences, unmatched IDs and mismatches.', office.trust_me, [c('left','First CSV'),c('right','Second CSV'),t('tolerance','Amount tolerance','0.01')]),
        ('Audit & money', 'Ctrl Alt Audit', 'CSV requires unique id column. Sample count is per group, not total if grouped.', office.ctrl_alt_audit, [c('path','Population CSV'),field('size','Sample count per group','int','1'),field('seed','Repeatable random seed','int','42'),t('strata','Group column (optional)')]),
        ('Audit & money', 'Where Did My Money Go?', 'CSV headers: date,merchant,category,amount. Positive amounts are spending.', office.money_go, [c('path','Expenses CSV')]),
        ('Office survival', 'Excelorcist', 'Flag hidden sheets, formula-reference risks, errors and numeric constants.', office.excelorcist, [x('path','Choose Excel file')]),
        ('Office survival', 'Final Final V7', 'Find byte-identical files and version-like names. Never deletes files.', office.final_final, [field('folder','Choose folder to inspect','folder')]),
        ('Office survival', 'PDF Frankenstein', 'Make a document pack with cover, bookmarks and eligible page numbers. Review page overlays.', office.pdf_frankenstein, [field('inputs','Choose up to 20 PDFs','multi:pdf'),o('pdf')]),
        ('Office survival', 'Spreadsheet Crime Scene', 'Compare cell values and formula text by position across workbook versions.', office.crime_scene, [x('left','Original Excel file'),x('right','Revised Excel file')]),
        ('Office survival', 'Corporate Translator', 'Replace common jargon using a small editable dictionary in the source.', office.corporate_translator, [field('text','Paste text to simplify','long')]),
        ('Office survival', 'The Attachment Police', 'Check draft wording and manually listed attachments/recipients. Does not send email.', office.attachment_police, [field('body','Paste email draft','long'),field('attachments','Attachment names (one per line)','lines'),field('recipients','Recipient addresses (one per line)','lines')]),
        ('Office survival', 'Deadline Denial', 'CSV headers: task,due,hours,status. Estimates capacity using calendar days.', office.deadline_denial, [c('path','Task CSV'),t('as_of','As-of date (YYYY-MM-DD)',date.today().isoformat()),t('hours_per_day','Available hours per day','8')]),
        ('Office survival', 'Reply All Survivor', 'Choose an exported JSON array of messages with body and recipients. No email connection.', office.reply_all_survivor, [field('path','Choose message JSON','json'),field('limit','Recipient warning threshold','int','10')]),
    ]


def convert(key, kind, value):
    if kind == 'int':
        return int(value)
    if kind == 'lines':
        return [v.strip() for v in value.splitlines() if v.strip()]
    if key in ('sheet', 'strata'):
        return value.strip() or None
    if kind == 'bool':
        return bool(value)
    if kind.startswith('multi:') or kind == 'form':
        if not value:
            raise ValueError('Select files or enter form values first.')
        return value
    if not value.strip():
        raise ValueError('Please complete the required fields.')
    return value


def report_text(value):
    if isinstance(value, Path):
        return 'Saved new file:\n' + str(value)
    if isinstance(value, str):
        return value
    def render(v, level=0):
        pad = '  ' * level
        if isinstance(v, dict):
            if not v:
                return [pad + 'No entries']
            lines = []
            for key, item in v.items():
                label = str(key).replace('_', ' ').capitalize()
                if isinstance(item, (dict, list, tuple)):
                    lines.append(pad + label + ':')
                    lines.extend(render(item, level + 1))
                else:
                    lines.append(pad + label + ': ' + str(item))
            return lines
        if isinstance(v, (list, tuple)):
            if not v:
                return [pad + 'No entries']
            if all(not isinstance(x, (dict, list, tuple)) for x in v):
                return [pad + ' | '.join(str(x) for x in v)]
            lines = []
            for i, item in enumerate(v, 1):
                lines.append(pad + str(i) + '.')
                lines.extend(render(item, level + 1))
            return lines
        return [pad + str(v)]
    return '\n'.join(render(value))


class App:
    def __init__(self, root):
        self.root = root
        self.tools = get_tools()
        self.busy = False
        self.result = queue.Queue()
        self.controls = []
        self.current = None
        root.title('Office Desk | Free local tools')
        root.geometry('1100x780')
        root.minsize(800, 600)
        root.configure(background='#eef2f4')
        root.protocol('WM_DELETE_WINDOW', self.close)
        style = ttk.Style(root)
        style.theme_use('clam')
        style.configure('.', font=('Segoe UI', 10), background='#eef2f4', foreground='#223342')
        style.configure('Title.TLabel', font=('Segoe UI', 24, 'bold'), foreground='#173d43')
        style.configure('Heading.TLabel', font=('Segoe UI', 16, 'bold'), foreground='#173d43')
        style.configure('TButton', padding=(12, 7))
        style.configure('Primary.TButton', background='#176458', foreground='white', padding=(16, 9))
        style.map('Primary.TButton', background=[('disabled','#9ba9a7'),('active','#114d44')], foreground=[('disabled','#ffffff')])
        style.configure('Treeview', rowheight=31, fieldbackground='#ffffff', background='#ffffff', borderwidth=0)
        style.map('Treeview', background=[('selected','#d7e9e4')], foreground=[('selected','#123d35')])
        style.configure('TEntry', padding=6)
        top = ttk.Frame(root, padding=16)
        top.pack(fill='x')
        ttk.Label(top, text='Office Desk', style='Title.TLabel').pack(anchor='w')
        ttk.Label(top, text='Excel, PDFs and everyday office work. All on your computer.').pack(anchor='w', pady=(3,0))
        body = ttk.Panedwindow(root, orient='horizontal')
        body.pack(fill='both', expand=True, padx=16, pady=(0, 8))
        nav = ttk.Frame(body, padding=8)
        body.add(nav, weight=1)
        ttk.Label(nav, text='Find a tool', style='Heading.TLabel').pack(anchor='w', pady=(0,7))
        self.search = tk.StringVar()
        self.search_entry = ttk.Entry(nav, textvariable=self.search)
        self.search_entry.pack(fill='x', pady=(0,5))
        self.search_entry.bind('<Escape>', lambda e:self.search.set(''))
        ttk.Label(nav, text='Search by task or name. Esc clears.').pack(anchor='w', pady=(0,8))
        tree_frame = ttk.Frame(nav)
        tree_frame.pack(fill='both', expand=True)
        self.tree = ttk.Treeview(tree_frame, show='tree', selectmode='browse', height=25)
        scrollbar = ttk.Scrollbar(tree_frame, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        self.populate_tools()
        self.search.trace_add('write', lambda *_: self.populate_tools())
        self.tree.bind('<<TreeviewSelect>>', self.select)
        root.bind('<Control-f>', lambda e:self.search_entry.focus_set())
        right = ttk.Frame(body, padding=12)
        body.add(right, weight=3)
        self.title = ttk.Label(right, text='Start here', style='Heading.TLabel')
        self.title.pack(anchor='w')
        self.description = ttk.Label(right, text='Select a tool on the left. Start with a small test file.', wraplength=480)
        self.description.pack(anchor='w', fill='x', pady=(4, 12))
        ttk.Label(right, text='1  Choose inputs and options').pack(anchor='w', pady=(0,6))
        form_area = ttk.Frame(right)
        form_area.pack(fill='both', expand=True)
        form_canvas = tk.Canvas(form_area, height=220, highlightthickness=0, background='#eef2f4')
        form_scroll = ttk.Scrollbar(form_area, orient='vertical', command=form_canvas.yview)
        form_canvas.configure(yscrollcommand=form_scroll.set)
        form_scroll.pack(side='right', fill='y')
        form_canvas.pack(side='left', fill='both', expand=True)
        self.form = ttk.Frame(form_canvas)
        form_window = form_canvas.create_window((0,0),window=self.form,anchor='nw')
        self.form.bind('<Configure>',lambda e:form_canvas.configure(scrollregion=form_canvas.bbox('all')))
        form_canvas.bind('<Configure>',lambda e:form_canvas.itemconfigure(form_window,width=e.width))
        self.form_canvas = form_canvas
        self.form.columnconfigure(0, weight=1)
        actions = ttk.Frame(right)
        actions.pack(fill='x', pady=8)
        self.run_button = ttk.Button(actions, text='2  Run tool', command=self.run, state='disabled', style='Primary.TButton')
        self.run_button.pack(side='left')
        self.save_button = ttk.Button(actions, text='Save report as text', command=self.save_report, state='disabled')
        self.save_button.pack(side='left', padx=8)
        self.copy_button = ttk.Button(actions, text='Copy report', command=self.copy_report, state='disabled')
        self.copy_button.pack(side='left', padx=(0,8))
        ttk.Label(right, text='3  Review the result').pack(anchor='w', pady=(4,6))
        output_area = ttk.Frame(right)
        output_area.pack(fill='both', expand=True)
        self.output = tk.Text(output_area, wrap='word', height=8, state='disabled', bg='white', fg='#223342', relief='flat', padx=10, pady=8, font=('Segoe UI',10))
        output_scroll = ttk.Scrollbar(output_area, orient='vertical', command=self.output.yview)
        self.output.configure(yscrollcommand=output_scroll.set)
        self.output.pack(side='left',fill='both', expand=True)
        output_scroll.pack(side='right',fill='y')
        self.status = ttk.Label(root, text='Use trusted test files. Original files are not intentionally modified. Review every result.', padding=8, wraplength=900)
        self.status.pack(fill='x')
        root.after(100, self.poll)
        self.tree.selection_set('0')
        self.select()

    def populate_tools(self):
        if self.busy:
            return
        query = self.search.get().strip().casefold()
        self.tree.delete(*self.tree.get_children())
        matches = []
        for category in dict.fromkeys(row[0] for row in self.tools):
            rows = [(i,row) for i,row in enumerate(self.tools)
                    if row[0] == category and all(term in ' '.join(row[:3]).casefold() for term in query.split())]
            if not rows:
                continue
            parent = self.tree.insert('', 'end', text=category, open=True)
            for i,row in rows:
                self.tree.insert(parent, 'end', iid=str(i), text=row[1])
                matches.append(str(i))
        if not matches:
            self.tree.insert('', 'end', text='No matching tools')
        elif self.current is not None and str(self.current) in matches:
            self.tree.selection_set(str(self.current))
        else:
            self.tree.selection_set(matches[0])
            self.select()

    def copy_report(self):
        self.root.clipboard_clear()
        self.root.clipboard_append(self.output.get('1.0','end-1c'))
        self.status.config(text='Report copied. It may contain confidential data.')

    def close(self):
        if self.busy:
            messagebox.showinfo('Working', 'Please wait for the operation to finish.', parent=self.root)
        else:
            self.root.destroy()

    def select(self, _event=None):
        selection = self.tree.selection()
        if self.busy:
            if self.current is not None and self.tree.exists(str(self.current)) and selection != (str(self.current),):
                self.tree.selection_set(str(self.current))
            return
        if not selection or not selection[0].isdigit():
            return
        index = int(selection[0])
        if self.current == index:
            return
        self.current = index
        _, title, description, _, fields = self.tools[index]
        self.title.config(text=title)
        self.description.config(text=description)
        for child in self.form.winfo_children():
            child.destroy()
        self.controls = []
        self.form_canvas.yview_moveto(0)
        for key, label, kind, default in fields:
            frame = ttk.Frame(self.form)
            frame.pack(fill='x', pady=3)
            if kind == 'bool':
                var = tk.BooleanVar(value=False)
                ttk.Checkbutton(frame, text=label, variable=var).pack(anchor='w')
                getter = var.get
            elif kind in ('long', 'lines'):
                ttk.Label(frame, text=label).pack(anchor='w')
                entry = tk.Text(frame, height=3, wrap='word')
                entry.pack(fill='x')
                getter = lambda e=entry: e.get('1.0', 'end-1c')
            else:
                ttk.Label(frame, text=label).pack(anchor='w')
                var = tk.StringVar(value=default)
                if kind in ('text', 'int'):
                    ttk.Entry(frame, textvariable=var).pack(fill='x')
                    getter = var.get
                else:
                    state = {'value': None}
                    ttk.Entry(frame, textvariable=var, state='readonly').pack(side='left', fill='x', expand=True)
                    ttk.Button(frame, text='Enter values' if kind == 'form' else 'Browse...', command=lambda k=kind,s=state,v=var:self.browse(k,s,v)).pack(side='left', padx=(6,0))
                    getter = lambda s=state: s['value'] or ''
            self.controls.append((key, kind, getter))
        self.run_button.config(state='normal')
        self.save_button.config(state='disabled')
        self.copy_button.config(state='disabled')
        self.show('Ready. Complete the fields above, then run the tool.')

    def browse(self, kind, state, var):
        if self.busy:
            return
        if kind == 'form':
            self.enter_form(state, var)
            return
        ext = kind.split(':')[-1]
        types = [(ext.upper() + ' files', '*.' + ext)]
        if kind == 'folder':
            value = filedialog.askdirectory(parent=self.root)
        elif kind.startswith('multi:'):
            value = filedialog.askopenfilenames(parent=self.root, filetypes=types)
            if value:
                value = self.order_files(list(value))
        elif kind.startswith('out:'):
            value = filedialog.asksaveasfilename(parent=self.root, filetypes=types, defaultextension='.'+ext)
            if value and Path(value).exists():
                messagebox.showerror('New file required','Choose a filename that does not already exist.',parent=self.root)
                return
        else:
            value = filedialog.askopenfilename(parent=self.root, filetypes=types)
        if value:
            state['value'] = list(value) if isinstance(value, (tuple,list)) else value
            var.set('; '.join(value) if isinstance(value,(tuple,list)) else value)
            if kind == 'pdf' and self.current is not None and self.tools[self.current][1] == 'Fill PDF form':
                # Require a new form-selection cycle when changing the source file.
                for key, field_kind, getter in self.controls:
                    if field_kind == 'form' and getter():
                        messagebox.showinfo('Form changed','Choose Enter values again before running.',parent=self.root)

    def order_files(self, values):
        dialog = tk.Toplevel(self.root)
        dialog.title('Confirm file order')
        dialog.geometry('650x350')
        dialog.transient(self.root)
        dialog.grab_set()
        ttk.Label(dialog,text='The files will be processed from top to bottom. Use Up / Down to reorder.',wraplength=600).pack(padx=14,pady=12)
        items = tk.Listbox(dialog,selectmode='browse',exportselection=False)
        items.pack(fill='both',expand=True,padx=14)
        for item in values:
            items.insert('end',item)
        if values:
            items.selection_set(0)
        result = []
        def move(delta):
            selected = items.curselection()
            if not selected:
                return
            i = selected[0]
            j = i + delta
            if 0 <= j < len(values):
                values[i],values[j] = values[j],values[i]
                items.delete(0,'end')
                for item in values:
                    items.insert('end',item)
                items.selection_set(j)
        def accept():
            result.extend(values)
            dialog.destroy()
        bar = ttk.Frame(dialog,padding=12)
        bar.pack(fill='x')
        ttk.Button(bar,text='Move up',command=lambda:move(-1)).pack(side='left')
        ttk.Button(bar,text='Move down',command=lambda:move(1)).pack(side='left',padx=5)
        ttk.Button(bar,text='Cancel',command=dialog.destroy).pack(side='right')
        ttk.Button(bar,text='Use this order',command=accept,style='Primary.TButton').pack(side='right',padx=5)
        self.root.wait_window(dialog)
        return result

    def enter_form(self, state, var):
        import pdf_tools
        source = next((get() for key, _, get in self.controls if key == 'source'), '')
        if not source:
            messagebox.showinfo('Choose a PDF first','Select a fillable PDF before entering values.',parent=self.root)
            return
        try:
            fields = pdf_tools.form_fields(source)
            names = [name for name, info in fields.items() if info['type'] == '/Tx']
            if not names:
                raise ValueError('No supported text fields found.')
            if len(names) > 25:
                raise ValueError('This beginner interface supports up to 25 text fields per form.')
        except Exception as exc:
            messagebox.showerror('Cannot open form',str(exc),parent=self.root)
            return
        dialog = tk.Toplevel(self.root)
        dialog.title('Fill form fields')
        dialog.transient(self.root)
        dialog.grab_set()
        canvas = tk.Canvas(dialog, width=480, height=420)
        scroll = ttk.Scrollbar(dialog, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')
        canvas.pack(side='top', fill='both', expand=True)
        inside = ttk.Frame(canvas, padding=12)
        canvas.create_window((0,0), window=inside, anchor='nw')
        inside.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
        variables = {}
        ttk.Label(inside,text='Check the fields to update. Unchecked fields are left unchanged.').pack(anchor='w')
        for name in names:
            chosen = tk.BooleanVar(value=False)
            value = tk.StringVar(value=fields[name]['value'])
            ttk.Checkbutton(inside,text=name,variable=chosen).pack(anchor='w')
            ttk.Entry(inside,textvariable=value,width=58).pack(pady=(0,5))
            variables[name] = (chosen,value)
        def accept():
            values = {name:v.get() for name,(c,v) in variables.items() if c.get()}
            if not values:
                messagebox.showinfo('Choose fields','Check at least one field to update.',parent=dialog)
                return
            state['value'] = {'source':source,'values':values}
            var.set(f'{len(values)} field(s) selected')
            dialog.destroy()
        ttk.Button(inside,text='Use these values',command=accept).pack(pady=8)

    def show(self, text):
        self.output.config(state='normal')
        self.output.delete('1.0','end')
        self.output.insert('1.0',text)
        self.output.config(state='disabled')

    def run(self):
        if self.busy or self.current is None:
            return
        try:
            kwargs = {key:convert(key, kind, get()) for key,kind,get in self.controls}
            if 'values' in kwargs:
                selected = kwargs['values']
                if selected['source'] != kwargs['source']:
                    raise ValueError('PDF changed. Enter form values again.')
                kwargs['values'] = selected['values']
        except Exception as exc:
            messagebox.showerror('Check the inputs',str(exc),parent=self.root)
            return
        fn = self.tools[self.current][3]
        self.busy = True
        self.run_button.config(state='disabled')
        self.save_button.config(state='disabled')
        self.copy_button.config(state='disabled')
        self.search_entry.config(state='disabled')
        self.status.config(text='Working locally...')
        self.show('Working...')
        def work():
            try:
                self.result.put((True,report_text(fn(**kwargs))))
            except Exception as exc:
                self.result.put((False,str(exc)))
        threading.Thread(target=work,daemon=True).start()

    def poll(self):
        try:
            ok,text = self.result.get_nowait()
        except queue.Empty:
            pass
        else:
            self.busy = False
            self.show(text if ok else 'Unable to finish:\n'+text)
            self.status.config(text='Finished. Review the result before relying on it.' if ok else 'Check your inputs and try again.')
            self.run_button.config(state='normal')
            self.search_entry.config(state='normal')
            self.copy_button.config(state='normal' if ok else 'disabled')
            self.save_button.config(state='normal' if ok else 'disabled')
        self.root.after(100,self.poll)

    def save_report(self):
        path = filedialog.asksaveasfilename(parent=self.root,defaultextension='.txt',filetypes=[('Text file','*.txt')])
        if path:
            try:
                with Path(path).open('x',encoding='utf-8') as handle:
                    handle.write(self.output.get('1.0','end-1c'))
            except Exception as exc:
                messagebox.showerror('Unable to save',str(exc),parent=self.root)


def smoke_test():
    root = tk.Tk()
    root.withdraw()
    app = App(root)
    assert len(app.tools) == 24
    for index in range(len(app.tools)):
        app.tree.selection_set(str(index))
        app.select()
        root.update_idletasks()
        assert app.current == index and app.controls
    app.search.set('Corporate Translator')
    root.update_idletasks()
    assert app.current == 20
    app.search.set('')
    assert 'Passed: True' in report_text({'passed':True})
    assert 'No entries' in report_text([])
    root.destroy()


if __name__ == '__main__':
    if '--smoke-test' in sys.argv:
        smoke_test()
    else:
        root = tk.Tk()
        App(root)
        root.mainloop()
