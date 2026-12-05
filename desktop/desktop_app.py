"""Office Desk: local file tools, with a Windows-friendly graphical interface."""
import json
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
    return json.dumps(value, indent=2, ensure_ascii=False, default=str)


class App:
    def __init__(self, root):
        self.root = root
        self.tools = get_tools()
        self.busy = False
        self.result = queue.Queue()
        self.controls = []
        self.current = None
        root.title('Office Desk | Free local tools')
        root.geometry('990x760')
        root.minsize(760, 620)
        root.protocol('WM_DELETE_WINDOW', self.close)
        style = ttk.Style(root)
        style.configure('Title.TLabel', font=('Segoe UI', 22, 'bold'))
        style.configure('Heading.TLabel', font=('Segoe UI', 13, 'bold'))
        top = ttk.Frame(root, padding=16)
        top.pack(fill='x')
        ttk.Label(top, text='Office Desk', style='Title.TLabel').pack(anchor='w')
        ttk.Label(top, text='Choose a tool, choose your files, save the result. No uploads or accounts.').pack(anchor='w')
        body = ttk.Panedwindow(root, orient='horizontal')
        body.pack(fill='both', expand=True, padx=16, pady=(0, 8))
        nav = ttk.Frame(body, padding=8)
        body.add(nav, weight=1)
        self.tree = ttk.Treeview(nav, show='tree', selectmode='browse', height=25)
        scrollbar = ttk.Scrollbar(nav, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        for category in dict.fromkeys(row[0] for row in self.tools):
            parent = self.tree.insert('', 'end', text=category, open=True)
            for i, row in enumerate(self.tools):
                if row[0] == category:
                    self.tree.insert(parent, 'end', iid=str(i), text=row[1])
        self.tree.bind('<<TreeviewSelect>>', self.select)
        right = ttk.Frame(body, padding=12)
        body.add(right, weight=3)
        self.title = ttk.Label(right, text='Start here', style='Heading.TLabel')
        self.title.pack(anchor='w')
        self.description = ttk.Label(right, text='Select a tool on the left. Start with a small test file.', wraplength=480)
        self.description.pack(anchor='w', fill='x', pady=(4, 12))
        self.form = ttk.Frame(right)
        self.form.pack(fill='x')
        self.form.columnconfigure(0, weight=1)
        actions = ttk.Frame(right)
        actions.pack(fill='x', pady=8)
        self.run_button = ttk.Button(actions, text='Run selected tool', command=self.run, state='disabled')
        self.run_button.pack(side='left')
        self.save_button = ttk.Button(actions, text='Save report as text', command=self.save_report, state='disabled')
        self.save_button.pack(side='left', padx=8)
        self.output = tk.Text(right, wrap='word', height=8, state='disabled')
        self.output.pack(fill='both', expand=True)
        self.status = ttk.Label(root, text='Use trusted test files. Original files are not intentionally modified. Review every result.', padding=8, wraplength=900)
        self.status.pack(fill='x')
        root.after(100, self.poll)
        self.tree.selection_set('0')
        self.select()

    def close(self):
        if self.busy:
            messagebox.showinfo('Working', 'Please wait for the operation to finish.', parent=self.root)
        else:
            self.root.destroy()

    def select(self, _event=None):
        selection = self.tree.selection()
        if self.busy or not selection or not selection[0].isdigit():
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
    root.destroy()


if __name__ == '__main__':
    if '--smoke-test' in sys.argv:
        smoke_test()
    else:
        root = tk.Tk()
        App(root)
        root.mainloop()
