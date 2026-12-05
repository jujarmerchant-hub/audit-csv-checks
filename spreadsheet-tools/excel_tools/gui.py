"""Optional desktop launcher; Python's tkinter must be available."""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from .core import merge, split, compare, clean, inventory

def main():
    root = tk.Tk()
    root.title("Excel Desk Tools")
    root.geometry("520x400")
    root.columnconfigure(0, weight=1)
    ttk.Label(root, text="Excel Desk Tools", font=("TkDefaultFont", 20, "bold")).grid(row=0, column=0, pady=(20,5))
    ttk.Label(root, text="Local XLSX utilities • original files stay untouched").grid(row=1, column=0, pady=(0,12))
    filetypes = [("Excel workbook", "*.xlsx")]
    def run(kind):
        try:
            if kind in ("merge", "inventory", "compare"):
                sources = filedialog.askopenfilenames(title="Choose workbooks", filetypes=filetypes)
            else:
                source = filedialog.askopenfilename(title="Choose workbook", filetypes=filetypes)
                sources = (source,) if source else ()
            if not sources:
                return
            if kind == "compare" and len(sources) != 2:
                messagebox.showerror("Select two files", "Select exactly two workbooks (left then right).")
                return
            if kind == "merge" and len(sources) < 2:
                messagebox.showerror("Select files", "Select at least two workbooks.")
                return
            sheet = None
            if kind != "inventory":
                sheet = simpledialog.askstring("Worksheet", "Exact sheet name, or blank to use the first sheet:")
                if sheet is None:
                    return
                sheet = sheet.strip() or None
            column = None
            if kind in ("split", "compare"):
                column = simpledialog.askstring("Column", "Exact header of category/key column:")
                if not column:
                    return
            dedup = kind == "clean" and messagebox.askyesno("Remove duplicates?", "Remove exact duplicate rows after trimming text? Choose No to preserve them.")
            output = filedialog.asksaveasfilename(title="Save new workbook", defaultextension=".xlsx", filetypes=filetypes)
            if not output:
                return
            if kind == "merge":
                merge(sources, output, sheet)
            elif kind == "split":
                split(sources[0], output, column, sheet)
            elif kind == "compare":
                compare(sources[0], sources[1], output, column, sheet)
            elif kind == "clean":
                clean(sources[0], output, sheet, dedup)
            else:
                inventory(sources, output)
            messagebox.showinfo("Saved", f"Created a new workbook:\n{output}")
        except Exception as exc:
            messagebox.showerror("Unable to complete", str(exc))
    for i, (kind, label) in enumerate([("merge","Merge Excel files"),("split","Split by category"),
        ("compare","Compare two versions"),("clean","Clean worksheet"),("inventory","Inventory workbooks")], 2):
        ttk.Button(root, text=label, command=lambda k=kind:run(k)).grid(row=i, column=0, sticky="ew", padx=45, pady=5)
    root.mainloop()

if __name__ == "__main__":
    main()
