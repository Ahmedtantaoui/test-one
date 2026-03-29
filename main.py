import os
import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import openpyxl
import json
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

APP_DATA = "serial_db.xlsx"
INDEX_JSON = "app_config.json"

def save_config(cfg):
    with open(INDEX_JSON, "w") as f:
        json.dump(cfg, f)

def load_config():
    if os.path.exists(INDEX_JSON):
        with open(INDEX_JSON, "r") as f:
            return json.load(f)
    return {"last_folder": ""}

class SerialApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Standalone Serial/Name Tracker")
        self.geometry("720x480")
        self.config = load_config()

        self.folder_var = tk.StringVar(value=self.config.get("last_folder",""))
        self.entry_var = tk.StringVar()
        self.autocheck = tk.BooleanVar(value=True)

        self._build_ui()
        self._ensure_db()

    def _build_ui(self):
        frm_top = tk.Frame(self)
        frm_top.pack(fill="x", padx=10, pady=8)

        tk.Label(frm_top, text="Folder to scan (Excel):").pack(side="left")
        tk.Entry(frm_top, textvariable=self.folder_var, width=50).pack(side="left", padx=6)
        tk.Button(frm_top, text="Browse", command=self.browse_folder).pack(side="left")

        frm_mid = tk.Frame(self)
        frm_mid.pack(fill="x", padx=10, pady=8)

        tk.Label(frm_mid, text="Enter name / number:").pack(side="left")
        entry = tk.Entry(frm_mid, textvariable=self.entry_var, width=30)
        entry.pack(side="left", padx=6)
        entry.bind("<Return>", lambda e: self.on_add())

        tk.Button(frm_mid, text="Add / Check", command=self.on_add).pack(side="left", padx=6)
        tk.Checkbutton(frm_mid, text="Auto-check when typing", variable=self.autocheck).pack(side="left", padx=6)

        frm_list = tk.Frame(self)
        frm_list.pack(fill="both", expand=True, padx=10, pady=6)

        self.tree = ttk.Treeview(frm_list, columns=("value","found_in","date"), show="headings")
        self.tree.heading("value", text="Value")
        self.tree.heading("found_in", text="Found in (file)")
        self.tree.heading("date", text="Date Found / Recorded")
        self.tree.column("value", width=200)
        self.tree.column("found_in", width=300)
        self.tree.column("date", width=120)
        self.tree.pack(fill="both", expand=True, side="left")

        scrollbar = ttk.Scrollbar(frm_list, orient="vertical", command=self.tree.yview)
        scrollbar.pack(side="right", fill="y")
        self.tree.configure(yscroll=scrollbar.set)

        frm_bot = tk.Frame(self)
        frm_bot.pack(fill="x", padx=10, pady=6)
        tk.Button(frm_bot, text="Show Graph", command=self.show_graph).pack(side="left")
        tk.Button(frm_bot, text="Export DB to Excel", command=self.export_db).pack(side="left", padx=6)
        tk.Button(frm_bot, text="Clear List", command=lambda: self.tree.delete(*self.tree.get_children())).pack(side="left", padx=6)

    def browse_folder(self):
        folder = filedialog.askdirectory(title="Select folder containing Excel files to scan")
        if folder:
            self.folder_var.set(folder)
            self.config["last_folder"] = folder
            save_config(self.config)

    def _ensure_db(self):
        # create workbook if not exist
        if not os.path.exists(APP_DATA):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "SerialDatabase"
            ws.append(["Value","DateAdded","SourceFile"])
            wb.save(APP_DATA)

    def on_add(self):
        value = self.entry_var.get().strip()
        if not value:
            messagebox.showwarning("Input", "Please enter a name or number.")
            return
        folder = self.folder_var.get().strip()
        if folder and not os.path.isdir(folder):
            messagebox.showwarning("Folder", "Selected folder does not exist.")
            return
        # run check in background thread to avoid UI freeze
        threading.Thread(target=self._check_and_add, args=(value, folder), daemon=True).start()

    def _scan_folder_for_value(self, folder, value):
        found = []
        if not folder:
            return found
        for root, dirs, files in os.walk(folder):
            for fn in files:
                if fn.lower().endswith(('.xlsx','.xlsm','.csv')):
                    path = os.path.join(root, fn)
                    try:
                        if fn.lower().endswith('.csv'):
                            # quick CSV scan
                            with open(path, 'r', encoding='utf-8', errors='ignore') as f:
                                for line in f:
                                    if value in line:
                                        found.append((fn, path, "CSV"))
                                        break
                        else:
                            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
                            for sheet in wb.sheetnames:
                                ws = wb[sheet]
                                for row in ws.iter_rows(values_only=True):
                                    for cell in row:
                                        if cell is None: continue
                                        if str(value).strip().lower() == str(cell).strip().lower():
                                            found.append((fn, path, sheet))
                                            raise StopIteration
                            wb.close()
                    except StopIteration:
                        # found in workbook, continue to next file
                        pass
                    except Exception as e:
                        # ignore problematic files but continue scanning
                        print("Error scanning", path, e)
        return found

    def _check_and_add(self, value, folder):
        # scan folder
        found = self._scan_folder_for_value(folder, value)
        # check our local DB
        wb = openpyxl.load_workbook(APP_DATA)
        ws = wb["SerialDatabase"]
        existing_row = None
        for r in ws.iter_rows(min_row=2, values_only=False):
            if r[0].value is None: continue
            if str(r[0].value).strip().lower() == value.strip().lower():
                existing_row = r
                break
        if existing_row is not None:
            date_added = existing_row[1].value
            src = existing_row[2].value
            self._report_result(value, src or "LocalDB", date_added, existing=True)
            wb.close()
            return

        # if not in DB but found in folder, report and do not add automatically
        if found:
            fn, path, sheet = found[0]
            self._report_result(value, fn, datetime.date.today().isoformat(), existing=False, highlight=True)
            wb.close()
            return

        # not found anywhere, add to local DB
        ws.append([value, datetime.date.today().isoformat(), "LocalApp"])
        wb.save(APP_DATA)
        wb.close()
        self._report_result(value, "LocalApp", datetime.date.today().isoformat(), existing=False)

    def _report_result(self, value, source, date_str, existing=False, highlight=False):
        # update UI in main thread
        def ui_update():
            if existing:
                messagebox.showinfo("Already recorded", f"{value} already recorded on {date_str} (source: {source})")
            else:
                if highlight:
                    messagebox.showwarning("Found elsewhere", f"{value} was found in {source}. It was NOT added to local DB.")
                else:
                    messagebox.showinfo("Added", f"{value} added to local DB with date {date_str}.")
            # add to treeview
            self.tree.insert("", "end", values=(value, source, date_str))
            # clear entry
            self.entry_var.set("")
        self.after(0, ui_update)

    def show_graph(self):
        # read DB and plot count by date
        wb = openpyxl.load_workbook(APP_DATA)
        ws = wb["SerialDatabase"]
        rows = list(ws.iter_rows(min_row=2, values_only=True))
        wb.close()
        if not rows:
            messagebox.showinfo("No data", "No data to plot.")
            return
        dates = {}
        for v,d,s in rows:
            dates.setdefault(d,0)
            dates[d]+=1
        x = sorted(dates.keys())
        y = [dates[k] for k in x]

        plot_window = tk.Toplevel(self)
        plot_window.title("Records by Date")
        fig = Figure(figsize=(6,4))
        ax = fig.add_subplot(111)
        ax.bar(x,y)
        ax.set_xlabel("Date")
        ax.set_ylabel("Count")
        ax.set_title("Records by Date")
        fig.autofmt_xdate()

        canvas = FigureCanvasTkAgg(fig, master=plot_window)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    def export_db(self):
        path = filedialog.asksaveasfilename(title="Save DB as", defaultextension=".xlsx", filetypes=[("Excel Files","*.xlsx")])
        if not path: return
        try:
            from shutil import copyfile
            copyfile(APP_DATA, path)
            messagebox.showinfo("Exported", f"Database exported to {path}")
        except Exception as e:
            messagebox.showerror("Error", str(e))

if __name__ == "__main__":
    try:
        import openpyxl
    except Exception as e:
        messagebox.showerror("Missing library", "openpyxl is required. Install with: pip install openpyxl matplotlib")
    app = SerialApp()
    app.mainloop()
