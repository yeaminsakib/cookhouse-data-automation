"""
gui.py
Employee Food Transaction Automation - GUI
Original clean dark design restored.
Added: date selector bar (calendar popup + prev/next/today buttons).
The selected date is passed as CheckDate to the automation engine.
Meal type (Breakfast/Lunch/Dinner) is auto-detected from Time and shown in table.
"""

import calendar
import logging
import queue
import threading
import tkinter as tk
from datetime import date, datetime, timedelta
from tkinter import filedialog, messagebox, ttk
from typing import Optional

from automation import FoodEntryAutomation
from excel_reader import ExcelReadError, read_employee_data

logger = logging.getLogger(__name__)

BG       = "#1e1e2e"
PANEL    = "#2a2a3e"
ACCENT   = "#89b4fa"
GREEN    = "#a6e3a1"
RED      = "#f38ba8"
TEXT     = "#cdd6f4"
MUTED    = "#6c7086"
ENTRY_BG = "#313244"
YELLOW   = "#f9e2af"
ORANGE   = "#fab387"


# ---------------------------------------------------------------------------
# Meal helper
# ---------------------------------------------------------------------------

def get_meal_type(time_str: str) -> str:
    """Breakfast 07-10, Lunch 11-16, Dinner 17-23."""
    s = str(time_str).strip().upper()
    hour = None
    for fmt in ("%H:%M", "%I:%M %p", "%I:%M%p", "%H:%M:%S"):
        try:
            hour = datetime.strptime(s, fmt).hour
            break
        except ValueError:
            pass
    if hour is None:
        try:
            hour = int(s.split(":")[0])
        except Exception:
            return "Unknown"
    if 7 <= hour <= 10:
        return "Breakfast"
    elif 11 <= hour <= 16:
        return "Lunch"
    else:
        return "Dinner"

MEAL_FG = {"Breakfast": YELLOW, "Lunch": GREEN, "Dinner": ORANGE, "Unknown": MUTED}


# ---------------------------------------------------------------------------
# Queue log handler
# ---------------------------------------------------------------------------

class QueueLogHandler(logging.Handler):
    def __init__(self, q):
        super().__init__()
        self.q = q

    def emit(self, record):
        self.q.put(self.format(record))


# ---------------------------------------------------------------------------
# Calendar popup
# ---------------------------------------------------------------------------

class DatePickerDialog(tk.Toplevel):
    def __init__(self, parent, initial=None):
        super().__init__(parent)
        self.title("Select Date")
        self.resizable(False, False)
        self.configure(bg=BG)
        self.grab_set()
        self.result   = None
        self._cur     = initial or date.today()
        self._year    = self._cur.year
        self._month   = self._cur.month
        self._build()
        self.update_idletasks()
        x = parent.winfo_rootx() + parent.winfo_width()  // 2 - self.winfo_width()  // 2
        y = parent.winfo_rooty() + parent.winfo_height() // 2 - self.winfo_height() // 2
        self.geometry(f"+{x}+{y}")

    def _build(self):
        s = ttk.Style(self)
        s.configure("CN.TButton", background=PANEL, foreground=ACCENT,
                     font=("Segoe UI", 11, "bold"), relief="flat", padding=4)
        s.map("CN.TButton", background=[("active", ENTRY_BG)])
        s.configure("CT.TButton", background=ENTRY_BG, foreground=TEXT,
                     font=("Segoe UI", 9), relief="flat", padding=5)
        s.map("CT.TButton", background=[("active", "#45475a")])

        # Month nav
        nav = tk.Frame(self, bg=PANEL)
        nav.pack(fill="x")
        ttk.Button(nav, text="<", style="CN.TButton",
                   command=self._prev).pack(side="left", padx=6, pady=6)
        self._hdr = tk.StringVar()
        tk.Label(nav, textvariable=self._hdr, font=("Segoe UI", 11, "bold"),
                 fg=TEXT, bg=PANEL, width=20, anchor="center").pack(side="left", expand=True)
        ttk.Button(nav, text=">", style="CN.TButton",
                   command=self._next).pack(side="right", padx=6, pady=6)

        # Day headers
        dh = tk.Frame(self, bg=BG)
        dh.pack(fill="x", padx=6)
        for d in ("Mo", "Tu", "We", "Th", "Fr", "Sa", "Su"):
            tk.Label(dh, text=d, font=("Segoe UI", 9, "bold"),
                     fg=ACCENT, bg=BG, width=4, anchor="center").pack(side="left", expand=True)

        self._grid = tk.Frame(self, bg=BG)
        self._grid.pack(fill="both", expand=True, padx=6, pady=4)

        # Bottom buttons
        bot = tk.Frame(self, bg=PANEL)
        bot.pack(fill="x")
        ttk.Button(bot, text="Today",  style="CT.TButton",
                   command=self._today).pack(side="left",  padx=8, pady=6)
        ttk.Button(bot, text="Cancel", style="CT.TButton",
                   command=self.destroy).pack(side="right", padx=8, pady=6)

        self._render()

    def _render(self):
        for w in self._grid.winfo_children():
            w.destroy()
        self._hdr.set(f"{calendar.month_name[self._month]}  {self._year}")
        for week in calendar.monthcalendar(self._year, self._month):
            row = tk.Frame(self._grid, bg=BG)
            row.pack(fill="x")
            for day in week:
                if day == 0:
                    tk.Label(row, text="", bg=BG, width=4).pack(side="left", expand=True)
                else:
                    d = date(self._year, self._month, day)
                    if d == self._cur:
                        fg, bg, fw = "#1e1e2e", ACCENT, "bold"
                    elif d == date.today():
                        fg, bg, fw = ACCENT, ENTRY_BG, "bold"
                    else:
                        fg, bg, fw = TEXT, BG, "normal"
                    tk.Button(row, text=str(day),
                               font=("Segoe UI", 9, fw), fg=fg, bg=bg,
                               activebackground=ACCENT, activeforeground="#1e1e2e",
                               relief="flat", width=3, cursor="hand2",
                               command=lambda _d=d: self._pick(_d)
                               ).pack(side="left", expand=True, pady=1)

    def _pick(self, d):
        self.result = d
        self.destroy()

    def _prev(self):
        self._month -= 1
        if self._month == 0:
            self._month, self._year = 12, self._year - 1
        self._render()

    def _next(self):
        self._month += 1
        if self._month == 13:
            self._month, self._year = 1, self._year + 1
        self._render()

    def _today(self):
        self.result = date.today()
        self.destroy()


# ---------------------------------------------------------------------------
# Add Row dialog
# ---------------------------------------------------------------------------

class AddRowDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Add Row")
        self.resizable(False, False)
        self.configure(bg=BG)
        self.grab_set()
        self.result = None
        self._build()
        self.update_idletasks()
        x = parent.winfo_rootx() + parent.winfo_width()  // 2 - self.winfo_width()  // 2
        y = parent.winfo_rooty() + parent.winfo_height() // 2 - self.winfo_height() // 2
        self.geometry(f"+{x}+{y}")

    def _field(self, parent, label, row):
        tk.Label(parent, text=label, font=("Segoe UI", 10, "bold"),
                 fg=ACCENT, bg=PANEL, anchor="w").grid(
            row=row, column=0, sticky="w", padx=(16, 8), pady=(10, 2))
        e = tk.Entry(parent, font=("Segoe UI", 11), bg=ENTRY_BG, fg=TEXT,
                     insertbackground=TEXT, relief="flat",
                     highlightthickness=1, highlightcolor=ACCENT,
                     highlightbackground=MUTED, width=28)
        e.grid(row=row, column=1, padx=(0, 16), pady=(10, 2), ipady=6)
        return e

    def _build(self):
        card = tk.Frame(self, bg=PANEL)
        card.pack(fill="both", expand=True, padx=12, pady=12)
        tk.Label(card, text="Add Employee Row",
                 font=("Segoe UI", 12, "bold"), fg=TEXT, bg=PANEL).grid(
            row=0, column=0, columnspan=2, pady=(12, 4))

        self.name_e   = self._field(card, "Name",         1)
        self.userid_e = self._field(card, "UserID",       2)
        self.time_e   = self._field(card, "Time (HH:MM)", 3)

        self.meal_var = tk.StringVar(value="")
        self.meal_lbl = tk.Label(card, textvariable=self.meal_var,
                                  font=("Segoe UI", 10, "bold"),
                                  fg=YELLOW, bg=PANEL)
        self.meal_lbl.grid(row=4, column=0, columnspan=2, pady=(2, 0))
        self.time_e.bind("<KeyRelease>", self._preview_meal)

        self.err_var = tk.StringVar()
        tk.Label(card, textvariable=self.err_var, fg=RED, bg=PANEL,
                 font=("Segoe UI", 9), wraplength=300).grid(
            row=5, column=0, columnspan=2, pady=(4, 0))

        s = ttk.Style(self)
        s.configure("DA.TButton", foreground="#1e1e2e", background=ACCENT,
                     font=("Segoe UI", 10, "bold"), padding=8)
        s.configure("DC.TButton", foreground=RED, background=ENTRY_BG,
                     font=("Segoe UI", 10, "bold"), padding=8)
        bf = tk.Frame(card, bg=PANEL)
        bf.grid(row=6, column=0, columnspan=2, pady=14)
        ttk.Button(bf, text="Add",    style="DA.TButton", command=self._ok).pack(side="left", padx=8)
        ttk.Button(bf, text="Cancel", style="DC.TButton", command=self.destroy).pack(side="left", padx=8)

        self.name_e.focus()
        self.bind("<Return>", lambda e: self._ok())
        self.bind("<Escape>", lambda e: self.destroy())

    def _preview_meal(self, _=None):
        t = self.time_e.get().strip()
        if t:
            meal = get_meal_type(t)
            self.meal_var.set(f"-> {meal}")
            self.meal_lbl.config(fg=MEAL_FG.get(meal, MUTED))

    def _ok(self):
        name = self.name_e.get().strip()
        uid  = self.userid_e.get().strip()
        t    = self.time_e.get().strip()
        errors = []
        if not name: errors.append("Name is required.")
        if not uid:  errors.append("UserID is required.")
        if not t:    errors.append("Time is required.")
        if errors:
            self.err_var.set("  ".join(errors))
            return
        self.result = {"Time": t, "Name": name, "UserID": uid}
        self.destroy()


# ---------------------------------------------------------------------------
# Main application window  (original design restored)
# ---------------------------------------------------------------------------

class FoodAutomationApp(tk.Tk):

    COLUMNS = ("Time", "Meal", "Name", "UserID")

    def __init__(self, config: dict):
        super().__init__()
        self.config        = config
        self.employee_rows = []
        self.selected_date = date.today()
        self.stop_event    = threading.Event()
        self.automation_thread: Optional[threading.Thread] = None
        self.log_queue     = queue.Queue()
        self.log_text      = None   # always initialised before any callback

        self.title("Food Entry Automation")
        self.geometry("940x720")
        self.resizable(True, True)
        self.configure(bg=BG)

        self._setup_logging()
        self._build_ui()
        self._poll_log_queue()
        logger.info(f"Logged in as: {self.config.get('username', '-')}")

    # ── Logging ────────────────────────────────────────────────────────

    def _setup_logging(self):
        root = logging.getLogger()
        if not any(isinstance(h, QueueLogHandler) for h in root.handlers):
            qh = QueueLogHandler(self.log_queue)
            qh.setFormatter(logging.Formatter("%(asctime)s  %(message)s", "%H:%M:%S"))
            root.addHandler(qh)

    # ── Button style helper ─────────────────────────────────────────────

    @staticmethod
    def _btn(style, name, fg, bg):
        style.configure(name, foreground=fg, background=bg,
                        font=("Segoe UI", 10, "bold"), padding=6, relief="flat")
        style.map(name,
                  background=[("active", bg), ("disabled", "#313244")],
                  foreground=[("disabled", MUTED)])

    # ── UI ──────────────────────────────────────────────────────────────

    def _build_ui(self):
        style = ttk.Style(self)
        style.theme_use("clam")

        # ── Title ────────────────────────────────────────────────────────
        title_frame = tk.Frame(self, bg=BG)
        title_frame.pack(fill="x", padx=16, pady=(14, 4))
        tk.Label(title_frame, text="Food Entry Automation",
                 font=("Segoe UI", 18, "bold"), fg=ACCENT, bg=BG).pack(side="left")
        tk.Label(title_frame, text=f"  {self.config.get('username', '')}",
                 font=("Segoe UI", 10), fg=GREEN, bg=BG).pack(side="right", padx=4)

        # ── Date selector (new, compact) ─────────────────────────────────
        date_frame = tk.Frame(self, bg=PANEL)
        date_frame.pack(fill="x", padx=16, pady=(0, 6))

        tk.Label(date_frame, text="Date:",
                 font=("Segoe UI", 10, "bold"), fg=ACCENT, bg=PANEL
                 ).pack(side="left", padx=(12, 6), pady=8)

        self.date_var = tk.StringVar(value=self.selected_date.strftime("%d %B %Y"))
        date_lbl = tk.Label(date_frame, textvariable=self.date_var,
                             font=("Segoe UI", 11, "bold"), fg=YELLOW,
                             bg=PANEL, cursor="hand2")
        date_lbl.pack(side="left", padx=(0, 10))
        date_lbl.bind("<Button-1>", lambda e: self._open_calendar())

        self._btn(style, "Cal.TButton",  YELLOW, "#3a3520")
        self._btn(style, "Nav.TButton",  MUTED,  ENTRY_BG)
        self._btn(style, "Tdy.TButton",  GREEN,  "#1e3a2f")

        ttk.Button(date_frame, text="Pick Date", style="Cal.TButton",
                   command=self._open_calendar).pack(side="left", padx=4)
        ttk.Button(date_frame, text="< Prev",    style="Nav.TButton",
                   command=lambda: self._shift_date(-1)).pack(side="left", padx=2)
        ttk.Button(date_frame, text="Next >",    style="Nav.TButton",
                   command=lambda: self._shift_date(1)).pack(side="left", padx=2)
        ttk.Button(date_frame, text="Today",     style="Tdy.TButton",
                   command=self._set_today).pack(side="left", padx=6)

        tk.Label(date_frame,
                 text="  Breakfast 7-11am   Lunch 11am-5pm   Dinner 5pm+",
                 font=("Segoe UI", 8), fg=MUTED, bg=PANEL
                 ).pack(side="right", padx=14)

        # ── File picker row ───────────────────────────────────────────────
        file_frame = tk.Frame(self, bg=PANEL)
        file_frame.pack(fill="x", padx=16, pady=6)

        self._btn(style, "File.TButton", ACCENT, PANEL)
        self._btn(style, "AddR.TButton", GREEN,  "#1e3a2f")
        self._btn(style, "DelR.TButton", RED,    "#3a1e2a")

        ttk.Button(file_frame, text="Open CSV File", style="File.TButton",
                   command=self._on_select_file).pack(side="left", padx=(10, 6), pady=8)
        ttk.Button(file_frame, text="+ Add Row",     style="AddR.TButton",
                   command=self._on_add_row).pack(side="left", padx=4)
        ttk.Button(file_frame, text="Delete Row",    style="DelR.TButton",
                   command=self._on_delete_row).pack(side="left", padx=4)

        self.file_label = tk.Label(file_frame, text="No file selected",
                                    font=("Segoe UI", 10), fg=MUTED,
                                    bg=PANEL, anchor="w")
        self.file_label.pack(side="left", padx=10, fill="x", expand=True)

        self.row_count_label = tk.Label(file_frame, text="0 rows",
                                         font=("Segoe UI", 10, "bold"),
                                         fg=ACCENT, bg=PANEL)
        self.row_count_label.pack(side="right", padx=12)

        # ── Data preview table ────────────────────────────────────────────
        preview_frame = tk.LabelFrame(
            self, text=" Data Preview ",
            font=("Segoe UI", 10, "bold"), fg=ACCENT, bg=BG,
            bd=1, relief="groove")
        preview_frame.pack(fill="both", expand=False, padx=16, pady=6)
        preview_frame.configure(height=180)
        preview_frame.pack_propagate(False)

        style.configure("Treeview", background=PANEL, foreground=TEXT,
                         fieldbackground=PANEL, rowheight=22, font=("Segoe UI", 9))
        style.configure("Treeview.Heading", background="#313244",
                         foreground=ACCENT, font=("Segoe UI", 9, "bold"))
        style.map("Treeview", background=[("selected", "#45475a")])

        widths = {"Time": 90, "Meal": 120, "Name": 280, "UserID": 140}
        self.tree = ttk.Treeview(preview_frame, columns=self.COLUMNS,
                                  show="headings", height=6)
        for col in self.COLUMNS:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=widths.get(col, 140), anchor="center")

        self.tree.tag_configure("Breakfast", foreground=YELLOW)
        self.tree.tag_configure("Lunch",     foreground=GREEN)
        self.tree.tag_configure("Dinner",    foreground=ORANGE)
        self.tree.tag_configure("Unknown",   foreground=MUTED)

        vsb = ttk.Scrollbar(preview_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.tree.pack(fill="both", expand=True)

        # ── Controls row ──────────────────────────────────────────────────
        ctrl = tk.Frame(self, bg=BG)
        ctrl.pack(fill="x", padx=16, pady=6)

        self._btn(style, "Start.TButton", GREEN, "#1e3a2f")
        self._btn(style, "Stop.TButton",  RED,   "#3a1e2a")

        self.start_btn = ttk.Button(ctrl, text="Start Automation",
                                     style="Start.TButton",
                                     command=self._on_start, state="disabled")
        self.start_btn.pack(side="left", padx=(0, 8))

        self.stop_btn = ttk.Button(ctrl, text="Stop",
                                    style="Stop.TButton",
                                    command=self._on_stop, state="disabled")
        self.stop_btn.pack(side="left", padx=(0, 20))

        self.success_var = tk.StringVar(value="Done: 0")
        self.failed_var  = tk.StringVar(value="Failed: 0")
        tk.Label(ctrl, textvariable=self.success_var,
                 font=("Segoe UI", 11, "bold"), fg=GREEN, bg=BG).pack(side="left", padx=8)
        tk.Label(ctrl, textvariable=self.failed_var,
                 font=("Segoe UI", 11, "bold"), fg=RED,   bg=BG).pack(side="left", padx=8)

        self.status_label = tk.Label(ctrl, text="Idle",
                                      font=("Segoe UI", 10), fg=MUTED,
                                      bg=BG, anchor="e")
        self.status_label.pack(side="right", padx=4)

        # ── Progress bar ──────────────────────────────────────────────────
        pf = tk.Frame(self, bg=BG)
        pf.pack(fill="x", padx=16, pady=(0, 4))
        style.configure("Blue.Horizontal.TProgressbar",
                         troughcolor=PANEL, background=ACCENT, thickness=12)
        self.progress = ttk.Progressbar(pf, style="Blue.Horizontal.TProgressbar",
                                         orient="horizontal", mode="determinate")
        self.progress.pack(fill="x")
        self.progress_lbl = tk.Label(pf, text="0 / 0",
                                      font=("Segoe UI", 9), fg=MUTED, bg=BG)
        self.progress_lbl.pack(anchor="e")

        # ── Live log panel ────────────────────────────────────────────────
        log_frame = tk.LabelFrame(self, text=" Live Log ",
                                   font=("Segoe UI", 10, "bold"),
                                   fg=ACCENT, bg=BG, bd=1, relief="groove")
        log_frame.pack(fill="both", expand=True, padx=16, pady=(2, 14))

        # log_text created last so it always exists before any callback
        self.log_text = tk.Text(
            log_frame, bg="#11111b", fg=TEXT, font=("Consolas", 9),
            wrap="word", state="disabled", relief="flat",
            selectbackground="#45475a")
        lsb = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=lsb.set)
        lsb.pack(side="right", fill="y")
        self.log_text.pack(fill="both", expand=True, padx=4, pady=4)
        self.log_text.tag_config("success", foreground=GREEN)
        self.log_text.tag_config("error",   foreground=RED)
        self.log_text.tag_config("warn",    foreground=ORANGE)
        self.log_text.tag_config("info",    foreground=TEXT)

    # ── Date helpers ────────────────────────────────────────────────────

    def _open_calendar(self):
        dlg = DatePickerDialog(self, initial=self.selected_date)
        self.wait_window(dlg)
        if dlg.result:
            self.selected_date = dlg.result
            self.date_var.set(self.selected_date.strftime("%d %B %Y"))
            self._log(f"Date set to: {self.selected_date.strftime('%d %B %Y')}", "info")

    def _shift_date(self, days):
        self.selected_date += timedelta(days=days)
        self.date_var.set(self.selected_date.strftime("%d %B %Y"))

    def _set_today(self):
        self.selected_date = date.today()
        self.date_var.set(self.selected_date.strftime("%d %B %Y"))

    # ── File / row actions ───────────────────────────────────────────────

    def _on_select_file(self):
        fp = filedialog.askopenfilename(
            title="Select CSV File",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if not fp:
            return
        self.file_label.config(text=fp)
        try:
            rows = read_employee_data(fp)
        except ExcelReadError as e:
            messagebox.showerror("CSV Error", str(e))
            self._log(f"Error: {e}", "error")
            return
        self.employee_rows = rows
        self._refresh_table()
        self._log(f"Loaded {len(rows)} row(s).", "success")
        self.status_label.config(text=f"{len(rows)} rows loaded")

    def _on_add_row(self):
        dlg = AddRowDialog(self)
        self.wait_window(dlg)
        if dlg.result:
            self.employee_rows.append(dlg.result)
            self._refresh_table()
            self._log(f"Row added: {dlg.result['Name']}", "success")

    def _on_delete_row(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showinfo("No Selection", "Select a row to delete.")
            return
        for iid in sorted(selected, reverse=True):
            idx = int(iid)
            if 0 <= idx < len(self.employee_rows):
                removed = self.employee_rows.pop(idx)
                self._log(f"Deleted: {removed.get('Name', '?')}", "warn")
        self._refresh_table()

    # ── Table ────────────────────────────────────────────────────────────

    def _refresh_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        counts = {"Breakfast": 0, "Lunch": 0, "Dinner": 0}
        for idx, row in enumerate(self.employee_rows):
            meal = get_meal_type(row["Time"])
            counts[meal] = counts.get(meal, 0) + 1
            self.tree.insert("", "end", iid=str(idx),
                              values=(row["Time"], meal, row["Name"], row["UserID"]),
                              tags=(meal,))
        total = len(self.employee_rows)
        self.row_count_label.config(text=f"{total} row{'s' if total != 1 else ''}")
        self.progress["maximum"] = max(total, 1)
        self.progress["value"]   = 0
        self.progress_lbl.config(text=f"0 / {total}")
        self.start_btn.config(state="normal" if total > 0 else "disabled")

    # ── Automation ───────────────────────────────────────────────────────

    def _on_start(self):
        if not self.employee_rows:
            messagebox.showwarning("No Data", "Please load a CSV file first.")
            return
        self.stop_event.clear()
        self.success_var.set("Done: 0")
        self.failed_var.set("Failed: 0")
        self.progress["value"] = 0
        self.start_btn.config(state="disabled")
        self.stop_btn.config(state="normal")
        self.status_label.config(text="Running...")
        date_str = self.selected_date.strftime("%Y-%m-%d")
        self._log("=" * 50, "info")
        self._log(
            f"Starting — Date: {self.selected_date.strftime('%d %B %Y')} "
            f"| {len(self.employee_rows)} rows", "success")
        self.automation_thread = threading.Thread(
            target=self._worker, args=(date_str,), daemon=True)
        self.automation_thread.start()

    def _on_stop(self):
        self.stop_event.set()
        self._log("Stop requested — finishing current row...", "warn")
        self.stop_btn.config(state="disabled")

    def _worker(self, date_str):
        rows_with_date = [dict(r, CheckDate=date_str) for r in self.employee_rows]

        def prog_cb(cur, tot):
            self.after(0, self._update_progress, cur, tot)

        automation = FoodEntryAutomation(
            config=self.config,
            progress_callback=prog_cb,
            log_callback=lambda m: self.log_queue.put(m),
            stop_flag=self.stop_event,
        )
        try:
            results = automation.run(rows_with_date)
        except Exception as e:
            logger.exception("Fatal error")
            self.after(0, self._on_error, str(e))
            return
        self.after(0, self._on_done, results)

    def _update_progress(self, cur, tot):
        self.progress["maximum"] = tot
        self.progress["value"]   = cur
        self.progress_lbl.config(text=f"{cur} / {tot}")

    def _on_done(self, results):
        s, f = results["success_count"], results["failed_count"]
        self.success_var.set(f"Done: {s}")
        self.failed_var.set(f"Failed: {f}")
        self.start_btn.config(state="normal")
        self.stop_btn.config(state="disabled")
        self.status_label.config(text="Done")
        msg = f"Finished: {s} succeeded, {f} failed."
        if f > 0:
            msg += "\nFailed entries saved to failed_entries.xlsx."
        messagebox.showinfo("Complete", msg)

    def _on_error(self, err):
        self._log(f"FATAL: {err}", "error")
        self.start_btn.config(state="normal")
        self.stop_btn.config(state="disabled")
        self.status_label.config(text="Error")
        messagebox.showerror("Error", err)

    # ── Log helpers ──────────────────────────────────────────────────────

    def _log(self, msg, level="info"):
        if self.log_text is None:
            return
        try:
            self.log_text.config(state="normal")
            self.log_text.insert("end", msg + "\n", level)
            self.log_text.see("end")
            self.log_text.config(state="disabled")
        except Exception:
            pass

    def _append_log(self, msg, level="info"):
        self._log(msg, level)

    def _poll_log_queue(self):
        try:
            while True:
                msg = self.log_queue.get_nowait()
                low = msg.lower()
                if "succeeded" in low or "confirmed" in low or "success" in low:
                    tag = "success"
                elif "error" in low or "fail" in low or "fatal" in low:
                    tag = "error"
                elif "warn" in low or "retry" in low or "stop" in low:
                    tag = "warn"
                else:
                    tag = "info"
                self._log(msg, tag)
        except Exception:
            pass
        finally:
            self.after(100, self._poll_log_queue)
