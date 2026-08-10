"""
nextjob_app.py
Next-Job Dashboard - desktop app (Windows/Mac/Linux, no Excel required).
Run with:  python nextjob_app.py
Needs:     pip install openpyxl pillow
"""
import os
import sys
import subprocess
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from datetime import datetime

from nextjob_logic import (
    load_raw_data, build_job_index, build_queue, build_milling_queue, build_framing_queue,
    Store, find_first_image, DB_FILENAME
)

try:
    from PIL import Image, ImageTk
    PIL_OK = True
except ImportError:
    PIL_OK = False

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(APP_DIR, DB_FILENAME)

GREEN = "#C6EFCE"
ROW_EVEN = "#FFFFFF"
ROW_ODD = "#EAEAEA"
GOLD = "#FFE699"

NO_FOLDER_TEXT = "NO PART FOLDER"
NO_PHOTO_TEXT = "NO PHOTO IN FOLDER"
CHECKING_TEXT = "checking..."


class QueueTab(ttk.Frame):
    """One Priority Queue tab: Mach, Milling, or Framing."""

    COLS = ("status", "item_no", "item_desc", "osp_date", "req_date", "sched_time", "planning_note", "timer", "photo")
    HEADERS = ("Status", "Item No", "Item Desc", "OSP by Date", "Req Date", "Sched Time",
               "Planning Note", "Stopwatch", "Photo")
    WIDTHS = (140, 130, 240, 95, 95, 75, 190, 100, 130)

    def __init__(self, parent, app, title, kind):
        super().__init__(parent)
        self.app = app
        self.title = title
        self.kind = kind  # 'mach', 'milling', or 'framing'
        self.row_data = {}       # iid -> order_no (None for dividers)
        self.section_lists = {'active': [], 'waiting': [], 'hold': [], 'upcoming': []}
        self.sort_col = None
        self.sort_reverse = False
        self.column_filters = {}  # col -> set of allowed raw text values, or None
        self.timer_job = None
        self.running_order_no = None

        self._build_ui()

    def _build_ui(self):
        top = ttk.Frame(self)
        top.pack(fill=tk.X, padx=6, pady=4)
        ttk.Label(top, text=self.title, font=("Segoe UI", 13, "bold")).pack(side=tk.LEFT)

        if self.kind == 'framing':
            ttk.Label(top, text="   Add Order #:").pack(side=tk.LEFT, padx=(20, 2))
            self.add_entry = ttk.Entry(top, width=16)
            self.add_entry.pack(side=tk.LEFT)
            ttk.Button(top, text="Add to Queue", command=self._add_manual_job).pack(side=tk.LEFT, padx=4)

        ttk.Label(top, text="   Double-click a Status cell to set it, or a Stopwatch cell to start/stop it. "
                             "Click a column header to sort; right-click to filter.",
                  foreground="#666666").pack(side=tk.LEFT, padx=10)

        # Side panel is packed FIRST (claims its fixed-width slice on the right)
        # so the expanding table frame packed afterward correctly fills the rest.
        # (Packing them the other way around was the bug: whichever frame is
        # packed first with fill=BOTH+expand=True grabs all available space
        # immediately, leaving nothing for anything packed after it.)
        side = ttk.Frame(self, width=230)
        side.pack(side=tk.RIGHT, fill=tk.Y, padx=6, pady=4)
        side.pack_propagate(False)

        ttk.Label(side, text="Selected Job", font=("Segoe UI", 11, "bold")).pack(anchor=tk.W)
        self.thumb_label = tk.Label(side, text=NO_FOLDER_TEXT, relief=tk.SUNKEN, width=26, height=10, bg="#DDDDDD",
                                     wraplength=160)
        self.thumb_label.pack(pady=6)

        ttk.Button(side, text="Open Part Folder", command=self._open_folder).pack(fill=tk.X, pady=2)
        ttk.Button(side, text="Reload Photo", command=self._reload_photo).pack(fill=tk.X, pady=2)

        ttk.Separator(side).pack(fill=tk.X, pady=8)
        ttk.Label(side, text="Status:").pack(anchor=tk.W)
        self.status_var = tk.StringVar(value="")
        self.status_combo = ttk.Combobox(side, textvariable=self.status_var, state="readonly",
                                          values=["", "Waiting for Material", "Job On Hold"])
        self.status_combo.pack(fill=tk.X, pady=2)
        self.status_combo.bind("<<ComboboxSelected>>", self._on_status_change)

        ttk.Separator(side).pack(fill=tk.X, pady=8)
        self.timer_btn = ttk.Button(side, text="Start Timer", command=self._toggle_timer)
        self.timer_btn.pack(fill=tk.X, pady=2)
        self.elapsed_label = ttk.Label(side, text="")
        self.elapsed_label.pack(anchor=tk.W)

        self._current_photo = None

        body = ttk.Frame(self)
        body.pack(fill=tk.BOTH, expand=True, padx=6, pady=4)

        self.tree = ttk.Treeview(body, columns=self.COLS, show="headings", selectmode="browse")
        for c, h, w in zip(self.COLS, self.HEADERS, self.WIDTHS):
            self.tree.heading(c, text=h, command=lambda col=c: self._sort_by(col))
            self.tree.column(c, width=w, anchor=tk.W)
        vsb = ttk.Scrollbar(body, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.LEFT, fill=tk.Y)

        self.tree.tag_configure("divider", background=GOLD, font=("Segoe UI", 10, "bold"))
        self.tree.tag_configure("roweven", background=ROW_EVEN)
        self.tree.tag_configure("rowodd", background=ROW_ODD)
        self.tree.tag_configure("running", background=GREEN)

        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.tree.bind("<Button-3>", self._on_header_right_click)
        self.tree.bind("<Double-1>", self._on_double_click)

    # ---------------- data population ----------------
    def refresh(self):
        """Re-derive section lists from Raw Data + persistent store (expensive - only
        call after import, status change, or a timer start/stop)."""
        meta, ops, store = self.app.meta, self.app.ops, self.app.store
        if self.kind == 'mach':
            q = build_queue('2MACH', meta, ops, store)
        elif self.kind == 'milling':
            q = build_milling_queue(meta, ops, store)
        else:
            q = build_framing_queue(meta, ops, store)
        self.section_lists = q
        self.sort_col = None
        self.sort_reverse = False
        self._redraw()

    def _redraw(self):
        """Cheap: render section_lists into the Treeview, applying current sort/filter."""
        self.tree.delete(*self.tree.get_children())
        self.row_data.clear()
        striped_index = 0

        for section, divider_label in (('active', None), ('waiting', "WAITING FOR MATERIAL"),
                                        ('hold', "JOB ON HOLD"),
                                        ('upcoming', "UPCOMING WORK (prior operation not finished yet)")):
            entries = list(self.section_lists.get(section, []))
            entries = self._apply_filter(entries)
            entries = self._apply_sort(entries)
            if not entries:
                continue
            if divider_label is not None:
                iid = self.tree.insert("", tk.END, values=(divider_label, "", "", "", "", "", "", "", ""),
                                        tags=("divider",))
                self.row_data[iid] = None
            for order_no, sched_time in entries:
                striped_index += 1
                self._insert_row(order_no, sched_time, striped_index)

    def _insert_row(self, order_no, sched_time, striped_index):
        m = self.app.meta[order_no]
        status = self.app.store.get_status(order_no)
        start, stop = self.app.store.get_timer(order_no)
        timer_text = "Running..." if (start and not stop) else ""
        osp = m['osp_by_date']
        req = m['req_date']
        osp_s = osp.strftime("%m/%d/%Y") if isinstance(osp, datetime) else ""
        req_s = req.strftime("%m/%d/%Y") if isinstance(req, datetime) else ""
        photo_text = self.app.get_photo_status_text(order_no, m['item_no'])

        stripe_tag = "roweven" if striped_index % 2 == 0 else "rowodd"
        tags = (stripe_tag, "running") if timer_text else (stripe_tag,)

        iid = self.tree.insert("", tk.END, values=(
            status, m['item_no'], m['item_desc'], osp_s, req_s,
            sched_time if sched_time is not None else "", m['planning_note'] or "", timer_text, photo_text
        ), tags=tags)
        self.row_data[iid] = order_no

    def update_photo_cell(self, order_no, text):
        """Called from the App's photo-check callback to update just one row's Photo cell."""
        for iid, o in self.row_data.items():
            if o == order_no:
                vals = list(self.tree.item(iid)['values'])
                vals[8] = text
                self.tree.item(iid, values=vals)

    # ---------------- sorting ----------------
    def _sort_by(self, col):
        if self.sort_col == col:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_col = col
            self.sort_reverse = False
        self._redraw()

    def _apply_sort(self, entries):
        if not self.sort_col:
            return entries

        def key_fn(entry):
            order_no, sched_time = entry
            m = self.app.meta[order_no]
            col = self.sort_col
            if col == 'status':
                return self.app.store.get_status(order_no)
            if col == 'item_no':
                return str(m['item_no'] or "")
            if col == 'item_desc':
                return str(m['item_desc'] or "")
            if col == 'osp_date':
                return m['osp_by_date'] if isinstance(m['osp_by_date'], datetime) else datetime.max
            if col == 'req_date':
                return m['req_date'] if isinstance(m['req_date'], datetime) else datetime.max
            if col == 'sched_time':
                return sched_time if isinstance(sched_time, (int, float)) else -1
            if col == 'planning_note':
                return str(m['planning_note'] or "")
            if col == 'timer':
                start, stop = self.app.store.get_timer(order_no)
                return 1 if (start and not stop) else 0
            if col == 'photo':
                return self.app.get_photo_status_text(order_no, m['item_no'])
            return ""

        return sorted(entries, key=key_fn, reverse=self.sort_reverse)

    # ---------------- filtering ----------------
    def _apply_filter(self, entries):
        if not self.column_filters:
            return entries
        result = []
        for order_no, sched_time in entries:
            if self._passes_filters(order_no, sched_time):
                result.append((order_no, sched_time))
        return result

    def _passes_filters(self, order_no, sched_time):
        m = self.app.meta[order_no]
        col_value = {
            'status': self.app.store.get_status(order_no),
            'item_no': str(m['item_no'] or ""),
            'item_desc': str(m['item_desc'] or ""),
            'osp_date': m['osp_by_date'].strftime("%m/%d/%Y") if isinstance(m['osp_by_date'], datetime) else "",
            'req_date': m['req_date'].strftime("%m/%d/%Y") if isinstance(m['req_date'], datetime) else "",
            'sched_time': str(sched_time) if sched_time is not None else "",
            'planning_note': str(m['planning_note'] or ""),
            'photo': self.app.get_photo_status_text(order_no, m['item_no']),
        }
        for col, allowed in self.column_filters.items():
            if allowed is None:
                continue
            if col_value.get(col, "") not in allowed:
                return False
        return True

    def _on_header_right_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region != "heading":
            return
        col_id = self.tree.identify_column(event.x)  # e.g. '#2'
        idx = int(col_id.replace("#", "")) - 1
        if idx < 0 or idx >= len(self.COLS):
            return
        col = self.COLS[idx]
        self._show_filter_popup(col, event.x_root, event.y_root)

    def _show_filter_popup(self, col, x, y):
        # gather distinct values across ALL rows in this tab (not just currently shown)
        all_entries = (self.section_lists.get('active', []) + self.section_lists.get('waiting', []) +
                       self.section_lists.get('hold', []) + self.section_lists.get('upcoming', []))
        values = set()
        for order_no, sched_time in all_entries:
            m = self.app.meta[order_no]
            col_value = {
                'status': self.app.store.get_status(order_no),
                'item_no': str(m['item_no'] or ""),
                'item_desc': str(m['item_desc'] or ""),
                'osp_date': m['osp_by_date'].strftime("%m/%d/%Y") if isinstance(m['osp_by_date'], datetime) else "",
                'req_date': m['req_date'].strftime("%m/%d/%Y") if isinstance(m['req_date'], datetime) else "",
                'sched_time': str(sched_time) if sched_time is not None else "",
                'planning_note': str(m['planning_note'] or ""),
                'photo': self.app.get_photo_status_text(order_no, m['item_no']),
            }[col]
            values.add(col_value)
        values = sorted(values)

        popup = tk.Toplevel(self)
        popup.wm_title(f"Filter: {dict(zip(self.COLS, self.HEADERS))[col]}")
        popup.geometry(f"+{x}+{y}")
        popup.transient(self.winfo_toplevel())

        current_allowed = self.column_filters.get(col)
        var_map = {}
        canvas = tk.Canvas(popup, width=220, height=250)
        scrollbar = ttk.Scrollbar(popup, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        for v in values:
            var = tk.BooleanVar(value=(current_allowed is None or v in current_allowed))
            var_map[v] = var
            ttk.Checkbutton(inner, text=(v if v != "" else "(blank)"), variable=var).pack(anchor=tk.W)

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.LEFT, fill=tk.Y)

        btns = ttk.Frame(popup)
        btns.pack(fill=tk.X)

        def select_all():
            for var in var_map.values():
                var.set(True)

        def clear_all():
            for var in var_map.values():
                var.set(False)

        def apply_and_close():
            selected = {v for v, var in var_map.items() if var.get()}
            if len(selected) == len(values):
                self.column_filters[col] = None
            else:
                self.column_filters[col] = selected
            popup.destroy()
            self._redraw()

        ttk.Button(btns, text="Select All", command=select_all).pack(side=tk.LEFT, padx=2, pady=4)
        ttk.Button(btns, text="Clear", command=clear_all).pack(side=tk.LEFT, padx=2, pady=4)
        ttk.Button(btns, text="OK", command=apply_and_close).pack(side=tk.RIGHT, padx=2, pady=4)

    # ---------------- direct in-table interaction (double-click) ----------------
    def _on_double_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        row_iid = self.tree.identify_row(event.y)
        col_id = self.tree.identify_column(event.x)  # '#1', '#2', ...
        if not row_iid or self.row_data.get(row_iid) is None:
            return  # divider row or empty area - nothing to act on
        idx = int(col_id.replace("#", "")) - 1
        if idx < 0 or idx >= len(self.COLS):
            return
        col = self.COLS[idx]

        self.tree.selection_set(row_iid)
        self._on_select()

        if col == 'status':
            self._show_status_menu(event.x_root, event.y_root)
        elif col == 'timer':
            self._toggle_timer()
        elif col == 'photo':
            self._reload_photo()

    def _show_status_menu(self, x, y):
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="(Clear - back to Active)", command=lambda: self._set_status_and_refresh(""))
        menu.add_command(label="Waiting for Material", command=lambda: self._set_status_and_refresh("Waiting for Material"))
        menu.add_command(label="Job On Hold", command=lambda: self._set_status_and_refresh("Job On Hold"))
        try:
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()

    def _set_status_and_refresh(self, status):
        self.status_var.set(status)
        self._on_status_change()

    # ---------------- selection / side panel ----------------
    def _on_select(self, event=None):
        sel = self.tree.selection()
        if not sel:
            return
        order_no = self.row_data.get(sel[0])
        if order_no is None:
            self.timer_btn.state(["disabled"])
            return
        self.timer_btn.state(["!disabled"])
        self.status_var.set(self.app.store.get_status(order_no))
        start, stop = self.app.store.get_timer(order_no)
        self.timer_btn.config(text="Stop Timer" if (start and not stop) else "Start Timer")
        self._show_thumbnail(order_no)

    def _show_thumbnail(self, order_no):
        item_no = self.app.meta[order_no]['item_no']
        cached = self.app.photo_cache.get(order_no)
        if cached is None:
            self.thumb_label.config(image="", text=CHECKING_TEXT)
            self._current_photo = None
            self.app.request_photo_check(order_no, item_no, [self])
            return
        status, path = cached
        self._render_thumbnail(status, path)

    def _render_thumbnail(self, status, path):
        if status == 'has_photo' and path and PIL_OK:
            try:
                img = Image.open(path)
                img.thumbnail((200, 160))
                self._current_photo = ImageTk.PhotoImage(img)
                self.thumb_label.config(image=self._current_photo, text="")
                return
            except Exception:
                pass
        self._current_photo = None
        text = NO_FOLDER_TEXT if status == 'no_folder' else NO_PHOTO_TEXT
        self.thumb_label.config(image="", text=text)

    def on_photo_result(self, order_no, status, path):
        """Called by App once a background photo check completes, if this tab's
        side panel is currently showing that job."""
        sel = self.tree.selection()
        if sel and self.row_data.get(sel[0]) == order_no:
            self._render_thumbnail(status, path)

    def _reload_photo(self):
        sel = self.tree.selection()
        if not sel or self.row_data.get(sel[0]) is None:
            return
        order_no = self.row_data[sel[0]]
        item_no = self.app.meta[order_no]['item_no']
        self.app.photo_cache.pop(order_no, None)
        self.thumb_label.config(image="", text=CHECKING_TEXT)
        self.app.request_photo_check(order_no, item_no, [self])

    def _open_folder(self):
        sel = self.tree.selection()
        if not sel or self.row_data.get(sel[0]) is None:
            return
        order_no = self.row_data[sel[0]]
        item_no = self.app.meta[order_no]['item_no']
        folder = self.app.get_part_folder(item_no)
        if not os.path.isdir(folder):
            messagebox.showwarning("Not found", f"Folder not found:\n{folder}")
            return
        if sys.platform.startswith("win"):
            os.startfile(folder)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", folder])
        else:
            subprocess.Popen(["xdg-open", folder])

    # ---------------- status dropdown ----------------
    def _on_status_change(self, event=None):
        sel = self.tree.selection()
        if not sel or self.row_data.get(sel[0]) is None:
            messagebox.showinfo("No job selected", "Click a job's row in the table first, then set its status.")
            return
        order_no = self.row_data[sel[0]]
        self.app.store.set_status(order_no, self.status_var.get())
        self.refresh()

    # ---------------- timer ----------------
    def _toggle_timer(self):
        sel = self.tree.selection()
        if not sel or self.row_data.get(sel[0]) is None:
            messagebox.showinfo("No job selected", "Click a job's row in the table first, then start its timer.")
            return
        order_no = self.row_data[sel[0]]
        start, stop = self.app.store.get_timer(order_no)

        if not start:
            now = datetime.now()
            self.app.store.start_timer(order_no, now.isoformat())
            self.timer_btn.config(text="Stop Timer")
            self.running_order_no = order_no
            self._tick()
        else:
            start_dt = datetime.fromisoformat(start)
            stop_dt = datetime.now()
            m = self.app.meta[order_no]
            elapsed = self.app.store.log_timesheet(order_no, m['item_no'], m['item_desc'],
                                                     self.title, start_dt, stop_dt)
            self.app.store.clear_timer(order_no)
            self.timer_btn.config(text="Start Timer")
            self.elapsed_label.config(text=f"Logged {elapsed:.2f} hrs")
            self.running_order_no = None
            if self.timer_job:
                self.after_cancel(self.timer_job)
                self.timer_job = None
            self.app.refresh_timesheet_tab()

        self.refresh()

    def _tick(self):
        if self.running_order_no:
            start, stop = self.app.store.get_timer(self.running_order_no)
            if start and not stop:
                elapsed = (datetime.now() - datetime.fromisoformat(start)).total_seconds() / 3600.0
                self.elapsed_label.config(text=f"Running: {elapsed:.2f} hrs")
                self.timer_job = self.after(1000, self._tick)

    def _add_manual_job(self):
        order_no = self.add_entry.get().strip()
        if not order_no:
            return
        if order_no not in self.app.meta:
            messagebox.showwarning("Not found", f"Order # '{order_no}' was not found in the raw data.")
            return
        self.app.store.add_to_framing(order_no)
        self.add_entry.delete(0, tk.END)
        self.app.refresh_all()


class TimesheetTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        cols = ("date", "order_no", "item_no", "item_desc", "queue", "start", "stop", "elapsed")
        headers = ("Date", "Order No", "Item No", "Item Desc", "Queue", "Start", "Stop", "Elapsed Hrs")
        self.tree = ttk.Treeview(self, columns=cols, show="headings")
        for c, h in zip(cols, headers):
            self.tree.heading(c, text=h)
            self.tree.column(c, width=120, anchor=tk.W)
        self.tree.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for i, row in enumerate(self.app.store.get_timesheet()):
            tag = "roweven" if i % 2 == 0 else "rowodd"
            self.tree.insert("", tk.END, values=row, tags=(tag,))
        self.tree.tag_configure("roweven", background=ROW_EVEN)
        self.tree.tag_configure("rowodd", background=ROW_ODD)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Next-Job Dashboard")
        self.geometry("1300x720")

        self.store = Store(DB_PATH)
        self.meta = {}
        self.ops = {}
        self.photo_cache = {}       # order_no -> ('has_photo'|'no_photo'|'no_folder', path_or_None)
        self._photo_lock = threading.Lock()
        self._photo_pending = set()
        self._photo_notify_waiters = {}

        self._build_menu()
        self._build_tabs()
        self._load_settings_defaults()

    def _build_menu(self):
        top = ttk.Frame(self)
        top.pack(fill=tk.X, padx=8, pady=6)
        ttk.Button(top, text="Import Raw Data...", command=self.import_raw_data).pack(side=tk.LEFT)
        self.file_label = ttk.Label(top, text="No file loaded yet.")
        self.file_label.pack(side=tk.LEFT, padx=10)
        ttk.Button(top, text="Refresh Queues", command=self.refresh_all).pack(side=tk.LEFT, padx=10)
        ttk.Button(top, text="Part Folders Setting...", command=self.edit_settings).pack(side=tk.RIGHT)

    def _build_tabs(self):
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)

        self.mach_tab = QueueTab(self.nb, self, "MACH PRIORITY QUEUE", "mach")
        self.mill_tab = QueueTab(self.nb, self, "MILLING PRIORITY QUEUE", "milling")
        self.frame_tab = QueueTab(self.nb, self, "FRAMING PRIORITY QUEUE (auto: 'Frame' in item desc + manual)", "framing")
        self.time_tab = TimesheetTab(self.nb, self)

        self.nb.add(self.mach_tab, text="Mach Priority Queue")
        self.nb.add(self.mill_tab, text="Milling Priority Queue")
        self.nb.add(self.frame_tab, text="Framing Priority Queue")
        self.nb.add(self.time_tab, text="Timesheet")

    def _load_settings_defaults(self):
        if not self.store.get_setting("part_folder_root"):
            self.store.set_setting("part_folder_root", r"H:\My Drive\MANUFACTURING\PROJECTS\PARTS FOLDERS")

    def get_part_folder(self, item_no):
        root = self.store.get_setting("part_folder_root")
        return os.path.join(root, str(item_no)) if item_no else ""

    # ---------------- async photo checking ----------------
    def get_photo_status_text(self, order_no, item_no):
        cached = self.photo_cache.get(order_no)
        if cached is None:
            self.request_photo_check(order_no, item_no, [])
            return CHECKING_TEXT
        status, _ = cached
        return {"has_photo": "Photo", "no_photo": NO_PHOTO_TEXT, "no_folder": NO_FOLDER_TEXT}[status]

    def request_photo_check(self, order_no, item_no, tabs_to_notify):
        with self._photo_lock:
            already_pending = order_no in self._photo_pending
            self._photo_notify_waiters.setdefault(order_no, [])
            self._photo_notify_waiters[order_no].extend(tabs_to_notify)
            if already_pending:
                return
            self._photo_pending.add(order_no)
        folder = self.get_part_folder(item_no)
        t = threading.Thread(target=self._photo_worker, args=(order_no, folder), daemon=True)
        t.start()

    def _photo_worker(self, order_no, folder):
        try:
            if not os.path.isdir(folder):
                status, path = 'no_folder', None
            else:
                img = find_first_image(folder)
                status, path = ('has_photo', img) if img else ('no_photo', None)
        except Exception:
            status, path = 'no_folder', None
        self.after(0, lambda: self._photo_done(order_no, status, path))

    def _photo_done(self, order_no, status, path):
        self.photo_cache[order_no] = (status, path)
        with self._photo_lock:
            self._photo_pending.discard(order_no)
            waiters = self._photo_notify_waiters.pop(order_no, [])
        text = {"has_photo": "Photo", "no_photo": NO_PHOTO_TEXT, "no_folder": NO_FOLDER_TEXT}[status]
        for tab in (self.mach_tab, self.mill_tab, self.frame_tab):
            tab.update_photo_cell(order_no, text)
        for tab in waiters:
            tab.on_photo_result(order_no, status, path)

    # ---------------- import / refresh ----------------
    def import_raw_data(self):
        path = filedialog.askopenfilename(title="Select raw Encompix export",
                                           filetypes=[("Excel files", "*.xlsx *.xlsm")])
        if not path:
            return
        try:
            rows = load_raw_data(path)
            self.meta, self.ops = build_job_index(rows)
        except Exception as e:
            messagebox.showerror("Import failed", str(e))
            return
        self.photo_cache.clear()
        self.file_label.config(text=f"Loaded: {os.path.basename(path)} ({len(rows)} rows, {len(self.meta)} jobs)")
        self.refresh_all()

    def refresh_all(self):
        if not self.meta:
            messagebox.showinfo("No data", "Import a raw data export first.")
            return
        self.mach_tab.refresh()
        self.mill_tab.refresh()
        self.frame_tab.refresh()
        self.refresh_timesheet_tab()

    def refresh_timesheet_tab(self):
        self.time_tab.refresh()

    def edit_settings(self):
        current = self.store.get_setting("part_folder_root")
        new_val = simpledialog.askstring("Part Folders Root Path",
                                          "Folder that contains one subfolder per part number:",
                                          initialvalue=current)
        if new_val:
            self.store.set_setting("part_folder_root", new_val)
            self.photo_cache.clear()
            if self.meta:
                self.refresh_all()


if __name__ == "__main__":
    app = App()
    app.mainloop()
