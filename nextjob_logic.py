"""
nextjob_logic.py
Core logic for the Next-Job Dashboard: parsing the Encompix raw export,
classifying jobs per work center, and persisting status/timer data across
daily re-imports. No GUI code here on purpose, so it can be tested and
reused independently of tkinter.
"""
import sqlite3
import os
from datetime import datetime
from openpyxl import load_workbook

DB_FILENAME = "dashboard_data.db"

RAW_COLS = {
    'priority': 1, 'planning_note': 2, 'lead_planning_note': 3, 'osp_by_date': 4,
    'req_date': 5, 'order_no': 6, 'item_no': 7, 'item_desc': 8, 'rev': 9,
    'op_qty_mfg': 10, 'not_comp': 11, 'oper_no': 12, 'work_ctr': 13, 'op_desc': 14,
    'date_op_comp': 15, 'op_qty_complete': 16, 'planned_hrs': 17, 'sched_time': 18,
}


# ============================================================
# Raw data parsing
# ============================================================
def load_raw_data(path):
    """Read the raw Encompix export and return a list of dict rows."""
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    headers = [c.value for c in ws[1]]
    col_index = {h: i for i, h in enumerate(headers)}

    def get(row, key):
        idx = col_index.get(key)
        return row[idx] if idx is not None else None

    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        order_no = get(row, 'order-no')
        if not order_no:
            continue
        rows.append({
            'order_no': str(order_no).strip(),
            'item_no': get(row, 'item-no'),
            'item_desc': get(row, 'item-desc'),
            'osp_by_date': get(row, 'OSP by Date'),
            'req_date': get(row, 'req-date'),
            'not_comp': (get(row, 'notComp') or '').strip(),
            'oper_no': get(row, 'oper-no'),
            'work_ctr': (get(row, 'work-ctr') or '').strip(),
            'sched_time': get(row, 'Sched Time'),
            'planning_note': get(row, 'Planning Note'),
        })
    return rows


def build_job_index(raw_rows):
    """
    Returns (meta, ops):
      meta[order_no] = {item_no, item_desc, osp_by_date, req_date, planning_note}
      ops[order_no]  = list of dicts sorted by oper_no: {oper_no, work_ctr, not_comp, sched_time}
    """
    meta = {}
    ops = {}
    for r in raw_rows:
        order_no = r['order_no']
        if order_no not in meta:
            meta[order_no] = {
                'item_no': r['item_no'],
                'item_desc': r['item_desc'],
                'osp_by_date': r['osp_by_date'],
                'req_date': r['req_date'],
                'planning_note': r['planning_note'],
            }
            ops[order_no] = []
        ops[order_no].append({
            'oper_no': r['oper_no'],
            'work_ctr': r['work_ctr'],
            'not_comp': r['not_comp'],
            'sched_time': r['sched_time'],
        })

    for order_no in ops:
        ops[order_no].sort(key=lambda o: (o['oper_no'] if o['oper_no'] is not None else 0))

    return meta, ops


def classify_job(order_no, target_work_ctr, ops):
    """
    Returns (classification, sched_time) where classification is one of:
      'ACTIVE'    - target op is open (NotComp) and prior op is Comp (or none) -> ready now
      'UPCOMING'  - target op is open but the prior op is still NotComp -> not ready yet
      None        - job doesn't have this work center, or that op is already Comp
    """
    job_ops = ops.get(order_no)
    if not job_ops:
        return None, None

    target_idx = None
    for i, op in enumerate(job_ops):
        if (op['work_ctr'] or '').upper() == target_work_ctr.upper():
            target_idx = i
            break

    if target_idx is None:
        return None, None

    target_op = job_ops[target_idx]
    sched_time = target_op['sched_time']

    if (target_op['not_comp'] or '').upper() != 'NOTCOMP':
        return None, sched_time  # already run, not relevant

    if target_idx == 0:
        return 'ACTIVE', sched_time

    prior_op = job_ops[target_idx - 1]
    if (prior_op['not_comp'] or '').upper() == 'COMP':
        return 'ACTIVE', sched_time
    else:
        return 'UPCOMING', sched_time


def _osp_sort_key(order_no, meta):
    d = meta.get(order_no, {}).get('osp_by_date')
    if isinstance(d, datetime):
        return d
    return datetime.max


def is_framing_job(item_desc):
    """Auto-detect framing jobs: 2MILLING work center + 'Frame' in the item description."""
    return bool(item_desc) and 'FRAME' in str(item_desc).upper()


def build_queue(target_work_ctr, meta, ops, store, restrict_to=None, exclude=None):
    """
    Classify every job (or only those in restrict_to, for manual/hybrid queues like
    Framing) against target_work_ctr, and split into active/waiting/hold/upcoming
    lists, each sorted by OSP by Date ascending. `exclude` is an optional callable
    (order_no) -> bool; matching jobs are skipped entirely (used to pull auto-detected
    Framing jobs out of the Milling queue).
    """
    active, waiting, hold, upcoming = [], [], [], []
    keys = restrict_to if restrict_to is not None else meta.keys()

    for order_no in keys:
        if exclude and exclude(order_no):
            continue
        cls, sched_time = classify_job(order_no, target_work_ctr, ops)
        if cls is None:
            if restrict_to is not None:
                # manually-added job whose target op isn't open (e.g. already run) -
                # keep it visible as Active so a manual add is never silently dropped.
                cls = 'ACTIVE'
            else:
                continue
        status = store.get_status(order_no)
        entry = (order_no, sched_time)
        if status == 'Waiting for Material':
            waiting.append(entry)
        elif status == 'Job On Hold':
            hold.append(entry)
        elif cls == 'ACTIVE':
            active.append(entry)
        else:
            upcoming.append(entry)

    for lst in (active, waiting, hold, upcoming):
        lst.sort(key=lambda e: _osp_sort_key(e[0], meta))

    return {'active': active, 'waiting': waiting, 'hold': hold, 'upcoming': upcoming}


def build_milling_queue(meta, ops, store):
    """Milling queue, excluding jobs that auto-qualify as Framing (they show there instead)."""
    manual_framing = set(store.get_framing_list())

    def excl(order_no):
        return is_framing_job(meta[order_no]['item_desc']) or order_no in manual_framing

    return build_queue('2MILLING', meta, ops, store, exclude=excl)


def build_framing_queue(meta, ops, store):
    """Framing queue = auto-detected ('Frame' in item desc, on 2MILLING) UNION manual adds."""
    manual = set(store.get_framing_list())
    auto = {o for o in meta if is_framing_job(meta[o]['item_desc'])}
    keys = manual | auto
    return build_queue('2MILLING', meta, ops, store, restrict_to=keys)


# ============================================================
# Persistent store (SQLite) - status, timers, framing list, settings
# ============================================================
class Store:
    def __init__(self, db_path):
        self.conn = sqlite3.connect(db_path)
        self._init_schema()

    def _init_schema(self):
        c = self.conn.cursor()
        c.execute("""CREATE TABLE IF NOT EXISTS status_store (
                        order_no TEXT PRIMARY KEY,
                        status TEXT,
                        start_time TEXT,
                        stop_time TEXT
                     )""")
        c.execute("""CREATE TABLE IF NOT EXISTS framing_list (
                        order_no TEXT PRIMARY KEY
                     )""")
        c.execute("""CREATE TABLE IF NOT EXISTS timesheet (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        date TEXT, order_no TEXT, item_no TEXT, item_desc TEXT,
                        queue TEXT, start_time TEXT, stop_time TEXT, elapsed_hours REAL
                     )""")
        c.execute("""CREATE TABLE IF NOT EXISTS settings (
                        key TEXT PRIMARY KEY, value TEXT
                     )""")
        self.conn.commit()

    # ---- status ----
    def get_status(self, order_no):
        row = self.conn.execute("SELECT status FROM status_store WHERE order_no=?", (order_no,)).fetchone()
        return row[0] if row and row[0] else ""

    def set_status(self, order_no, status):
        self.conn.execute("""INSERT INTO status_store (order_no, status) VALUES (?, ?)
                              ON CONFLICT(order_no) DO UPDATE SET status=excluded.status""",
                           (order_no, status))
        self.conn.commit()

    # ---- timer ----
    def get_timer(self, order_no):
        row = self.conn.execute("SELECT start_time, stop_time FROM status_store WHERE order_no=?",
                                 (order_no,)).fetchone()
        if not row:
            return None, None
        return row[0], row[1]

    def start_timer(self, order_no, start_iso):
        self.conn.execute("""INSERT INTO status_store (order_no, start_time, stop_time) VALUES (?, ?, NULL)
                              ON CONFLICT(order_no) DO UPDATE SET start_time=excluded.start_time, stop_time=NULL""",
                           (order_no, start_iso))
        self.conn.commit()

    def clear_timer(self, order_no):
        self.conn.execute("UPDATE status_store SET start_time=NULL, stop_time=NULL WHERE order_no=?", (order_no,))
        self.conn.commit()

    # ---- framing manual list ----
    def add_to_framing(self, order_no):
        self.conn.execute("INSERT OR IGNORE INTO framing_list (order_no) VALUES (?)", (order_no,))
        self.conn.commit()

    def get_framing_list(self):
        return [r[0] for r in self.conn.execute("SELECT order_no FROM framing_list").fetchall()]

    # ---- timesheet ----
    def log_timesheet(self, order_no, item_no, item_desc, queue, start_dt, stop_dt):
        elapsed = round((stop_dt - start_dt).total_seconds() / 3600.0, 2)
        self.conn.execute("""INSERT INTO timesheet (date, order_no, item_no, item_desc, queue,
                              start_time, stop_time, elapsed_hours) VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                           (start_dt.date().isoformat(), order_no, item_no, item_desc, queue,
                            start_dt.isoformat(), stop_dt.isoformat(), elapsed))
        self.conn.commit()
        return elapsed

    def get_timesheet(self):
        return self.conn.execute("""SELECT date, order_no, item_no, item_desc, queue,
                                     start_time, stop_time, elapsed_hours FROM timesheet
                                     ORDER BY start_time DESC""").fetchall()

    # ---- settings ----
    def get_setting(self, key, default=""):
        row = self.conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        return row[0] if row else default

    def set_setting(self, key, value):
        self.conn.execute("""INSERT INTO settings (key, value) VALUES (?, ?)
                              ON CONFLICT(key) DO UPDATE SET value=excluded.value""", (key, value))
        self.conn.commit()

    def close(self):
        self.conn.close()


def find_first_image(folder_path):
    """Return the path of the first image file (alphabetical) in folder_path, or None."""
    if not folder_path or not os.path.isdir(folder_path):
        return None
    exts = ('.jpg', '.jpeg', '.png', '.bmp', '.gif')
    for name in sorted(os.listdir(folder_path)):
        if name.lower().endswith(exts):
            return os.path.join(folder_path, name)
    return None
