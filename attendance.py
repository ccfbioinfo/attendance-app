"""
Staff Duty Attendance System v5.9.6
- Admin password now required to add staff via unknown barcode (Fix 1).
- Night shift detection FIXED:
    Priority 1: schedule is night shift (work_end < work_start)
    Priority 2: fallback checkin >= 20:00
- Early-morning checkins (e.g. 07:56) no longer misclassified.
- Logs written to 3 places: primary file, secondary file, SQLite activity_log.
- Confirmation dialog enlarged; Shift Selection font enlarged.
- Scan box focus fixed on restart.
- Removed Import Roster and Shift Code Reference buttons.
- No backup/database path shown in daily log or msgbox.
- On close: writes "Application closing..." to all log destinations.
- v5.9.6: Auto-migration of stale work_schedule rows on startup so colleagues
  who only receive a new .exe (and cannot edit the DB) get corrected shifts.
  set_checkout also snaps stale schedules to the nearest SHIFT_MAP entry.
"""

import sqlite3
import datetime
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import os
import sys
import csv
import re
import threading
import shutil
import traceback

try:
    from openpyxl import load_workbook
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ---------- Configuration ----------
WORK_START = "09:00:00"
WORK_END   = "18:00:00"
CURRENT_YEAR = datetime.date.today().year
STANDARD_HOURS = 8.8
GRACE_MINUTES = 1
GRACE_HOURS = GRACE_MINUTES / 60.0

# ---------- Shift Code Mapping ----------
SHIFT_ENTRIES = [
    ("B", "07:45", "16:33"),
    ("OA", "07:45", "16:33"),
    ("MD", "08:00", "16:48"),
    ("D8", "08:00", "16:48"),
    ("R8", "08:00", "16:48"),
    ("9E", "09:00", "17:48"),
    ("10E", "10:00", "18:48"),
    ("11E", "11:00", "19:48"),
    ("HE", "11:00", "15:24"),
    ("WE", "10:00", "18:48"),
    ("SAT_LA", "08:00", "16:48"),
    ("A", "08:15", "17:03"),
    ("C", "08:15", "17:03"),
    ("SAT_Tech", "08:15", "17:03"),
    ("D_AP", "08:15", "17:03"),
    ("W", "08:30", "17:18"),
    ("S", "08:45", "17:33"),
    ("D", "09:00", "17:48"),
    ("SD", "09:00", "17:48"),
    ("AA1", "09:00", "18:00"),
    ("AA2", "09:00", "17:00"),
    ("P_AP", "09:15", "18:03"),
    ("OB*", "09:15", "18:03"),
    ("OB", "09:45", "18:33"),
    ("R10", "10:00", "18:48"),
    ("N_AP", "10:15", "19:03"),
    ("P_Core", "13:00", "21:48"),
    ("N_Core", "21:30", "08:30"),
]

SHIFT_MAP = {}
for code, start, end in SHIFT_ENTRIES:
    SHIFT_MAP[code] = (start, end)

REST_CODES = ["O", "AL", "SL", "AM AL/ PM SL", "D/ PM NPL", "AA2/ PM SL"]
for code in REST_CODES:
    SHIFT_MAP[code] = None

# ---------- Helper Functions ----------
def pad_time(t):
    if not t:
        return t
    t = t.strip()
    if len(t) == 5 and ':' in t:
        return t + ":00"
    return t

def safe_parse_time(t):
    if not t:
        return None
    try:
        return datetime.datetime.strptime(t.strip(), "%H:%M:%S").time()
    except:
        try:
            return datetime.datetime.strptime(t.strip(), "%H:%M").time()
        except:
            return None

def get_db_path():
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    os.makedirs(base_dir, exist_ok=True)
    return os.path.join(base_dir, 'attendance.db')

DB_PATH = get_db_path()

def get_backup_dir():
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    backup_dir = os.path.join(base_dir, 'backup')
    try:
        os.makedirs(backup_dir, exist_ok=True)
        test_file = os.path.join(backup_dir, 'test.tmp')
        with open(test_file, 'w') as f:
            f.write('test')
        os.remove(test_file)
        return backup_dir
    except:
        if os.name == 'nt':
            appdata = os.getenv('APPDATA')
            if not appdata:
                appdata = os.path.expanduser('~/AppData/Roaming')
            backup_dir = os.path.join(appdata, 'AttendanceSystem', 'backup')
        else:
            backup_dir = os.path.expanduser('~/.local/share/AttendanceSystem/backup')
        os.makedirs(backup_dir, exist_ok=True)
        return backup_dir

def get_secondary_log_dir():
    primary = r"C:\pg\windows\system\logs"
    try:
        os.makedirs(primary, exist_ok=True)
        return primary
    except:
        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        fallback = os.path.join(base_dir, 'logs')
        os.makedirs(fallback, exist_ok=True)
        return fallback

def get_today_log_path():
    backup_dir = get_backup_dir()
    today = datetime.date.today().isoformat()
    return os.path.join(backup_dir, f"{today}.log")

def get_secondary_log_path():
    log_dir = get_secondary_log_dir()
    today = datetime.date.today().isoformat()
    return os.path.join(log_dir, f"{today}.log")

def write_log_to_db(msg):
    try:
        conn = sqlite3.connect(DB_PATH, timeout=5)
        c = conn.cursor()
        c.execute('''
            INSERT INTO activity_log (log_time, log_date, message)
            VALUES (?, ?, ?)
        ''', (
            datetime.datetime.now().strftime('%H:%M:%S'),
            datetime.date.today().isoformat(),
            msg
        ))
        conn.commit()
        conn.close()
    except Exception:
        pass

def write_log_to_file(msg):
    timestamp = datetime.datetime.now().strftime('%H:%M:%S')
    line = f"{timestamp} - {msg}\n"
    try:
        with open(get_today_log_path(), 'a', encoding='utf-8') as f:
            f.write(line)
    except Exception as e:
        print(f"Failed to write primary log: {e}")
    try:
        with open(get_secondary_log_path(), 'a', encoding='utf-8') as f:
            f.write(line)
    except Exception as e:
        print(f"Failed to write secondary log: {e}")
    write_log_to_db(msg)

# ---------- Database Backup ----------
def backup_db():
    try:
        src = DB_PATH
        if not os.path.exists(src):
            return
        backup_dir = get_backup_dir()
        timestamp = datetime.datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
        dest = os.path.join(backup_dir, f'attendance_{timestamp}.db')
        shutil.copy2(src, dest)
        print(f"Backup successful: {dest}")
    except Exception as e:
        print(f"Backup failed: {e}")

def schedule_backup():
    now = datetime.datetime.now()
    target = now.replace(hour=12, minute=0, second=0, microsecond=0)
    if now >= target:
        target += datetime.timedelta(days=1)
    delta = (target - now).total_seconds()
    threading.Timer(delta, backup_and_reschedule).start()

def backup_and_reschedule():
    backup_db()
    schedule_backup()

# ---------- Schema / Data Migrations ----------
def migrate_work_schedule_to_shift_map():
    """
    Repair stale work_schedule rows that no longer match any entry in SHIFT_MAP.

    Runs on every startup; idempotent. Ensures colleagues who only receive a
    new .exe (and cannot edit the DB) get corrected schedules automatically.

    Strategy:
      - Build valid (start, end) pairs from SHIFT_MAP (normalized to HH:MM:SS).
      - For each work_schedule row not in the valid set:
          * Try to snap to nearest SHIFT_MAP entry within 5 minutes (either side).
          * Otherwise leave untouched and log a warning (never corrupt custom rows).
    """
    try:
        valid_pairs = {}
        for code, times in SHIFT_MAP.items():
            if times is None:
                continue
            start, end = times
            valid_pairs[(pad_time(start), pad_time(end))] = code

        if not valid_pairs:
            return

        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT id, staff_id, start_date, end_date, work_start, work_end FROM work_schedule")
        rows = c.fetchall()

        fixed = 0
        warned = 0

        for row_id, staff_id, start_date, end_date, ws, we in rows:
            ws_norm = pad_time(ws)
            we_norm = pad_time(we)

            if (ws_norm, we_norm) in valid_pairs:
                continue  # already valid

            ws_t = safe_parse_time(ws_norm)
            we_t = safe_parse_time(we_norm)
            if ws_t is None or we_t is None:
                write_log_to_file(
                    f"[MIGRATE] work_schedule id={row_id} staff={staff_id} has unparseable times "
                    f"({ws}, {we}); skipping."
                )
                warned += 1
                continue

            ws_min = ws_t.hour * 60 + ws_t.minute
            we_min = we_t.hour * 60 + we_t.minute

            best_code = None
            best_start = None
            best_end = None
            best_delta = None

            for (v_start, v_end), code in valid_pairs.items():
                vs_t = safe_parse_time(v_start)
                ve_t = safe_parse_time(v_end)
                if vs_t is None or ve_t is None:
                    continue
                vs_min = vs_t.hour * 60 + vs_t.minute
                ve_min = ve_t.hour * 60 + ve_t.minute

                d_start = abs(ws_min - vs_min)
                d_end = abs(we_min - ve_min)
                d_start = min(d_start, 1440 - d_start)
                d_end = min(d_end, 1440 - d_end)

                delta = d_start + d_end
                if delta <= 5 and (best_delta is None or delta < best_delta):
                    best_delta = delta
                    best_code = code
                    best_start = v_start
                    best_end = v_end

            if best_code is not None:
                c.execute(
                    "UPDATE work_schedule SET work_start=?, work_end=? WHERE id=?",
                    (best_start, best_end, row_id)
                )
                write_log_to_file(
                    f"[MIGRATE] work_schedule id={row_id} staff={staff_id} "
                    f"({start_date}..{end_date}) snapped {ws_norm}-{we_norm} "
                    f"-> {best_start}-{best_end} ({best_code}), delta={best_delta}min"
                )
                fixed += 1
            else:
                write_log_to_file(
                    f"[MIGRATE] work_schedule id={row_id} staff={staff_id} "
                    f"({start_date}..{end_date}) has stale times {ws_norm}-{we_norm} "
                    f"with no close SHIFT_MAP match; left untouched."
                )
                warned += 1

        conn.commit()
        conn.close()

        if fixed or warned:
            write_log_to_file(
                f"[MIGRATE] work_schedule migration complete: fixed={fixed}, warned={warned}"
            )
    except Exception as e:
        write_log_to_file(f"[MIGRATE] work_schedule migration failed: {e}")

# ---------- Database Setup ----------
def init_db():
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute('''
            CREATE TABLE IF NOT EXISTS staff (
                staff_id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                batch TEXT
            )
        ''')
        c.execute('''
            CREATE TABLE IF NOT EXISTS attendance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                staff_id TEXT NOT NULL,
                date TEXT NOT NULL,
                checkin TEXT,
                checkout TEXT,
                status TEXT,
                leave_reason TEXT,
                shift_code TEXT,
                FOREIGN KEY (staff_id) REFERENCES staff(staff_id),
                UNIQUE(staff_id, date)
            )
        ''')
        c.execute("PRAGMA table_info(attendance)")
        columns = [col[1] for col in c.fetchall()]
        if 'leave_reason' not in columns:
            c.execute("ALTER TABLE attendance ADD COLUMN leave_reason TEXT")
        if 'shift_code' not in columns:
            c.execute("ALTER TABLE attendance ADD COLUMN shift_code TEXT")
        c.execute('''
            CREATE TABLE IF NOT EXISTS work_schedule (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                staff_id TEXT NOT NULL,
                start_date TEXT NOT NULL,
                end_date TEXT NOT NULL,
                work_start TEXT NOT NULL,
                work_end TEXT NOT NULL,
                FOREIGN KEY (staff_id) REFERENCES staff(staff_id),
                UNIQUE(staff_id, start_date, end_date)
            )
        ''')
        c.execute('''
            CREATE TABLE IF NOT EXISTS config (
                key TEXT PRIMARY KEY,
                value TEXT
            )
        ''')
        c.execute('''
            CREATE TABLE IF NOT EXISTS activity_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                log_time TEXT NOT NULL,
                log_date TEXT NOT NULL,
                message TEXT NOT NULL
            )
        ''')
        c.execute('''
            CREATE INDEX IF NOT EXISTS idx_activity_log_date
            ON activity_log (log_date)
        ''')
        c.execute("INSERT OR IGNORE INTO config (key, value) VALUES ('admin_password', 'admin123')")
        conn.commit()
        conn.close()

        # --- Data migration: repair stale work_schedule rows ---
        migrate_work_schedule_to_shift_map()

        return True
    except Exception as e:
        messagebox.showerror("Database Error", f"Failed to initialize database:\n{str(e)}")
        return False

# ---------- Database Helpers ----------
def get_admin_password():
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT value FROM config WHERE key='admin_password'")
        row = c.fetchone()
        conn.close()
        return row[0] if row else 'admin123'
    except:
        return 'admin123'

def set_admin_password(new_password):
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("UPDATE config SET value=? WHERE key='admin_password'", (new_password,))
        conn.commit()
        conn.close()
        return True
    except:
        return False

def check_password(input_pw):
    return input_pw == get_admin_password()

def verify_password(parent=None):
    pw = simpledialog.askstring("Password Required", "Enter admin password:", show='*', parent=parent)
    if pw is None:
        return False
    return check_password(pw)

def get_staff(staff_id):
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT staff_id, name, batch FROM staff WHERE staff_id=?", (staff_id,))
        row = c.fetchone()
        conn.close()
        return row
    except Exception as e:
        write_log_to_file(f"get_staff error: {e}")
        return None

def get_staff_by_name(name):
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT staff_id FROM staff WHERE name=?", (name,))
        row = c.fetchone()
        conn.close()
        return row[0] if row else None
    except Exception as e:
        write_log_to_file(f"get_staff_by_name error: {e}")
        return None

def get_attendance_for_date(staff_id, date_str):
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT checkin, checkout, status, leave_reason, shift_code FROM attendance WHERE staff_id=? AND date=?", (staff_id, date_str))
        row = c.fetchone()
        conn.close()
        return row
    except Exception as e:
        write_log_to_file(f"get_attendance_for_date error: {e}")
        return None

def get_today_attendance(staff_id):
    try:
        today = datetime.date.today().isoformat()
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT checkin, checkout, status, leave_reason, shift_code FROM attendance WHERE staff_id=? AND date=?", (staff_id, today))
        row = c.fetchone()
        conn.close()
        return row
    except Exception as e:
        write_log_to_file(f"get_today_attendance error: {e}")
        return None

def set_checkin(staff_id, time_str, shift_code='', date_str=None):
    if date_str is None:
        date_str = datetime.date.today().isoformat()
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT status FROM attendance WHERE staff_id=? AND date=?", (staff_id, date_str))
        row = c.fetchone()
        existing_status = row[0] if row else ''
        tags = [t.strip() for t in existing_status.split(',') if t.strip()]
        if 'Clocked In' not in tags:
            tags.append('Clocked In')
        new_status = ', '.join(tags) if tags else 'Clocked In'
        c.execute('''
            INSERT OR REPLACE INTO attendance (staff_id, date, checkin, checkout, status, leave_reason, shift_code)
            VALUES (?, ?, ?, NULL, ?, ?, ?)
        ''', (staff_id, date_str, time_str, new_status, '', shift_code))
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        write_log_to_file(f"set_checkin error: {e}")
        return False

def _snap_schedule_to_shift_map(work_start, work_end, staff_id, date_str):
    """
    Given a raw (work_start, work_end) pair from work_schedule, return a
    SHIFT_MAP-aligned pair if within 5 minutes on each side, else return the
    original pair. Logs whenever a snap occurs.
    """
    ws_norm = pad_time(work_start)
    we_norm = pad_time(work_end)

    # Exact match first
    for code, times in SHIFT_MAP.items():
        if times and pad_time(times[0]) == ws_norm and pad_time(times[1]) == we_norm:
            return ws_norm, we_norm

    ws_t = safe_parse_time(ws_norm)
    we_t = safe_parse_time(we_norm)
    if ws_t is None or we_t is None:
        return ws_norm, we_norm

    ws_min = ws_t.hour * 60 + ws_t.minute
    we_min = we_t.hour * 60 + we_t.minute

    best = None  # (delta, start, end, code)
    for code, times in SHIFT_MAP.items():
        if not times:
            continue
        vs_t = safe_parse_time(pad_time(times[0]))
        ve_t = safe_parse_time(pad_time(times[1]))
        if vs_t is None or ve_t is None:
            continue
        vs_min = vs_t.hour * 60 + vs_t.minute
        ve_min = ve_t.hour * 60 + ve_t.minute

        d_start = abs(ws_min - vs_min)
        d_end = abs(we_min - ve_min)
        d_start = min(d_start, 1440 - d_start)
        d_end = min(d_end, 1440 - d_end)

        delta = d_start + d_end
        if delta <= 5 and (best is None or delta < best[0]):
            best = (delta, pad_time(times[0]), pad_time(times[1]), code)

    if best is not None:
        _, s, e, code = best
        write_log_to_file(
            f"[SNAP] staff={staff_id} date={date_str} snapped "
            f"{ws_norm}-{we_norm} -> {s}-{e} ({code}), delta={best[0]}min"
        )
        return s, e

    return ws_norm, we_norm

def set_checkout(staff_id, time_str, leave_reason='', date_str=None):
    if date_str is None:
        date_str = datetime.date.today().isoformat()
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT checkin, status, shift_code FROM attendance WHERE staff_id=? AND date=?", (staff_id, date_str))
        row = c.fetchone()
        if not row:
            conn.close()
            return False
        checkin, status, shift_code = row
        if not checkin:
            conn.close()
            return False

        schedule = get_work_schedule_for_date(staff_id, date_str)
        if schedule:
            work_start, work_end = schedule
            # Guard against stale schedules by snapping to nearest SHIFT_MAP entry
            work_start, work_end = _snap_schedule_to_shift_map(
                work_start, work_end, staff_id, date_str
            )
        else:
            work_start, work_end = WORK_START, WORK_END
        work_start = pad_time(work_start)
        work_end = pad_time(work_end)

        tags = [t.strip() for t in status.split(',') if t.strip()] if status else []

        try:
            ci_dt = datetime.datetime.strptime(checkin, "%H:%M:%S")
            ws_dt = datetime.datetime.strptime(work_start, "%H:%M:%S")
            co_dt = datetime.datetime.strptime(time_str, "%H:%M:%S")
            we_dt = datetime.datetime.strptime(work_end, "%H:%M:%S")

            if we_dt < ws_dt:  # night shift
                if co_dt < ci_dt:
                    co_abs = co_dt + datetime.timedelta(days=1)
                else:
                    co_abs = co_dt
                we_abs = we_dt + datetime.timedelta(days=1)
                checkin_dev = (ci_dt - ws_dt).total_seconds() / 60.0
                checkout_dev = (co_abs - we_abs).total_seconds() / 60.0
            else:
                checkin_dev = (ci_dt - ws_dt).total_seconds() / 60.0
                checkout_dev = (co_dt - we_dt).total_seconds() / 60.0

            if checkin_dev > 0:
                tags.append('Late')
            elif checkin_dev < 0:
                tags.append('Early In')

            if checkout_dev > 0:
                tags.append('Overtime')
            elif checkout_dev < 0:
                tags.append('Early Leave')

            if not any(t in ['Late', 'Early In', 'Overtime', 'Early Leave'] for t in tags):
                tags.append('Normal')

            tags = [t for t in tags if t != 'Clocked In']
            unique_tags = []
            for t in tags:
                if t not in unique_tags:
                    unique_tags.append(t)
            new_status = ', '.join(unique_tags)

            c.execute('''
                UPDATE attendance SET checkout=?, status=?, leave_reason=?
                WHERE staff_id=? AND date=?
            ''', (time_str, new_status, leave_reason, staff_id, date_str))
            conn.commit()
            conn.close()
            return True
        except Exception as e:
            write_log_to_file(f"set_checkout deviation error: {e}")
            conn.close()
            return False
    except Exception as e:
        write_log_to_file(f"set_checkout error: {e}")
        return False

def override_checkin(staff_id, time_str, shift_code=''):
    try:
        today = datetime.date.today().isoformat()
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute('''
            UPDATE attendance SET checkin=?, checkout=NULL, status=?, leave_reason='', shift_code=?
            WHERE staff_id=? AND date=?
        ''', (time_str, 'Override', shift_code, staff_id, today))
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        write_log_to_file(f"override_checkin error: {e}")
        return False

def upsert_work_schedule(staff_id, start_date, end_date, work_start, work_end):
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute('''
            INSERT OR REPLACE INTO work_schedule (staff_id, start_date, end_date, work_start, work_end)
            VALUES (?, ?, ?, ?, ?)
        ''', (staff_id, start_date, end_date, work_start, work_end))
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        write_log_to_file(f"upsert_work_schedule error: {e}")
        return False

def get_work_schedule_for_date(staff_id, date_str):
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute('''
            SELECT work_start, work_end
            FROM work_schedule
            WHERE staff_id = ? AND ? BETWEEN start_date AND end_date
            ORDER BY start_date DESC LIMIT 1
        ''', (staff_id, date_str))
        row = c.fetchone()
        conn.close()
        return row if row else None
    except Exception as e:
        write_log_to_file(f"get_work_schedule_for_date error: {e}")
        return None

def calculate_work_hours(checkin_str, checkout_str):
    try:
        ci = datetime.datetime.strptime(checkin_str, "%H:%M:%S")
        co = datetime.datetime.strptime(checkout_str, "%H:%M:%S")
        if co <= ci:
            co += datetime.timedelta(days=1)
        delta = co - ci
        return delta.total_seconds() / 3600.0
    except:
        return 0.0

# ---------- Night Shift Detection (FIXED) ----------
def get_active_night_shift(staff_id):
    """
    Find any unfinished night shift record for this staff.

    Night shift detection (priority order):
    1. If the schedule for that date is a night shift (work_end < work_start)
       and checkin exists but checkout is empty -> night shift.
    2. Fallback: if no night schedule, treat checkin >= 20:00 as night shift.

    This prevents early-morning checkins (e.g. 07:56) from being
    misclassified as night shift.
    """
    today = datetime.date.today()
    for offset in [1, 0]:  # yesterday first, then today
        date = today - datetime.timedelta(days=offset)
        date_str = date.isoformat()
        try:
            conn = sqlite3.connect(DB_PATH)
            c = conn.cursor()
            c.execute("SELECT checkin, checkout FROM attendance WHERE staff_id=? AND date=?", (staff_id, date_str))
            row = c.fetchone()
            conn.close()

            if not row:
                continue
            checkin, checkout = row
            if not checkin or checkout:
                continue  # no checkin or already checked out

            # --- Priority 1: Check schedule ---
            schedule = get_work_schedule_for_date(staff_id, date_str)
            if schedule:
                work_start, work_end = schedule
                ws = safe_parse_time(work_start)
                we = safe_parse_time(work_end)
                if ws and we and we < ws:
                    write_log_to_file(f"[NIGHT] Active night shift (schedule) found: staff={staff_id}, date={date_str}, checkin={checkin}")
                    return date_str, checkin

            # --- Priority 2: Fallback by checkin time >= 20:00 ---
            ci_time = safe_parse_time(checkin)
            if ci_time and ci_time >= datetime.time(20, 0):
                write_log_to_file(f"[NIGHT] Active night shift (time) found: staff={staff_id}, date={date_str}, checkin={checkin}")
                return date_str, checkin

        except Exception as e:
            write_log_to_file(f"get_active_night_shift error: {e}")
    return None, None

# ---------- GUI Application ----------
class AttendanceApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Staff Attendance System v5.9.6")
        self.root.geometry("750x600")
        self.confirm_dialog = None
        self.current_staff_id = None
        self.current_name = None
        self.current_batch = None
        self.create_widgets()
        self.barcode_entry.bind("<Return>", self.on_barcode_scan)
        self.update_status()
        schedule_backup()

        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.root.bind("<FocusIn>", self.on_window_focus)
        self.root.after(500, self.focus_scan_box)

    def focus_scan_box(self):
        try:
            if str(self.barcode_entry.cget('state')) == 'disabled':
                self.barcode_entry.config(state=tk.NORMAL)
            self.barcode_entry.focus_set()
            self.root.lift()
        except Exception as e:
            write_log_to_file(f"focus_scan_box error: {e}")

    def on_window_focus(self, event=None):
        try:
            if self.confirm_dialog is not None:
                try:
                    if self.confirm_dialog.winfo_exists():
                        return
                except:
                    self.confirm_dialog = None
            if str(self.barcode_entry.cget('state')) == 'disabled':
                self.barcode_entry.config(state=tk.NORMAL)
            self.barcode_entry.focus_set()
        except:
            pass

    def create_widgets(self):
        top_frame = ttk.LabelFrame(self.root, text="Scan Barcode", padding=10)
        top_frame.pack(fill=tk.X, padx=10, pady=5)

        ttk.Label(top_frame, text="Scan / Enter Staff ID:", font=("Arial", 14, "bold")).grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        self.barcode_entry = ttk.Entry(top_frame, width=40, font=("Arial", 16))
        self.barcode_entry.grid(row=0, column=1, padx=5, pady=5, ipady=6)
        self.barcode_entry.focus_set()

        self.scan_btn = ttk.Button(top_frame, text="Process Scan", command=self.on_barcode_scan)
        self.scan_btn.grid(row=0, column=2, padx=5, pady=5)

        info_frame = ttk.LabelFrame(self.root, text="Staff Info", padding=10)
        info_frame.pack(fill=tk.X, padx=10, pady=5)

        self.name_var = tk.StringVar(value="")
        self.batch_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="Ready")

        ttk.Label(info_frame, text="Name:").grid(row=0, column=0, sticky=tk.W, padx=5)
        ttk.Label(info_frame, textvariable=self.name_var).grid(row=0, column=1, sticky=tk.W, padx=5)
        ttk.Label(info_frame, text="Batch:").grid(row=1, column=0, sticky=tk.W, padx=5)
        ttk.Label(info_frame, textvariable=self.batch_var).grid(row=1, column=1, sticky=tk.W, padx=5)
        ttk.Label(info_frame, text="Status:").grid(row=2, column=0, sticky=tk.W, padx=5)
        ttk.Label(info_frame, textvariable=self.status_var).grid(row=2, column=1, sticky=tk.W, padx=5)

        btn_frame = ttk.Frame(self.root)
        btn_frame.pack(fill=tk.X, padx=10, pady=5)

        ttk.Button(btn_frame, text="Add / Edit Staff", command=self.manage_staff).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Monthly Exceptions", command=self.show_monthly_summary).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Full Monthly Report", command=self.export_full_monthly_report).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="View Daily Log", command=self.view_daily_log).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Change Password", command=self.change_password).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Exit", command=self.exit_app).pack(side=tk.RIGHT, padx=5)

        log_frame = ttk.LabelFrame(self.root, text="Recent Activity", padding=10)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        self.log_text = tk.Text(log_frame, height=10, state=tk.DISABLED)
        self.log_text.pack(fill=tk.BOTH, expand=True)

        status_bar = ttk.Frame(self.root)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        self.status_bar_label = ttk.Label(status_bar, text="Ready", font=("Arial", 9), foreground="gray")
        self.status_bar_label.pack(side=tk.LEFT, padx=10, pady=2)

        self.log_message("Application started.")

    def log_message(self, msg):
        try:
            self.log_text.config(state=tk.NORMAL)
            timestamp = datetime.datetime.now().strftime('%H:%M:%S')
            full_msg = f"{timestamp} - {msg}\n"
            self.log_text.insert(tk.END, full_msg)
            self.log_text.see(tk.END)
