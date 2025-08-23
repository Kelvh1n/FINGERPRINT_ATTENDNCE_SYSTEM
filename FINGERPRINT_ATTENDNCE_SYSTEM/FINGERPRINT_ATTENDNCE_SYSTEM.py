"""
fingerprint_attendance_app.py

Student Fingerprint Attendance System (Tkinter + ttk + Excel + Serial)

- Excel file: student.xlsx, sheet: Students
- Student images: student images/ (auto-created)
- Pages: Home, Register, Edit, View Attendance, Take Attendance
- Connectivity panel: Show COM Devices, Refresh, Disconnect, Wipe fingerprints
- Serial protocol over COM/Bluetooth:
    ENROLL  -> expects ENROLL_OK:<id> or ENROLL_FAIL:<reason>
    VERIFY  -> expects VERIFY:<id> (0 if no match)
    WIPE    -> expects WIPE_OK or WIPE_FAIL:<reason>

Requirements:
    pip install pyserial openpyxl pillow
"""

import os
import shutil
import threading
import queue
import time
from datetime import datetime, date
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import StringVar
from tkinter import ttk

# ---------- Configuration ----------
EXCEL_FILE = "student.xlsx"          # exact name per your request
SHEET_NAME = "Students"
IMAGE_FOLDER = "student images"
SERIAL_BAUD = 115200
VERIFY_INTERVAL_SEC = 4
AUTOCONNECT_NAME = "FINGERPRINTIO"
# -----------------------------------

# Ensure images folder exists
os.makedirs(IMAGE_FOLDER, exist_ok=True)

# ---------- External libraries ----------
try:
    import serial
    import serial.tools.list_ports
except Exception as exc:
    raise RuntimeError("pyserial is required. Install with: pip install pyserial") from exc

try:
    from openpyxl import Workbook, load_workbook
except Exception as exc:
    raise RuntimeError("openpyxl is required. Install with: pip install openpyxl") from exc


# ---------- Serial Manager ----------
class SerialManager:
    def __init__(self):
        self.ser = None
        self._alive = False
        self._reader = None
        self._queue = queue.Queue()
        self._lock = threading.Lock()

    @staticmethod
    def list_ports():
        return list(serial.tools.list_ports.comports())

    def connect(self, port, baud=SERIAL_BAUD, timeout=1):
        self.disconnect()
        self.ser = serial.Serial(port, baud, timeout=timeout)
        self._alive = True
        self._reader = threading.Thread(target=self._read_loop, daemon=True)
        self._reader.start()

    def disconnect(self):
        self._alive = False
        if self._reader:
            self._reader.join(timeout=0.8)
        if self.ser:
            try:
                self.ser.close()
            except Exception:
                pass
        self.ser = None

    def is_connected(self):
        return bool(self.ser and self.ser.is_open)

    def send(self, text_line: str):
        if not self.is_connected():
            raise RuntimeError("Serial not connected")
        data = (text_line.strip() + "\n").encode("utf-8")
        with self._lock:
            self.ser.write(data)

    def _read_loop(self):
        while self._alive and self.ser and self.ser.is_open:
            try:
                raw = self.ser.readline()
                if not raw:
                    continue
                s = raw.decode("utf-8", errors="replace").strip()
                if s:
                    self._queue.put(s)
            except Exception:
                time.sleep(0.1)

    def incoming(self):
        return self._queue


# ---------- Excel helpers ----------
def ensure_workbook():
    """Create student.xlsx + Students sheet + base headers if missing."""
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET_NAME
        ws.append(["Name", "MatricNo", "Email", "Phone", "FingerID", "AttendancePercent", "Eligible"])
        wb.save(EXCEL_FILE)
    else:
        wb = load_workbook(EXCEL_FILE)
        if SHEET_NAME not in wb.sheetnames:
            ws = wb.create_sheet(SHEET_NAME)
            ws.append(["Name", "MatricNo", "Email", "Phone", "FingerID", "AttendancePercent", "Eligible"])
            wb.save(EXCEL_FILE)


def open_workbook():
    ensure_workbook()
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]
    return wb, ws


def get_header_row(ws):
    return [c.value for c in ws[1]]


def get_column_index_by_name(ws, name):
    headers = get_header_row(ws)
    for idx, h in enumerate(headers, start=1):
        if str(h).strip() == str(name).strip():
            return idx
    return None


def find_student_row_by_matric(ws, matric):
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=2).value  # MatricNo is 2nd
        if val is None:
            continue
        if str(val).strip() == str(matric).strip():
            return r
    return None


def add_student_to_excel(name, matric, email, phone, finger_id):
    wb, ws = open_workbook()
    if find_student_row_by_matric(ws, matric):
        raise ValueError("A student with that MatricNo already exists.")
    ws.append([name, matric, email, phone, finger_id, 0, "Not Eligible"])
    wb.save(EXCEL_FILE)


def update_student_in_excel(matric, name=None, email=None, phone=None, finger_id=None):
    wb, ws = open_workbook()
    row = find_student_row_by_matric(ws, matric)
    if not row:
        raise ValueError("MatricNo not found.")
    if name is not None:
        ws.cell(row=row, column=1, value=name)
    if email is not None:
        ws.cell(row=row, column=3, value=email)
    if phone is not None:
        ws.cell(row=row, column=4, value=phone)
    if finger_id is not None:
        ws.cell(row=row, column=5, value=finger_id)
    wb.save(EXCEL_FILE)


def delete_student_from_excel(matric):
    wb, ws = open_workbook()
    row = find_student_row_by_matric(ws, matric)
    if not row:
        raise ValueError("MatricNo not found.")
    ws.delete_rows(row, 1)
    wb.save(EXCEL_FILE)


def ensure_date_column(ws, date_str):
    """
    Ensure a date column exists immediately BEFORE AttendancePercent.
    Return its 1-based column index.
    """
    headers = get_header_row(ws)
    # If date already present:
    if date_str in headers:
        return headers.index(date_str) + 1

    # Ensure AttendancePercent exists:
    if "AttendancePercent" not in headers:
        ws.cell(row=1, column=len(headers) + 1, value="AttendancePercent")
        ws.cell(row=1, column=len(headers) + 2, value="Eligible")
        headers = get_header_row(ws)

    attend_idx = headers.index("AttendancePercent") + 1
    ws.insert_cols(attend_idx)
    ws.cell(row=1, column=attend_idx, value=date_str)
    return attend_idx


def count_students_and_present_today():
    wb, ws = open_workbook()
    total = 0
    present = 0
    date_str = date.today().isoformat()
    headers = get_header_row(ws)
    date_idx = headers.index(date_str) + 1 if date_str in headers else None
    for r in range(2, ws.max_row + 1):
        name = ws.cell(row=r, column=1).value
        matric = ws.cell(row=r, column=2).value
        if any([name, matric]):  # consider row valid if has at least Name/Matric
            total += 1
            if date_idx:
                if ws.cell(row=r, column=date_idx).value:
                    present += 1
    return total, present


def compute_daily_summary():
    """
    Build a per-day summary based on date-like columns (YYYY-MM-DD).
    Returns: total_students, [ (date_str, present, absent, pct_present), ... ] sorted by date desc.
    """
    wb, ws = open_workbook()
    headers = get_header_row(ws)

    # total valid students (have at least Name or Matric)
    total = 0
    for r in range(2, ws.max_row + 1):
        if ws.cell(row=r, column=1).value or ws.cell(row=r, column=2).value:
            total += 1

    # find date columns
    date_cols = []
    for idx, h in enumerate(headers, start=1):
        if isinstance(h, str) and len(h) == 10 and h.count("-") == 2:
            date_cols.append((h, idx))

    summary = []
    for dstr, cidx in date_cols:
        present = 0
        for r in range(2, ws.max_row + 1):
            # count only valid student rows
            if not (ws.cell(row=r, column=1).value or ws.cell(row=r, column=2).value):
                continue
            if ws.cell(row=r, column=cidx).value:
                present += 1
        absent = max(0, total - present)
        pct = round((present / total) * 100.0, 1) if total else 0.0
        summary.append((dstr, present, absent, pct))

    # sort latest first (ISO date strings sort correctly)
    summary.sort(key=lambda x: x[0], reverse=True)
    return total, summary


def mark_attendance_by_finger_id(finger_id):
    """
    Mark attendance for student matching finger_id.
    Returns tuple: (matric, name, marked_bool, message)
    """
    wb, ws = open_workbook()

    # 1) Ensure core headers exist
    must_have = ["Name", "MatricNo", "Email", "Phone", "FingerID", "AttendancePercent", "Eligible"]
    headers = get_header_row(ws)
    changed = False
    for h in must_have:
        if h not in headers:
            ws.cell(row=1, column=len(headers) + 1, value=h)
            headers.append(h)
            changed = True
    if changed:
        wb.save(EXCEL_FILE)

    # 2) Recompute indices (must not be None)
    headers = get_header_row(ws)
    finger_col = get_column_index_by_name(ws, "FingerID")
    attend_col = get_column_index_by_name(ws, "AttendancePercent")
    if attend_col is None:
        ws.cell(row=1, column=len(headers) + 1, value="AttendancePercent")
        ws.cell(row=1, column=len(headers) + 2, value="Eligible")
        wb.save(EXCEL_FILE)
        headers = get_header_row(ws)
        attend_col = get_column_index_by_name(ws, "AttendancePercent")
    if finger_col is None or attend_col is None:
        return None, None, False, "Required columns missing (FingerID/AttendancePercent)."

    # 3) Ensure today's column exists (inserted before AttendancePercent)
    date_str = date.today().isoformat()
    date_col = ensure_date_column(ws, date_str)
    headers = get_header_row(ws)
    finger_col = get_column_index_by_name(ws, "FingerID")
    attend_col = get_column_index_by_name(ws, "AttendancePercent")
    date_col = get_column_index_by_name(ws, date_str)
    if finger_col is None or attend_col is None or date_col is None:
        return None, None, False, "Unable to prepare date/attendance columns."

    # 4) Find student row by FingerID
    matched_row = None
    target = str(finger_id).strip()
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=finger_col).value
        if val is None:
            continue
        if str(val).strip() == target:
            matched_row = r
            break

    if not matched_row:
        return None, None, False, f"No student with fingerprint ID {finger_id}"

    # 5) If already signed today
    if ws.cell(row=matched_row, column=date_col).value:
        matric = ws.cell(row=matched_row, column=2).value
        name = ws.cell(row=matched_row, column=1).value
        return matric, name, False, "Already signed today"

    # 6) Mark time
    tstr = datetime.now().strftime("%H:%M:%S")
    ws.cell(row=matched_row, column=date_col, value=tstr)

    # 7) Recompute percent (5% per attended day; cap 100)
    headers = get_header_row(ws)
    finger_col = get_column_index_by_name(ws, "FingerID")
    attend_col = get_column_index_by_name(ws, "AttendancePercent")

    attended = 0
    for c in range(finger_col + 1, attend_col):
        hdr = headers[c - 1]
        if isinstance(hdr, str) and len(hdr) == 10 and hdr.count("-") == 2:
            if ws.cell(row=matched_row, column=c).value:
                attended += 1
    percent = min(100, attended * 5)
    ws.cell(row=matched_row, column=attend_col, value=percent)
    ws.cell(row=matched_row, column=attend_col + 1, value=("Eligible" if percent >= 75 else "Not Eligible"))

    wb.save(EXCEL_FILE)
    matric = ws.cell(row=matched_row, column=2).value
    name = ws.cell(row=matched_row, column=1).value
    return matric, name, True, f"Marked at {tstr}"


# ---------- GUI ----------
class AttendanceApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Student Fingerprint Attendance")
        self.root.geometry("1100x720")

        ensure_workbook()

        self.serial = SerialManager()
        self.msg_queue = self.serial.incoming()

        self._setup_style()

        # Layout
        self.sidebar = tk.Frame(self.root, width=260, bg="#0f1724")
        self.sidebar.pack(side=tk.LEFT, fill=tk.Y)
        self.main = tk.Frame(self.root, bg="#f8fafc")
        self.main.pack(side=tk.RIGHT, expand=True, fill=tk.BOTH)

        self.conn_label_var = StringVar(value="Not connected")

        self._build_sidebar()
        self.pages = {}
        self._build_pages()
        self.current = None
        self.show_home()

        # timers
        self.root.after(200, self._process_serial_messages)
        self.root.after(1000, self._update_home_stats)

    def _setup_style(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Title.TLabel", font=("Segoe UI", 16, "bold"), background="#f8fafc", foreground="#0f1724")
        style.configure("Sub.TLabel", font=("Segoe UI", 10), background="#f8fafc", foreground="#334155")
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), foreground="#ffffff", background="#0ea5a4")
        style.map("Accent.TButton", background=[("active", "#089191")])
        style.configure("TButton", font=("Segoe UI", 10))
        style.configure("Treeview", rowheight=26, font=("Segoe UI", 10))

    def _build_sidebar(self):
        tk.Label(self.sidebar, text="Attendance System", bg="#0f1724", fg="#ffffff", font=("Segoe UI", 16, "bold")).pack(pady=(18, 4))
        tk.Label(self.sidebar, text="by Kingdom Techs", bg="#0f1724", fg="#94a3b8", font=("Segoe UI", 11,"bold")).pack(pady=(0, 14))

        ttk.Button(self.sidebar, text="Home", style="Accent.TButton", command=self.show_home).pack(fill=tk.X, padx=12, pady=6)
        ttk.Button(self.sidebar, text="Register Student", command=self.show_register).pack(fill=tk.X, padx=12, pady=6)
        ttk.Button(self.sidebar, text="Edit Student", command=self.show_edit).pack(fill=tk.X, padx=12, pady=6)
        ttk.Button(self.sidebar, text="View Attendance", command=self.show_view).pack(fill=tk.X, padx=12, pady=6)
        ttk.Button(self.sidebar, text="Take Attendance", command=self.show_take).pack(fill=tk.X, padx=12, pady=6)

        tk.Frame(self.sidebar, height=2, bg="#1e293b").pack(fill=tk.X, pady=(16, 8))
        tk.Label(self.sidebar, text="Connectivity", bg="#0f1724", fg="#94a3b8").pack(pady=(8, 6))

        ttk.Button(self.sidebar, text="Show COM Devices", command=self.show_ports).pack(fill=tk.X, padx=12, pady=6)
        ttk.Button(self.sidebar, text="Refresh (Auto-connect)", command=self.refresh_ports).pack(fill=tk.X, padx=12, pady=6)
        ttk.Button(self.sidebar, text="Disconnect", command=self.disconnect_serial).pack(fill=tk.X, padx=12, pady=6)
        ttk.Button(self.sidebar, text="Wipe fingerprints", command=self.wipe_fingerprints).pack(fill=tk.X, padx=12, pady=(6, 10))

        tk.Label(self.sidebar, textvariable=self.conn_label_var, bg="#0f1724", fg="#86efac").pack(pady=(4, 12))

    def _build_pages(self):
        self.pages["home"] = HomePage(self.main, self)
        self.pages["register"] = RegisterPage(self.main, self)
        self.pages["edit"] = EditPage(self.main, self)
        self.pages["view"] = ViewAttendancePage(self.main, self)
        self.pages["take"] = TakeAttendancePage(self.main, self)

    def _hide_all(self):
        for p in self.pages.values():
            p.frame.pack_forget()

    def show_home(self):
        self._hide_all()
        self.pages["home"].frame.pack(fill=tk.BOTH, expand=True)
        self.current = "home"
        # immediate refresh when landing on Home
        total, present = count_students_and_present_today()
        self.pages["home"].set_stats(total, present)
        self.pages["home"].refresh_daily()

    def show_register(self):
        self._hide_all()
        self.pages["register"].frame.pack(fill=tk.BOTH, expand=True)
        self.current = "register"

    def show_edit(self):
        self._hide_all()
        self.pages["edit"].frame.pack(fill=tk.BOTH, expand=True)
        self.current = "edit"

    def show_view(self):
        self._hide_all()
        self.pages["view"].refresh_table()
        self.pages["view"].frame.pack(fill=tk.BOTH, expand=True)
        self.current = "view"

    def show_take(self):
        self._hide_all()
        self.pages["take"].frame.pack(fill=tk.BOTH, expand=True)
        self.current = "take"

    # -------- Connectivity actions --------
    def show_ports(self):
        PortsWindow(self)

    def refresh_ports(self):
        """Try find and auto-connect to FINGERPRINTIO."""
        ports = SerialManager.list_ports()
        targets = []
        for p in ports:
            desc = (p.description or "").upper()
            hwid = (p.hwid or "").upper()
            dev = p.device or ""
            if AUTOCONNECT_NAME in desc or AUTOCONNECT_NAME in hwid:
                targets.append(dev)
        if not targets:
            messagebox.showinfo("Refresh", f"No device named {AUTOCONNECT_NAME} found.")
            return
        try:
            self.serial.connect(targets[0])
            self.conn_label_var.set(f"Connected: {targets[0]}")
            messagebox.showinfo("Connected", f"Connected to {targets[0]}")
        except Exception as e:
            messagebox.showerror("Connect failed", str(e))

    def disconnect_serial(self):
        if self.serial.is_connected():
            self.serial.disconnect()
            self.conn_label_var.set("Not connected")
            messagebox.showinfo("Disconnected", "Serial connection closed.")
        else:
            self.conn_label_var.set("Not connected")

    def wipe_fingerprints(self):
        if not self.serial.is_connected():
            messagebox.showwarning("Not connected", "Connect to your device first.")
            return
        if not messagebox.askyesno("Confirm Wipe", "Wipe ALL fingerprints on device?"):
            return
        try:
            self.serial.send("WIPE")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    # -------- Serial message pump --------
    def _process_serial_messages(self):
        try:
            while not self.msg_queue.empty():
                msg = self.msg_queue.get_nowait()
                self._handle_serial_message(msg)
        except queue.Empty:
            pass
        self.root.after(200, self._process_serial_messages)

    def _handle_serial_message(self, s: str):
        s = s.strip()
        print("DEVICE >>", s)

        if s.startswith("ENROLL_OK:"):
            fid = s.split(":", 1)[1].strip()
            self.pages["register"].on_enroll_result(fid, True)
            self.pages["edit"].on_enroll_result(fid, True)
            messagebox.showinfo("Enroll", f"Enroll OK. ID = {fid}")

        elif s.startswith("ENROLL_FAIL:"):
            reason = s.split(":", 1)[1]
            self.pages["register"].on_enroll_result(None, False, reason)
            self.pages["edit"].on_enroll_result(None, False, reason)
            messagebox.showwarning("Enroll failed", reason)

        elif s.startswith("VERIFY:"):
            payload = s.split(":", 1)[1].strip()
            try:
                fid_int = int(payload)
            except Exception:
                fid_int = 0
            if fid_int > 0:
                matric, name, marked, msg = mark_attendance_by_finger_id(str(fid_int))
                # Update UI
                self._update_home_stats()
                self.pages["view"].refresh_table()
                if marked:
                    messagebox.showinfo("Attendance", f"{name} ({matric}) - {msg}")
                else:
                    if msg:
                        print("VERIFY note:", msg)
            else:
                pass

        elif s.startswith("WIPE_OK"):
            messagebox.showinfo("Wipe", "Fingerprint library wiped.")

        elif s.startswith("WIPE_FAIL:"):
            reason = s.split(":", 1)[1]
            messagebox.showwarning("Wipe failed", reason)

        else:
            print("Device:", s)

    def _update_home_stats(self):
        total, present = count_students_and_present_today()
        self.pages["home"].set_stats(total, present)
        self.pages["home"].refresh_daily()  # keep daily table fresh
        # keep refreshing every 5s
        self.root.after(5000, self._update_home_stats)


# ---------- Ports Window ----------
class PortsWindow:
    def __init__(self, app: AttendanceApp):
        self.app = app
        self.window = tk.Toplevel(app.root)
        self.window.title("Available COM Devices")
        self.window.geometry("820x480")
        self.window.transient(app.root)
        self.window.grab_set()

        cols = ("port", "desc", "hwid")
        self.tree = ttk.Treeview(self.window, columns=cols, show="headings")
        for c in cols:
            self.tree.heading(c, text=c.upper())
        self.tree.column("port", width=140)
        self.tree.column("desc", width=360)
        self.tree.column("hwid", width=260)
        self.tree.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)

        btns = tk.Frame(self.window)
        btns.pack(pady=(0, 12))
        ttk.Button(btns, text="Refresh", command=self.refresh).pack(side=tk.LEFT, padx=6)
        ttk.Button(btns, text="Connect selected", command=self.connect_selected).pack(side=tk.LEFT, padx=6)
        ttk.Button(btns, text=f"Auto-connect {AUTOCONNECT_NAME}", command=self.autoconnect).pack(side=tk.LEFT, padx=6)
        ttk.Button(btns, text="Disconnect", command=self.app.disconnect_serial).pack(side=tk.LEFT, padx=6)

        self.refresh()

    def refresh(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        self.found_targets = []
        for p in SerialManager.list_ports():
            desc = p.description or ""
            hwid = p.hwid or ""
            dev = p.device or ""
            self.tree.insert("", "end", values=(dev, desc, hwid))
            if AUTOCONNECT_NAME in desc.upper() or AUTOCONNECT_NAME in hwid.upper():
                self.found_targets.append(dev)

    def connect_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Select a port in the list")
            return
        dev = self.tree.item(sel[0])["values"][0]
        try:
            self.app.serial.connect(dev)
            self.app.conn_label_var.set(f"Connected: {dev}")
            messagebox.showinfo("Connected", f"Connected to {dev}")
            self.window.destroy()
        except Exception as e:
            messagebox.showerror("Connect failed", str(e))

    def autoconnect(self):
        if not self.found_targets:
            messagebox.showinfo("Auto-connect", f"No device named {AUTOCONNECT_NAME} found.")
            return
        dev = self.found_targets[0]
        try:
            self.app.serial.connect(dev)
            self.app.conn_label_var.set(f"Connected: {dev}")
            messagebox.showinfo("Connected", f"Connected to {dev}")
            self.window.destroy()
        except Exception as e:
            messagebox.showerror("Connect failed", str(e))


# ---------- Pages ----------
class HomePage:
    def __init__(self, parent, app: AttendanceApp):
        self.app = app
        self.frame = tk.Frame(parent, bg="#f8fafc")

        ttk.Label(self.frame, text="Dashboard", style="Title.TLabel").pack(anchor="w", padx=20, pady=(20, 6))
        ttk.Label(self.frame, text="Overview of students and per-day attendance", style="Sub.TLabel").pack(anchor="w", padx=20)

        # KPI card
        card = tk.Frame(self.frame, bg="#ffffff", padx=18, pady=18, highlightthickness=1, highlightbackground="#e5e7eb")
        card.pack(padx=20, pady=18, fill=tk.X)

        self.total_var = StringVar(value="0")
        self.present_var = StringVar(value="0")

        tk.Label(card, text="Total students", bg="#ffffff", font=("Segoe UI", 11)).grid(row=0, column=0, sticky="w")
        tk.Label(card, textvariable=self.total_var, bg="#ffffff", font=("Segoe UI", 24, "bold")).grid(row=1, column=0, sticky="w", pady=(6, 0))
        tk.Label(card, text="Present today", bg="#ffffff", font=("Segoe UI", 11)).grid(row=0, column=1, sticky="w", padx=(48, 0))
        tk.Label(card, textvariable=self.present_var, bg="#ffffff", font=("Segoe UI", 24, "bold")).grid(row=1, column=1, sticky="w", padx=(48, 0))

        # Daily summary header + controls
        hdr = tk.Frame(self.frame, bg="#f8fafc")
        hdr.pack(fill=tk.X, padx=20, pady=(0, 6))
        ttk.Label(hdr, text="Daily Attendance Summary", style="Sub.TLabel").pack(side=tk.LEFT)
        ttk.Button(hdr, text="Refresh", command=self.refresh_daily).pack(side=tk.RIGHT)
        ttk.Button(hdr, text="Open Student File", command=self.open_student_file).pack(side=tk.RIGHT)

        # Daily summary table
        cols = ("date", "present", "absent", "pct")
        self.tree = ttk.Treeview(self.frame, columns=cols, show="headings", height=16)
        self.tree.heading("date", text="Date")
        self.tree.heading("present", text="Present")
        self.tree.heading("absent", text="Absent")
        self.tree.heading("pct", text="% Present")

        self.tree.column("date", width=160, anchor="w")
        self.tree.column("present", width=120, anchor="center")
        self.tree.column("absent", width=120, anchor="center")
        self.tree.column("pct", width=120, anchor="center")

        vsb = ttk.Scrollbar(self.frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(20, 0), pady=(4, 20))
        vsb.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 20), pady=(4, 20))

    def set_stats(self, total, present):
        self.total_var.set(str(total))
        self.present_var.set(str(present))

    def refresh_daily(self):
        # clear
        for r in self.tree.get_children():
            self.tree.delete(r)
        total, summary = compute_daily_summary()
        # if no dates yet, nothing to show
        for dstr, present, absent, pct in summary:
            self.tree.insert("", "end", values=(dstr, present, absent, f"{pct}%"))
    def open_student_file(self):
        """Open student.xlsx using the default application."""
        if not os.path.exists(EXCEL_FILE):
            messagebox.showerror("File not found", f"Cannot find {EXCEL_FILE}")
            return

        try:
            # Works on Windows, macOS, Linux
            if os.name == 'nt':  # Windows
                os.startfile(EXCEL_FILE)
            elif os.name == 'posix':  # macOS/Linux
                subprocess.call(('open' if sys.platform == 'darwin' else 'xdg-open', EXCEL_FILE))
            else:
                messagebox.showinfo("Info", f"Open {EXCEL_FILE} manually.")
        except Exception as e:
            messagebox.showerror("Error", f"Could not open file: {e}")

class RegisterPage:
    def __init__(self, parent, app: AttendanceApp):
        self.app = app
        self.frame = tk.Frame(parent, bg="#f8fafc")
        ttk.Label(self.frame, text="Register Student", style="Title.TLabel").pack(anchor="w", padx=20, pady=(20, 6))

        form = tk.Frame(self.frame, bg="#f8fafc")
        form.pack(anchor="nw", padx=20, pady=8)

        # Fields
        tk.Label(form, text="Name:", bg="#f8fafc").grid(row=0, column=0, sticky="e", pady=6)
        self.name_e = ttk.Entry(form, width=44); self.name_e.grid(row=0, column=1, padx=8, pady=6)

        tk.Label(form, text="Matric No:", bg="#f8fafc").grid(row=1, column=0, sticky="e", pady=6)
        self.matric_e = ttk.Entry(form, width=44); self.matric_e.grid(row=1, column=1, padx=8, pady=6)

        tk.Label(form, text="Email:", bg="#f8fafc").grid(row=2, column=0, sticky="e", pady=6)
        self.email_e = ttk.Entry(form, width=44); self.email_e.grid(row=2, column=1, padx=8, pady=6)

        tk.Label(form, text="Phone:", bg="#f8fafc").grid(row=3, column=0, sticky="e", pady=6)
        self.phone_e = ttk.Entry(form, width=44); self.phone_e.grid(row=3, column=1, padx=8, pady=6)

        tk.Label(form, text="Fingerprint ID:", bg="#f8fafc").grid(row=4, column=0, sticky="e", pady=6)
        self.fid_var = StringVar(value="")
        self.fid_e = ttk.Entry(form, width=20, textvariable=self.fid_var, state="disabled")
        self.fid_e.grid(row=4, column=1, sticky="w", padx=8, pady=6)

        # Buttons
        btns = tk.Frame(form, bg="#f8fafc"); btns.grid(row=5, column=1, sticky="w", pady=(10, 4))
        ttk.Button(btns, text="Enroll Fingerprint (ENROLL)", command=self.enroll).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(btns, text="Choose Image", command=self.choose_image).pack(side=tk.LEFT)

        action = tk.Frame(self.frame, bg="#f8fafc"); action.pack(anchor="w", padx=20, pady=10)
        ttk.Button(action, text="Save Student", style="Accent.TButton", command=self.save_student).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(action, text="Clear", command=self.clear_form).pack(side=tk.LEFT)

        self.chosen_image = None

    def enroll(self):
        if not self.app.serial.is_connected():
            messagebox.showwarning("Not connected", "Connect to device first.")
            return
        try:
            self.app.serial.send("ENROLL")
            messagebox.showinfo("Enroll", "ENROLL sent. Follow device prompts...")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def on_enroll_result(self, fid, success=True, reason=None):
        if success and fid:
            self.fid_var.set(str(fid))
        elif not success and reason:
            messagebox.showwarning("Enroll failed", reason)

    def choose_image(self):
        fn = filedialog.askopenfilename(title="Select student image", filetypes=[("Images", "*.jpg *.jpeg *.png")])
        if fn:
            self.chosen_image = fn
            messagebox.showinfo("Image", os.path.basename(fn))

    def save_student(self):
        name = self.name_e.get().strip()
        matric = self.matric_e.get().strip()
        email = self.email_e.get().strip()
        phone = self.phone_e.get().strip()
        fid = self.fid_var.get().strip()

        if not (name and matric and fid):
            messagebox.showwarning("Missing", "Name, Matric No and Fingerprint ID are required.")
            return
        try:
            add_student_to_excel(name, matric, email, phone, fid)
            if self.chosen_image:
                ext = os.path.splitext(self.chosen_image)[1]
                dest = os.path.join(IMAGE_FOLDER, f"{matric}{ext}")
                shutil.copy(self.chosen_image, dest)
            messagebox.showinfo("Saved", "Student registered.")
            self.clear_form()
            self.app._update_home_stats()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def clear_form(self):
        for w in (self.name_e, self.matric_e, self.email_e, self.phone_e):
            w.delete(0, tk.END)
        self.fid_var.set("")
        self.chosen_image = None


class EditPage:
    def __init__(self, parent, app: AttendanceApp):
        self.app = app
        self.frame = tk.Frame(parent, bg="#f8fafc")
        ttk.Label(self.frame, text="Edit / Delete Student", style="Title.TLabel").pack(anchor="w", padx=20, pady=(20, 6))

        form = tk.Frame(self.frame, bg="#f8fafc"); form.pack(anchor="nw", padx=20, pady=8)

        tk.Label(form, text="Matric No (search):", bg="#f8fafc").grid(row=0, column=0, sticky="e")
        self.search_e = ttk.Entry(form, width=30); self.search_e.grid(row=0, column=1, padx=6)
        ttk.Button(form, text="Search", command=self.search_student).grid(row=0, column=2, padx=6)

        tk.Label(form, text="Name:", bg="#f8fafc").grid(row=1, column=0, sticky="e", pady=6)
        self.name_e = ttk.Entry(form, width=44); self.name_e.grid(row=1, column=1, columnspan=2, padx=8, pady=6)

        tk.Label(form, text="Email:", bg="#f8fafc").grid(row=2, column=0, sticky="e", pady=6)
        self.email_e = ttk.Entry(form, width=44); self.email_e.grid(row=2, column=1, columnspan=2, padx=8, pady=6)

        tk.Label(form, text="Phone:", bg="#f8fafc").grid(row=3, column=0, sticky="e", pady=6)
        self.phone_e = ttk.Entry(form, width=44); self.phone_e.grid(row=3, column=1, columnspan=2, padx=8, pady=6)

        tk.Label(form, text="Fingerprint ID:", bg="#f8fafc").grid(row=4, column=0, sticky="e", pady=6)
        self.fid_var = StringVar(value="")
        self.fid_e = ttk.Entry(form, width=20, textvariable=self.fid_var, state="disabled")
        self.fid_e.grid(row=4, column=1, sticky="w", padx=8, pady=6)

        btns = tk.Frame(self.frame, bg="#f8fafc"); btns.pack(anchor="w", padx=20, pady=10)
        ttk.Button(btns, text="Enroll New Finger (ENROLL)", command=self.enroll).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(btns, text="Update", command=self.update_student).pack(side=tk.LEFT, padx=8)
        ttk.Button(btns, text="Delete", command=self.delete_student).pack(side=tk.LEFT, padx=8)

        self.current_matric = None

    def search_student(self):
        matric = self.search_e.get().strip()
        if not matric:
            messagebox.showwarning("Enter matric", "Provide a Matric No.")
            return
        wb, ws = open_workbook()
        row = find_student_row_by_matric(ws, matric)
        if not row:
            messagebox.showinfo("Not found", "Student not found.")
            return
        self.current_matric = matric
        self.name_e.delete(0, tk.END); self.name_e.insert(0, ws.cell(row=row, column=1).value or "")
        self.email_e.delete(0, tk.END); self.email_e.insert(0, ws.cell(row=row, column=3).value or "")
        self.phone_e.delete(0, tk.END); self.phone_e.insert(0, ws.cell(row=row, column=4).value or "")
        self.fid_var.set(str(ws.cell(row=row, column=5).value or ""))

    def enroll(self):
        if not self.current_matric:
            messagebox.showwarning("No student", "Search/select a student first.")
            return
        if not self.app.serial.is_connected():
            messagebox.showwarning("Not connected", "Connect to device first.")
            return
        try:
            self.app.serial.send("ENROLL")
            messagebox.showinfo("Enroll", "ENROLL sent. Follow device prompts...")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def on_enroll_result(self, fid, success=True, reason=None):
        if success and fid:
            self.fid_var.set(str(fid))
            try:
                if self.current_matric:
                    update_student_in_excel(self.current_matric, finger_id=str(fid))
                    messagebox.showinfo("Updated", "Fingerprint ID updated.")
            except Exception as e:
                messagebox.showerror("Error", str(e))
        elif not success and reason:
            messagebox.showwarning("Enroll failed", reason)

    def update_student(self):
        if not self.current_matric:
            messagebox.showwarning("No student", "Search/select a student first.")
            return
        try:
            update_student_in_excel(self.current_matric,
                                    name=self.name_e.get().strip(),
                                    email=self.email_e.get().strip(),
                                    phone=self.phone_e.get().strip())
            messagebox.showinfo("Updated", "Student updated.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def delete_student(self):
        if not self.current_matric:
            messagebox.showwarning("No student", "Search/select a student first.")
            return
        if not messagebox.askyesno("Confirm", "Delete this student record?"):
            return
        try:
            delete_student_from_excel(self.current_matric)
            # remove possible images
            for ext in (".jpg", ".jpeg", ".png"):
                p = os.path.join(IMAGE_FOLDER, f"{self.current_matric}{ext}")
                if os.path.exists(p):
                    os.remove(p)
            # clear UI
            for w in (self.search_e, self.name_e, self.email_e, self.phone_e):
                w.delete(0, tk.END)
            self.fid_var.set("")
            self.current_matric = None
            messagebox.showinfo("Deleted", "Student removed.")
            self.app._update_home_stats()
        except Exception as e:
            messagebox.showerror("Error", str(e))


class ViewAttendancePage:
    def __init__(self, parent, app: AttendanceApp):
        self.app = app
        self.frame = tk.Frame(parent, bg="#f8fafc")
        ttk.Label(self.frame, text="Attendance Records", style="Title.TLabel").pack(anchor="w", padx=20, pady=(20, 6))
        self.tree = ttk.Treeview(self.frame, columns=("matric", "name", "fid", "today"), show="headings")
        self.tree.heading("matric", text="Matric")
        self.tree.heading("name", text="Name")
        self.tree.heading("fid", text="FingerID")
        self.tree.heading("today", text=f"Today ({date.today().isoformat()})")
        self.tree.pack(fill=tk.BOTH, expand=True, padx=20, pady=12)
        self.refresh_table()

    def refresh_table(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        wb, ws = open_workbook()
        headers = get_header_row(ws)
        d = date.today().isoformat()
        date_idx = headers.index(d) + 1 if d in headers else None
        for r in range(2, ws.max_row + 1):
            matric = ws.cell(row=r, column=2).value or ""
            name = ws.cell(row=r, column=1).value or ""
            fid = ws.cell(row=r, column=5).value or ""
            today = ws.cell(row=r, column=date_idx).value if date_idx else ""
            if any([matric, name, fid, today]):
                self.tree.insert("", "end", values=(matric, name, fid, today))


class TakeAttendancePage:
    def __init__(self, parent, app: AttendanceApp):
        self.app = app
        self.frame = tk.Frame(parent, bg="#f8fafc")
        ttk.Label(self.frame, text="Take Attendance (Auto VERIFY)", style="Title.TLabel").pack(anchor="w", padx=20, pady=(20, 6))
        ttk.Label(self.frame, text="Starts a loop sending VERIFY at intervals and marks attendance on match.", style="Sub.TLabel").pack(anchor="w", padx=20)

        ctr = tk.Frame(self.frame, bg="#f8fafc"); ctr.pack(anchor="w", padx=20, pady=10)
        self.start_btn = ttk.Button(ctr, text="Start Scanning", style="Accent.TButton", command=self.start)
        self.stop_btn  = ttk.Button(ctr, text="Stop Scanning", command=self.stop)
        self.start_btn.pack(side=tk.LEFT, padx=(0, 10))
        self.stop_btn.pack(side=tk.LEFT)

        self.status_var = StringVar(value="Idle.")
        tk.Label(self.frame, textvariable=self.status_var, bg="#f8fafc").pack(anchor="w", padx=20, pady=(6, 6))

        self._scanning = False
        self._thread = None

    def start(self):
        if not self.app.serial.is_connected():
            messagebox.showwarning("Not connected", "Connect to device first.")
            return
        if self._scanning:
            messagebox.showinfo("Running", "Scanning already running.")
            return
        self._scanning = True
        self._thread = threading.Thread(target=self._loop, daemon=True)
        self._thread.start()
        self.status_var.set("Scanning started...")

    def stop(self):
        self._scanning = False
        self.status_var.set("Stopped.")

    def _loop(self):
        while self._scanning:
            try:
                self.app.serial.send("VERIFY")
            except Exception as e:
                print("VERIFY send error:", e)
            # sleep in small chunks so Stop responds quickly
            waited = 0.0
            step = 0.2
            while self._scanning and waited < VERIFY_INTERVAL_SEC:
                time.sleep(step)
                waited += step


# ---------- Main ----------
def main():
    ensure_workbook()
    root = tk.Tk()
    app = AttendanceApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
